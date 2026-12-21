"""Unit tests for tag_reader_app.tag_query."""

import pytest

from tag_reader_app.mock_plc import MockLogixDriver
from tag_reader_app.tag_query import (
    describe_query,
    expand_tag_query,
    parse_tag_query,
    resolve_wildcards,
    split_tag_inputs,
)


def test_split_tag_inputs():
    raw = "TagA; TagB\n\n  TagC  ; \nProgram:Sta30.TagD"
    assert split_tag_inputs(raw) == ["TagA", "TagB", "TagC", "Program:Sta30.TagD"]


def test_parse_single_and_program_tags():
    q = parse_tag_query("  program:Sta30.History[4]{50}  ")
    assert q.program == "Program:Sta30"
    assert q.base_tag_name == "Program:Sta30.History"
    assert len(q.segments) == 1
    assert q.segments[0].name == "History"
    assert q.segments[0].indices == (4,)
    assert q.segments[0].count == 50
    assert q.varying_segments == [(0, "History")]


def test_parse_nested_child_only():
    q = parse_tag_query("Stations[3].PressA_Force[0]{10}")
    assert q.varying_segments == [(1, "PressA_Force")]
    exp = expand_tag_query(q)
    assert exp.requests == ["Stations[3].PressA_Force[0]{10}"]
    assert exp.varying_segments == [(1, "PressA_Force")]


def test_parse_mid_path_scalar():
    q = parse_tag_query("Stations[1]{5}.Status")
    assert q.varying_segments == [(0, "Stations")]
    exp = expand_tag_query(q)
    assert exp.requests == [f"Stations[{i}].Status" for i in range(1, 6)]


def test_parse_inline_and_trailing_shorthand_match():
    q_inline = parse_tag_query("Stations[1]{5}.PressA_Force[0]{10}")
    q_short = parse_tag_query("Stations[1].PressA_Force[0]{5}{10}")
    assert q_inline.segments == q_short.segments
    exp = expand_tag_query(q_short)
    assert exp.requests == [f"Stations[{i}].PressA_Force[0]{{10}}" for i in range(1, 6)]
    assert exp.varying_segments == [(0, "Stations"), (1, "PressA_Force")]


def test_parse_unbracketed_trailing_shorthand():
    q = parse_tag_query("Stations.PressA_Force{3}{4}")
    assert q.segments[0].count == 3
    assert q.segments[1].count == 4
    exp = expand_tag_query(q)
    assert exp.requests == [f"Stations[{i}].PressA_Force[0]{{4}}" for i in range(3)]


def test_parse_trailing_shorthand_targets_bracketed_segments():
    q = parse_tag_query("Stations[1].Quality.Score[0]{3}{4}")
    assert q.segments[0].count == 3
    assert q.segments[1].count is None
    assert q.segments[2].count == 4


def test_explicit_outer_one_marks_both_varying():
    q = parse_tag_query("Stations[3]{1}.PressA_Force[0]{10}")
    assert q.varying_segments == [(0, "Stations"), (1, "PressA_Force")]
    exp = expand_tag_query(q)
    assert exp.requests == ["Stations[3].PressA_Force[0]{10}"]


def test_2d_array_and_bit_of_dint():
    q2d = parse_tag_query("PalletGrid[1,0]{6}")
    assert q2d.segments[0].indices == (1, 0)
    assert q2d.segments[0].count == 6
    assert expand_tag_query(q2d).requests == ["PalletGrid[1,0]{6}"]

    qbit = parse_tag_query("Stations[0].Status.3")
    assert qbit.segments[-1].name == "3"
    assert expand_tag_query(qbit).requests == ["Stations[0].Status.3"]


def test_resolve_wildcards_with_mock_plc():
    with MockLogixDriver() as plc:
        q = parse_tag_query("Stations[2]{*}.PressA_Force[1]{*}")
        resolved = resolve_wildcards(q, plc.tags, plc.data_types)
        assert resolved.segments[0].count == 10  # 12 - 2
        assert resolved.segments[1].count == 10  # 11 - 1
        exp = expand_tag_query(resolved)
        assert len(exp.requests) == 10
        assert exp.requests[0] == "Stations[2].PressA_Force[1]{10}"

        q_short = parse_tag_query("Stations[0].Steps[0]{*}{*}")
        resolved_short = resolve_wildcards(q_short, plc.tags, plc.data_types)
        assert resolved_short.segments[0].count == 12
        assert resolved_short.segments[1].count == 4

        q_2d = parse_tag_query("PalletGrid[1,2]{*}")
        resolved_2d = resolve_wildcards(q_2d, plc.tags, plc.data_types)
        assert resolved_2d.segments[0].count == 13  # 4*5 - (1*5 + 2)


def test_invalid_queries_raise_value_error():
    bad_inputs = [
        "",
        "   ",
        "MyArray[0]{0}",
        "MyArray[]{5}",
        "MyArray[-1]{5}",
        "Stations[0]{2}.PressA_Force[0]{2}{3}",
        "Stations.PressA_Force{1}{2}{3}",
        "Program:Sta30",
        "Stations..Status",
        "123Bad",
        "Stations[0].Status.3[0]",
    ]
    for bad in bad_inputs:
        with pytest.raises(ValueError):
            parse_tag_query(bad)


def test_max_request_guard():
    q = parse_tag_query("Stations[0]{100}.Steps[0]{60}.Force")
    with pytest.raises(ValueError, match="more than"):
        expand_tag_query(q, max_requests=500)


def test_describe_query_feedback():
    ok, msg = describe_query("Stations[3].PressA_Force[0]{11}")
    assert ok and "Nested child array" in msg and "1 PLC request" in msg

    ok, msg = describe_query("Stations[0]{5}.PressA_Force[0]{11}")
    assert ok and "Multi-index" in msg and "5 PLC requests" in msg

    ok, msg = describe_query("Stations[0]{0}")
    assert not ok
