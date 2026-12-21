"""Unit tests for tag_reader_app.formatter."""

import csv
from datetime import datetime
import json

from openpyxl import load_workbook
import pytest

from tag_reader_app.formatter import (
    _array_element_key,
    append_poll_csv,
    flatten_dict,
    format_table,
    resolve_output_paths,
    sanitize_filename,
    write_formatted_csv,
    write_formatted_json,
    write_formatted_xlsx,
    write_raw_csv,
)
from tag_reader_app.mock_plc import MockLogixDriver
from tag_reader_app.plc_client import PlcSessionManager
from tag_reader_app.tag_query import expand_tag_query, parse_tag_query


def test_sanitize_filename_edge_cases():
    assert sanitize_filename("Program:Sta30.Tag[0]{5}") == "Program_Sta30.Tag[0]{5}"
    assert sanitize_filename("  report .CSV  ") == "report"
    assert sanitize_filename("bad<>:\"/\\|?*name.xlsx") == "bad_name"
    assert sanitize_filename("CON") == "_CON"
    assert sanitize_filename("com1.csv") == "_com1"

    for empty_bad in ("", "   ", "???", ".csv", "..."):
        with pytest.raises(ValueError):
            sanitize_filename(empty_bad)


def test_synchronized_revision_paths(tmp_path):
    # Pre-existing formatted file from run 1 (raw off)
    (tmp_path / "MyTag.csv").write_text("old", encoding="utf-8")

    # Run 2 turns raw ON -> both must share _1 suffix
    fmt_path, raw_path = resolve_output_paths(
        "MyTag", str(tmp_path), ext=".csv", include_raw=True
    )
    assert fmt_path.endswith("MyTag_1.csv")
    assert raw_path is not None and raw_path.endswith("MyTag_1_raw.csv")

    # Timestamp mode shares same stamp across both files
    ts = datetime(2026, 12, 21, 9, 15, 30)
    fmt_ts, raw_ts = resolve_output_paths(
        "MyTag", str(tmp_path), ext=".xlsx", include_raw=True, use_timestamp=True, now=ts
    )
    assert fmt_ts.endswith("MyTag_20261221_091530.xlsx")
    assert raw_ts is not None and raw_ts.endswith("MyTag_20261221_091530_raw.csv")


def test_array_element_key_1d_and_2d():
    assert _array_element_key("Arr[4]", 3) == "Arr[7]"
    assert _array_element_key("Arr", 2) == "Arr[2]"
    assert _array_element_key("Grid[1,0]", 0, dimensions=[4, 5]) == "Grid[1,0]"
    assert _array_element_key("Grid[1,0]", 5, dimensions=[4, 5]) == "Grid[2,0]"
    assert _array_element_key("Grid[1,0]", 7, dimensions=[4, 5]) == "Grid[2,2]"


def test_flatten_dict_nested_lists_and_dicts():
    nested = {"Matrix": [[1, 2], [3, 4]], "Station": [{"Vals": [10, 20]}]}
    flat = flatten_dict(nested)
    assert flat["Matrix[0][0]"] == 1
    assert flat["Matrix[1][1]"] == 4
    assert flat["Station[0].Vals[1]"] == 20


def test_nested_child_array_pivots_on_child_rows():
    session = PlcSessionManager()
    batch = session.read_queries("Stations[3].PressA_Force[0]{11}", "sim://demo")
    header, rows = format_table(
        batch.raw_data, layout="wide", expanded_queries=batch.expanded_queries
    )
    assert header == ["index", "PressA_Force"]
    assert len(rows) == 11
    assert [r[0] for r in rows] == list(range(11))


def test_explicit_outer_one_keeps_outer_row_or_explodes_long():
    session = PlcSessionManager()
    batch = session.read_queries("Stations[3]{1}.PressA_Force[0]{10}", "sim://demo")

    h_wide, r_wide = format_table(
        batch.raw_data, layout="wide", expanded_queries=batch.expanded_queries
    )
    assert len(r_wide) == 1
    assert r_wide[0][0] == 3
    assert "PressA_Force[0]" in h_wide and "PressA_Force[9]" in h_wide

    h_compact, r_compact = format_table(
        batch.raw_data, layout="compact", expanded_queries=batch.expanded_queries
    )
    assert h_compact == ["index", "PressA_Force"]
    assert len(r_compact) == 1
    assert r_compact[0][0] == 3
    assert len(r_compact[0][1].split(", ")) == 10

    h_long, r_long = format_table(
        batch.raw_data, layout="long", expanded_queries=batch.expanded_queries
    )
    assert h_long == ["Stations_index", "PressA_Force_index", "PressA_Force"]
    assert len(r_long) == 10
    assert all(r[0] == 3 for r in r_long)


def test_multi_index_all_three_layouts():
    session = PlcSessionManager()
    batch = session.read_queries("Stations[0].PressA_Force[0]{5}{11}", "sim://demo")

    h_w, r_w = format_table(
        batch.raw_data, layout="wide", expanded_queries=batch.expanded_queries
    )
    assert len(r_w) == 5
    assert len(h_w) == 12  # index + 11 columns

    h_c, r_c = format_table(
        batch.raw_data, layout="compact", expanded_queries=batch.expanded_queries
    )
    assert h_c == ["index", "PressA_Force"]
    assert len(r_c) == 5

    h_l, r_l = format_table(
        batch.raw_data, layout="long", expanded_queries=batch.expanded_queries
    )
    assert h_l == ["Stations_index", "PressA_Force_index", "PressA_Force"]
    assert len(r_l) == 55


def test_nested_udt_array_multi_index_long():
    session = PlcSessionManager()
    batch = session.read_queries("Stations[1]{3}.Steps[0]{4}", "sim://demo")

    h_l, r_l = format_table(
        batch.raw_data, layout="long", expanded_queries=batch.expanded_queries
    )
    assert h_l == ["Stations_index", "Steps_index", "Force", "StepNum", "TimeMs"]
    assert len(r_l) == 12
    assert r_l[0][:2] == [1, 0]
    assert r_l[-1][:2] == [3, 3]


def test_float_rounding_preserves_bools():
    raw = {"Flag": True, "Count": 7, "Speed": 42.500003814697266}
    header, rows = format_table(raw, round_digits=3)
    assert header == ["Flag", "Count", "Speed"]
    assert rows[0][0] is True
    assert rows[0][1] == 7
    assert rows[0][2] == 42.5


def test_aligned_batch_and_2d_sorting():
    session = PlcSessionManager()
    batch = session.read_queries(
        "Stations[0]{4}.PartID; Stations[0]{4}.Status", "sim://demo"
    )
    h, r = format_table(batch.raw_data, expanded_queries=batch.expanded_queries)
    assert h == ["index", "PartID", "Status"]
    assert len(r) == 4
    assert r[0][1] == "0001281540"

    batch2d = session.read_queries("PalletGrid[1,0]{8}", "sim://demo")
    h2, r2 = format_table(batch2d.raw_data, expanded_queries=batch2d.expanded_queries)
    assert h2 == ["index", "PalletGrid"]
    assert [row[0] for row in r2] == [
        "1,0", "1,1", "1,2", "1,3", "1,4", "2,0", "2,1", "2,2"
    ]


def test_exporters_utf8_leading_zeros_json_and_poll(tmp_path):
    raw_data = {"ActiveRecipe": "Part-A 25.4mm ±0.05°C", "PartID": "0001281549", "Speed": 42.5}
    header, rows = ["ActiveRecipe", "PartID", "Speed"], [
        ["Part-A 25.4mm ±0.05°C", "0001281549", 42.5]
    ]

    csv_path = tmp_path / "out.csv"
    write_formatted_csv(header, rows, str(csv_path))
    assert csv_path.read_bytes().startswith(b"\xef\xbb\xbf")
    with open(csv_path, encoding="utf-8-sig", newline="") as f:
        parsed = list(csv.reader(f))
    assert parsed[1][0] == "Part-A 25.4mm ±0.05°C"

    raw_csv_path = tmp_path / "out_raw.csv"
    write_raw_csv(raw_data, str(raw_csv_path))
    assert raw_csv_path.read_bytes().startswith(b"\xef\xbb\xbf")

    xlsx_path = tmp_path / "out.xlsx"
    write_formatted_xlsx(header, rows, str(xlsx_path))
    wb = load_workbook(xlsx_path)
    ws = wb.active
    assert ws["B2"].value == "0001281549"
    assert ws["B2"].number_format == "@"
    assert ws["A1"].font.bold is True

    json_path = tmp_path / "out.json"
    write_formatted_json(raw_data, header, rows, {"demo": True}, str(json_path))
    loaded = json.loads(json_path.read_text(encoding="utf-8"))
    assert loaded["metadata"]["demo"] is True
    assert loaded["records"][0]["PartID"] == "0001281549"

    poll_path = tmp_path / "poll.csv"
    append_poll_csv(str(poll_path), header, rows, "2026-12-21T08:00:00")
    append_poll_csv(str(poll_path), header, rows, "2026-12-21T08:00:05")
    with open(poll_path, encoding="utf-8-sig", newline="") as f:
        poll_rows = list(csv.reader(f))
    assert len(poll_rows) == 3
    assert poll_rows[0][0] == "timestamp"
    assert poll_rows[2][0] == "2026-12-21T08:00:05"


def test_mixed_none_index_does_not_raise():
    raw = {"A[0]": 1, "B": 2}
    header, rows = format_table(raw)
    assert header == ["A[0]", "B"]
    assert rows == [[1, 2]]
