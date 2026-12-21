"""Tests for MockLogixDriver and PlcSessionManager."""

import pytest

from tag_reader_app.mock_plc import DEMO_EXAMPLES, MockLogixDriver, is_demo_path
from tag_reader_app.plc_client import PlcSessionManager


def test_is_demo_path():
    assert is_demo_path("sim://demo")
    assert is_demo_path("DEMO")
    assert is_demo_path("192.168.1.10", force_demo=True)
    assert not is_demo_path("192.168.1.10")


def test_all_demo_examples_succeed():
    session = PlcSessionManager()
    try:
        for label, query in DEMO_EXAMPLES:
            res = session.read_queries(query, "sim://demo")
            assert res.is_demo, f"Failed demo flag for {label}"
            assert res.raw_data, f"No data for {label}"
    finally:
        session.disconnect()


def test_session_reuses_connection_and_increments_live_tags():
    session = PlcSessionManager()
    try:
        r1 = session.read_queries("PartCount", "sim://demo")
        first_driver = session._driver
        r2 = session.read_queries("PartCount", "sim://demo")
        assert session._driver is first_driver
        assert r2.raw_data["PartCount"] > r1.raw_data["PartCount"]
    finally:
        session.disconnect()
        assert not session.is_connected


def test_skip_program_tags_filter():
    with MockLogixDriver(init_program_tags=False) as plc:
        assert not any(k.startswith("Program:") for k in plc.tags)
        assert "Stations" in plc.tags


def test_error_handling_for_restricted_missing_and_offline():
    session = PlcSessionManager()
    with pytest.raises(RuntimeError, match="Privilege violation"):
        session.read_queries("RestrictedTag", "sim://demo")

    with pytest.raises(RuntimeError, match="doesn't exist"):
        session.read_queries("NoSuchTag", "sim://demo")

    with pytest.raises(RuntimeError, match="exceeds length"):
        session.read_queries("Stations[0]{50}", "sim://demo")

    with pytest.raises(ConnectionError, match="unreachable"):
        session.connect("sim://offline")
