"""Headless unit tests for tag_reader_app.live_chart."""

from datetime import datetime, timedelta
import os

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtWidgets import QApplication
import pytest

from tag_reader_app.live_chart import LiveChartWidget, extract_numeric_series


@pytest.fixture(scope="module")
def qapp():
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    return app


def test_extract_numeric_series_filters_and_rounds():
    raw = {
        "Program:Sta30.Speed": 42.56789,
        "Program:Sta30.Count": 12,
        "Program:Sta30.Running": True,
        "Program:Sta30.Fault": False,
        "Program:Sta30.Barcode": "000123",
        "Program:Sta30.Empty": None,
        "Program:Sta30.BadFloat": float("nan"),
    }
    res = extract_numeric_series(raw, round_digits=2)
    assert res == {
        "Speed": 42.57,
        "Count": 12.0,
        "Running": 1.0,
        "Fault": 0.0,
    }


def test_live_chart_auto_selection_single_small_and_large_udt(qapp):
    t0 = datetime(2026, 12, 21, 9, 0, 0)

    # Single series -> auto-selected, selector hidden
    w1 = LiveChartWidget()
    w1.add_sample(t0, {"PartCount": 100})
    assert w1.selected_series_names == ["PartCount"]
    assert not w1.toggle_selector_btn.isChecked()
    assert len(w1.chart.series()) == 1

    # 3 series -> all auto-selected, selector shown
    w2 = LiveChartWidget()
    w2.add_sample(t0, {"A": 1.0, "B": 2.0, "C": True})
    assert w2.selected_series_names == ["A", "B", "C"]
    assert w2.toggle_selector_btn.isChecked()
    assert len(w2.chart.series()) == 3

    # 8 series -> first 3 auto-selected, hint shown, history replay works on toggle
    w3 = LiveChartWidget()
    many = {f"Val_{i}": float(i) for i in range(8)}
    w3.add_sample(t0, many)
    w3.add_sample(t0 + timedelta(seconds=5), {k: v + 1.0 for k, v in many.items()})
    assert w3.selected_series_names == ["Val_0", "Val_1", "Val_2"]
    assert w3.auto_select_hint.isVisibleTo(w3) or not w3.auto_select_hint.isHidden()

    # Check Val_6 -> replays both historical timestamps
    w3.set_series_selected("Val_6", True)
    assert "Val_6" in w3.selected_series_names
    plotted = {s.name(): s.count() for s in w3.chart.series()}
    assert plotted["Val_6"] == 2

    # Filter list & visible-only All/None
    w3.series_search.setText("Val_7")
    w3._set_visible_checked(True)
    assert "Val_7" in w3.selected_series_names
    w3._set_visible_checked(False)
    assert "Val_7" not in w3.selected_series_names
    assert "Val_0" in w3.selected_series_names

    # Max points windowing
    for i in range(60):
        w1.add_sample(t0 + timedelta(seconds=i + 1), {"PartCount": 100 + i})
    idx_50 = w1.max_points_combo.findData(50)
    w1.max_points_combo.setCurrentIndex(idx_50)
    assert w1.chart.series()[0].count() == 50

    # Theme switching and clear
    w1.apply_theme(False)
    w1.apply_theme(True)
    w1.reset_session(clear_selection=True)
    assert w1.sample_count == 0
    assert len(w1.chart.series()) == 0
