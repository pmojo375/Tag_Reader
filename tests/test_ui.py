"""Headless PySide6 UI tests (run with QT_QPA_PLATFORM=offscreen)."""

import os
import time

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtCore import QSettings
from PySide6.QtWidgets import QApplication, QDialog, QFileDialog, QMessageBox
import pytest

import tag_reader
from tag_reader_app.ui import MainWindow, PlcIdentitiesDialog, TagBrowserDialog


@pytest.fixture(scope="module")
def qapp():
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    return app


def _wait_until(qapp, predicate, timeout=5.0):
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        qapp.processEvents()
        if predicate():
            return True
        time.sleep(0.02)
    return predicate()


def test_import_tag_reader_does_not_execute_main():
    assert callable(tag_reader.main)


def test_browse_cancel_preserves_existing_path(qapp, tmp_path, monkeypatch):
    settings = QSettings(str(tmp_path / "settings.ini"), QSettings.IniFormat)
    win = MainWindow(settings=settings)
    try:
        win.csv_save_path_input.setText(str(tmp_path))
        monkeypatch.setattr(QFileDialog, "getExistingDirectory", lambda *a, **kw: "")
        win._browse_save_folder()
        assert win.csv_save_path_input.text() == str(tmp_path)
    finally:
        win.close()


def test_multitag_toggle_preserves_alignment_and_text(qapp, tmp_path):
    settings = QSettings(str(tmp_path / "settings.ini"), QSettings.IniFormat)
    win = MainWindow(settings=settings)
    win.resize(960, 760)
    win.show()
    qapp.processEvents()
    try:
        win.tag_combo.setEditText("Stations[0].PartID")
        btn_x_before = win.multi_tag_toggle.x()
        btn_y_before = win.multi_tag_toggle.y()

        win.multi_tag_toggle.setChecked(True)
        qapp.processEvents()
        assert win.multi_tag_toggle.x() == btn_x_before
        assert win.multi_tag_toggle.y() == btn_y_before
        assert "Stations[0].PartID" in win.multi_tag_edit.toPlainText()

        win.multi_tag_edit.setPlainText("LineSpeed\nPartCount")
        win.multi_tag_toggle.setChecked(False)
        qapp.processEvents()
        assert win.multi_tag_toggle.x() == btn_x_before
        assert win.tag_combo.currentText() == "LineSpeed; PartCount"
    finally:
        win.close()


def test_ip_identities_resolve_connect_and_persist(qapp, tmp_path):
    ini_path = tmp_path / "ids.ini"
    win = MainWindow(settings=QSettings(str(ini_path), QSettings.IniFormat))
    try:
        dlg = PlcIdentitiesDialog({}, initial_ip="sim://demo", parent=win)
        dlg.name_input.setText("CompanyX")
        dlg.ip_input.setText("sim://demo")
        dlg._save_identity()
        assert dlg.identities == {"CompanyX": "sim://demo"}
        dlg.table.selectRow(0)
        dlg._use_selected()
        assert dlg.selected_identity_name == "CompanyX"

        win._ip_identities = dlg.identities
        win._refresh_ip_combo(keep_text="CompanyX")
        win._persist_options()

        # Verify both bare name and formatted "Name (ip)" resolve properly
        assert win._resolve_ip_input("CompanyX") == ("sim://demo", "CompanyX")
        assert win._resolve_ip_input("CompanyX (sim://demo)") == ("sim://demo", "CompanyX")

        win._on_connect_clicked()
        assert _wait_until(qapp, lambda: not win._is_busy and win.browse_tags_btn.isEnabled())
        assert "CompanyX (sim://demo)" in win.conn_info_label.text()
        win.close()

        reloaded = MainWindow(settings=QSettings(str(ini_path), QSettings.IniFormat))
        try:
            assert reloaded._ip_identities == {"CompanyX": "sim://demo"}
        finally:
            reloaded.close()
    finally:
        win.close()


def test_read_reformat_and_explicit_export_workflow(qapp, tmp_path, monkeypatch):
    settings = QSettings(str(tmp_path / "settings.ini"), QSettings.IniFormat)
    win = MainWindow(settings=settings)
    try:
        win.demo_checkbox.setChecked(True)
        win.ip_combo.setEditText("  sim://demo  ")
        # Intentionally leave save folder invalid to verify Read does NOT require it
        win.csv_save_path_input.setText(str(tmp_path / "does_not_exist"))
        win._set_tag_text("Stations[0]{3}.PressA_Force[0]{11}")
        assert not win.export_btn.isEnabled()

        # Pressing Enter triggers Read (no export!)
        win.tag_combo.lineEdit().returnPressed.emit()
        assert _wait_until(qapp, lambda: not win._is_busy and win.table_model.rowCount() == 3)
        assert win.table_model.columnCount() == 12
        assert win.export_btn.isEnabled()
        assert "not exported" in win.preview_summary_label.text()

        # Live re-format in memory without re-reading PLC
        compact_idx = win.layout_combo.findData("compact")
        win.layout_combo.setCurrentIndex(compact_idx)
        assert win.table_model.rowCount() == 3
        assert win.table_model.columnCount() == 2

        long_idx = win.layout_combo.findData("long")
        win.layout_combo.setCurrentIndex(long_idx)
        assert win.table_model.rowCount() == 33
        assert win.table_model.columnCount() == 3

        # Now point to valid folder and click Export
        win.csv_save_path_input.setText(str(tmp_path))
        win.file_name_input.setText("ManualExport")
        win.raw_csv_checkbox.setChecked(True)
        win._export_current_data()
        assert (tmp_path / "ManualExport.csv").exists()
        assert (tmp_path / "ManualExport_raw.csv").exists()

        # Also test TagBrowserDialog + Read & Export to JSON
        dlg = TagBrowserDialog(win._connected_tags, win._connected_data_types, win)
        dlg.search_input.setText("Stations")
        assert dlg.tag_table.rowCount() == 1
        dlg.tag_table.selectRow(0)
        qapp.processEvents()
        force_rows = [
            r for r in range(dlg.member_table.rowCount())
            if dlg.member_table.item(r, 0).text() == "PressA_Force"
        ]
        assert force_rows
        dlg.member_table.selectRow(force_rows[0])
        qapp.processEvents()
        dlg._accept_both()
        assert dlg.result() == QDialog.Accepted
        assert dlg.selected_query == "Stations[0]{12}.PressA_Force[0]{11}"

        win._set_tag_text("Stations[0]{2}.PressA_Force[0]{11}")
        win.file_name_input.setText("ReadAndExport")
        win.format_combo.setCurrentIndex(win.format_combo.findData(".json"))
        win.raw_csv_checkbox.setChecked(False)
        win._start_read(mode="export")
        assert _wait_until(
            qapp, lambda: not win._is_busy and (tmp_path / "ReadAndExport.json").exists()
        )

        # Invalid filename fails eagerly before touching PLC
        errors = []
        monkeypatch.setattr(QMessageBox, "critical", lambda *a: errors.append(a[2]))
        win.file_name_input.setText("???.csv")
        win._start_read(mode="export")
        assert errors and "empty or contains only invalid" in errors[0]
    finally:
        win.close()


def test_polling_accumulates_timestamped_rows_chart_popout_and_export(qapp, tmp_path):
    settings = QSettings(str(tmp_path / "poll.ini"), QSettings.IniFormat)
    win = MainWindow(settings=settings)
    try:
        win.demo_checkbox.setChecked(True)
        win.ip_combo.setEditText("sim://demo")
        win._set_tag_text("ActiveRecipe; LineSpeed; PartCount; MachineRunning")
        win.poll_interval_spin.setValue(1)
        win.poll_live_chart_checkbox.setChecked(True)
        win.poll_auto_save_checkbox.setChecked(False)
        win.csv_save_path_input.setText(str(tmp_path))
        win.file_name_input.setText("PollSession")

        # Start polling — should stay in memory (no files written yet)
        win._toggle_polling()
        assert _wait_until(qapp, lambda: win._poll_count >= 1 and not win._is_busy)
        win._on_poll_tick()
        assert _wait_until(qapp, lambda: win._poll_count >= 2 and not win._is_busy)
        win._stop_polling("Done")

        assert list(tmp_path.glob("PollSession*")) == []
        assert win.table_model.rowCount() == 2
        headers, rows = win.table_model.get_data()
        assert headers[0] == "timestamp"
        assert rows[0][0]  # non-empty timestamp string
        assert win.live_chart_widget.sample_count == 2
        assert win.live_chart_widget.selected_series_names == [
            "LineSpeed", "PartCount", "MachineRunning"
        ]

        # Pop out chart and close pop-out window -> docks back preserving samples
        win._pop_out_chart()
        assert win._is_chart_popped_out
        assert win._chart_popout is not None
        assert win._chart_popped_placeholder.isVisibleTo(win._chart_tab_container)
        win._chart_popout.close()
        qapp.processEvents()
        assert not win._is_chart_popped_out
        assert win.live_chart_widget.sample_count == 2

        # Pop out again and verify MainWindow.close() cleans it up safely
        win._pop_out_chart()
        assert win._is_chart_popped_out

        # Export full accumulated polling history explicitly
        win._export_current_data()
        assert (tmp_path / "PollSession.csv").exists()
        content = (tmp_path / "PollSession.csv").read_text(encoding="utf-8-sig")
        assert content.startswith("timestamp,")
        assert len(content.strip().splitlines()) == 3  # header + 2 poll rows

        # Verify Auto-save CSV streams directly during polling
        win.poll_auto_save_checkbox.setChecked(True)
        win.file_name_input.setText("AutoPoll")
        win._toggle_polling()
        assert _wait_until(qapp, lambda: win._poll_count >= 1 and not win._is_busy)
        win._stop_polling("Done")
        assert list(tmp_path.glob("AutoPoll_poll_*.csv"))
    finally:
        win.close()


def test_legacy_compact_wide_migration(qapp, tmp_path):
    ini_path = tmp_path / "legacy.ini"
    s = QSettings(str(ini_path), QSettings.IniFormat)
    s.setValue("compact_wide", True)
    s.sync()

    win = MainWindow(settings=QSettings(str(ini_path), QSettings.IniFormat))
    try:
        assert win.layout_combo.currentData() == "compact"
    finally:
        win.close()


def test_ui_connect_timeout_and_cancel_blackhole(qapp, tmp_path, monkeypatch):
    from tests.test_connection_timeout import _start_tcp_server

    port, cleanup = _start_tcp_server("blackhole")
    warnings = []
    monkeypatch.setattr(QMessageBox, "warning", lambda *a: warnings.append(a[2]))

    settings = QSettings(str(tmp_path / "timeout.ini"), QSettings.IniFormat)
    win = MainWindow(settings=settings)
    try:
        win.demo_checkbox.setChecked(False)
        win.ip_combo.setEditText(f"127.0.0.1:{port}")
        win.timeout_spin.setValue(1)

        start = time.monotonic()
        win._on_connect_clicked()
        assert _wait_until(qapp, lambda: not win._is_busy, timeout=3.5)
        assert time.monotonic() - start < 3.0
        assert warnings and "timed out" in warnings[0].lower()

        # Now test cancelling a long-timeout hung connection
        warnings.clear()
        win.timeout_spin.setValue(10)
        start = time.monotonic()
        win._on_connect_clicked()
        assert _wait_until(qapp, lambda: win._is_busy, timeout=1.0)
        time.sleep(0.2)
        win._cancel_active_operation()
        assert _wait_until(qapp, lambda: not win._is_busy, timeout=2.0)
        assert time.monotonic() - start < 1.5
        assert win.status_label.text() == "Connection cancelled."
        assert not warnings
    finally:
        win.close()
        cleanup()
