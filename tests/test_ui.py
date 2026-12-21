"""Headless PySide6 UI tests (run with QT_QPA_PLATFORM=offscreen)."""

import os
import time

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtCore import QSettings, Qt
from PySide6.QtWidgets import QApplication, QDialog, QFileDialog, QMessageBox
import pytest

import tag_reader
from tag_reader_app.ui import MainWindow, TagBrowserDialog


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


def test_demo_connect_browser_and_async_export(qapp, tmp_path, monkeypatch):
    settings = QSettings(str(tmp_path / "settings.ini"), QSettings.IniFormat)
    win = MainWindow(settings=settings)
    try:
        win.demo_checkbox.setChecked(True)
        win.csv_save_path_input.setText(str(tmp_path))
        win.ip_combo.setEditText("  sim://demo  ")
        win._on_connect_clicked()
        assert _wait_until(qapp, lambda: not win._is_busy and win.browse_tags_btn.isEnabled())
        assert "Demo_AssemblyLine" in win.conn_info_label.text()

        # Verify TagBrowserDialog produces both single child & parent×child queries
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
        assert dlg.use_child_btn.isEnabled()
        assert dlg.use_both_btn.isEnabled()
        dlg._accept_both()
        assert dlg.result() == QDialog.Accepted
        assert dlg.selected_query == "Stations[0]{12}.PressA_Force[0]{11}"

        # Run real async export to CSV with raw companion file
        win._set_tag_text("  Stations[0]{3}.PressA_Force[0]{11}  ")
        win.file_name_input.setText("  TestExport  ")
        win.raw_csv_checkbox.setChecked(True)
        win._start_read(mode="export")
        assert _wait_until(qapp, lambda: not win._is_busy and win.table_model.rowCount() == 3)

        assert win.table_model.rowCount() == 3
        assert win.table_model.columnCount() == 12
        assert (tmp_path / "TestExport.csv").exists()
        assert (tmp_path / "TestExport_raw.csv").exists()
        assert win.open_file_btn.isEnabled()

        # Switch to JSON and verify export
        json_idx = win.format_combo.findData(".json")
        win.format_combo.setCurrentIndex(json_idx)
        win.raw_csv_checkbox.setChecked(False)
        win._start_read(mode="export")
        assert _wait_until(qapp, lambda: not win._is_busy and (tmp_path / "TestExport.json").exists())
        assert (tmp_path / "TestExport.json").exists()

        # Verify invalid filename fails before hitting PLC
        errors = []
        monkeypatch.setattr(QMessageBox, "critical", lambda *a: errors.append(a[2]))
        win.file_name_input.setText("???.csv")
        win._start_read(mode="export")
        assert errors and "empty or contains only invalid" in errors[0]

        # Option toggles persist even without another successful read
        win.timestamp_action.setChecked(True)
        win.close()

        reloaded = QSettings(str(tmp_path / "settings.ini"), QSettings.IniFormat)
        assert reloaded.value("timestamp_files", False, type=bool) is True
        assert reloaded.value("demo_mode", False, type=bool) is True
        assert reloaded.value("export_ext", "") == ".json"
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
