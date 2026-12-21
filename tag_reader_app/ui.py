"""Redesigned PySide6 UI for Tag Reader Tool."""

from __future__ import annotations

import csv
from datetime import datetime
import json
import os
import re
import threading
import time
from typing import Any

from PySide6.QtCore import (
    QAbstractTableModel,
    QModelIndex,
    QSettings,
    QStringListModel,
    Qt,
    QTimer,
    QThread,
    QUrl,
    Signal,
)
from PySide6.QtGui import (
    QAction,
    QActionGroup,
    QCloseEvent,
    QDesktopServices,
    QKeySequence,
    QShortcut,
)
from PySide6.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QCheckBox,
    QComboBox,
    QCompleter,
    QDialog,
    QDialogButtonBox,
    QFileDialog,
    QFormLayout,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QInputDialog,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMessageBox,
    QPlainTextEdit,
    QProgressBar,
    QPushButton,
    QSizePolicy,
    QSpinBox,
    QSplitter,
    QTabWidget,
    QTableView,
    QTableWidget,
    QTableWidgetItem,
    QTextBrowser,
    QVBoxLayout,
    QWidget,
)

from . import __version__
from .formatter import (
    append_poll_csv,
    format_table,
    resolve_output_paths,
    sanitize_filename,
    write_formatted_csv,
    write_formatted_json,
    write_formatted_xlsx,
    write_raw_csv,
)
from .live_chart import LiveChartPopoutWindow, LiveChartWidget
from .mock_plc import DEMO_EXAMPLES, DEMO_PATH
from .plc_client import (
    PlcSessionManager,
    ReadBatchResult,
    get_default_save_location,
    get_log_file_path,
    resolve_save_location,
    set_debug_logging,
)
from .tag_query import describe_query, split_tag_inputs
from .theme import apply_theme

MAX_RECENT_ITEMS = 12
_MAX_POLL_ROWS = 50_000
_IDENTITY_ENTRY_RE = re.compile(r"^(.+?)\s*\(([^()]+)\)$")

_LAYOUT_OPTIONS = [
    ("Wide", "wide"),
    ("Compact Wide", "compact"),
    ("Multi-Index (Long)", "long"),
]
_FORMAT_OPTIONS = [
    ("CSV (.csv)", ".csv"),
    ("Excel (.xlsx)", ".xlsx"),
    ("JSON (.json)", ".json"),
]
_ROUND_OPTIONS = [
    ("Off", None),
    ("2 decimals", 2),
    ("3 decimals", 3),
    ("4 decimals", 4),
    ("6 decimals", 6),
]


class PreviewTableModel(QAbstractTableModel):
    """Virtual table model for fast preview and live polling row appends."""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._headers: list[str] = []
        self._rows: list[list[Any]] = []

    def set_data(self, headers: list[str], rows: list[list[Any]]) -> None:
        self.beginResetModel()
        self._headers = list(headers)
        self._rows = list(rows)
        self.endResetModel()

    def append_rows(self, new_rows: list[list[Any]]) -> None:
        if not new_rows:
            return
        start = len(self._rows)
        end = start + len(new_rows) - 1
        self.beginInsertRows(QModelIndex(), start, end)
        self._rows.extend(new_rows)
        self.endInsertRows()

    def get_data(self) -> tuple[list[str], list[list[Any]]]:
        return list(self._headers), [list(row) for row in self._rows]

    def clear(self) -> None:
        self.set_data([], [])

    def rowCount(self, parent: QModelIndex = QModelIndex()) -> int:
        if parent.isValid():
            return 0
        return len(self._rows)

    def columnCount(self, parent: QModelIndex = QModelIndex()) -> int:
        if parent.isValid():
            return 0
        return len(self._headers)

    def data(self, index: QModelIndex, role: int = Qt.DisplayRole) -> Any:
        if not index.isValid():
            return None
        value = self._rows[index.row()][index.column()]
        if role == Qt.DisplayRole:
            if value is None:
                return ""
            return str(value)
        if role == Qt.TextAlignmentRole:
            if isinstance(value, (int, float)) and not isinstance(value, bool):
                return int(Qt.AlignRight | Qt.AlignVCenter)
            return int(Qt.AlignLeft | Qt.AlignVCenter)
        return None

    def headerData(
        self,
        section: int,
        orientation: Qt.Orientation,
        role: int = Qt.DisplayRole,
    ) -> Any:
        if role != Qt.DisplayRole:
            return None
        if orientation == Qt.Horizontal and 0 <= section < len(self._headers):
            return self._headers[section]
        if orientation == Qt.Vertical:
            return str(section + 1)
        return None


def _write_export_files(
    *,
    header: list[str],
    rows: list[list[Any]],
    raw_data: dict[str, Any] | None,
    poll_raw_history: list[tuple[str, dict[str, Any]]] | None,
    file_name: str,
    save_location: str,
    ext: str,
    include_raw: bool,
    use_timestamp: bool,
    metadata: dict[str, Any],
) -> tuple[str, str | None]:
    """Write formatted export (CSV/XLSX/JSON) and optional synchronized _raw CSV."""
    formatted_path, raw_path = resolve_output_paths(
        file_name,
        save_location,
        ext=ext,
        include_raw=include_raw,
        use_timestamp=use_timestamp,
    )
    if raw_path:
        if poll_raw_history is not None:
            with open(raw_path, "w", newline="", encoding="utf-8-sig") as handle:
                writer = csv.writer(handle)
                writer.writerow(["timestamp", "tag", "value"])
                for ts_str, sample_raw in poll_raw_history:
                    for tag, val in sample_raw.items():
                        writer.writerow([ts_str, tag, "" if val is None else val])
        elif raw_data is not None:
            write_raw_csv(raw_data, raw_path)

    if ext == ".csv":
        write_formatted_csv(header, rows, formatted_path)
    elif ext == ".xlsx":
        write_formatted_xlsx(header, rows, formatted_path)
    elif ext == ".json":
        json_raw: Any = raw_data if raw_data is not None else [
            {"timestamp": ts_str, "values": sample_raw}
            for ts_str, sample_raw in (poll_raw_history or [])
        ]
        write_formatted_json(json_raw, header, rows, metadata, formatted_path)

    return formatted_path, raw_path


class PlcConnectWorker(QThread):
    """Background worker for connecting to a PLC and uploading its tag list."""

    connect_completed = Signal(bool, object, str, str, object)
    status_changed = Signal(str)

    def __init__(
        self,
        session: PlcSessionManager,
        ip_path: str,
        init_program_tags: bool,
        timeout: float,
        force_demo: bool,
        cancel_event: threading.Event,
        identity_name: str | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._session = session
        self._ip_path = ip_path
        self._init_program_tags = init_program_tags
        self._timeout = timeout
        self._force_demo = force_demo
        self._cancel_event = cancel_event
        self._identity_name = identity_name

    def run(self) -> None:
        try:
            info = self._session.connect(
                self._ip_path,
                init_program_tags=self._init_program_tags,
                timeout=self._timeout,
                force_demo=self._force_demo,
                cancel_event=self._cancel_event,
                status_cb=self.status_changed.emit,
            )
            self.connect_completed.emit(
                True, info, "", self._ip_path, self._identity_name
            )
        except InterruptedError:
            self.connect_completed.emit(
                False, None, "Connection cancelled.", self._ip_path, self._identity_name
            )
        except Exception as exc:
            self.connect_completed.emit(
                False, None, str(exc), self._ip_path, self._identity_name
            )


class TagReadWorker(QThread):
    """Background worker executing PLC tag reads without blocking the UI."""

    read_completed = Signal(bool, object, str)
    status_changed = Signal(str)

    def __init__(
        self,
        session: PlcSessionManager,
        request: dict[str, Any],
        cancel_event: threading.Event,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._session = session
        self._request = request
        self._cancel_event = cancel_event

    def run(self) -> None:
        try:
            batch: ReadBatchResult = self._session.read_queries(
                self._request["tag_text"],
                self._request["ip_path"],
                init_program_tags=self._request["init_program_tags"],
                timeout=self._request["timeout"],
                force_demo=self._request["force_demo"],
                cancel_event=self._cancel_event,
                status_cb=self.status_changed.emit,
            )
            header, rows = format_table(
                batch.raw_data,
                layout=self._request["layout"],
                expanded_queries=batch.expanded_queries,
                round_digits=self._request["round_digits"],
            )

            timestamp_dt = datetime.now()
            timestamp_str = timestamp_dt.strftime("%Y-%m-%d %H:%M:%S")
            formatted_path = ""
            raw_path: str | None = None
            mode = self._request["mode"]

            if mode == "export":
                metadata = {
                    "version": __version__,
                    "plc_path": batch.ip_path,
                    "plc_identity": self._request.get("identity_name"),
                    "plc_info": batch.plc_info,
                    "demo_mode": batch.is_demo,
                    "tag_query": self._request["tag_text"],
                    "layout": self._request["layout"],
                    "round_digits": self._request["round_digits"],
                    "elapsed_sec": round(batch.elapsed_sec, 4),
                    "timestamp": timestamp_dt.isoformat(timespec="seconds"),
                }
                formatted_path, raw_path = _write_export_files(
                    header=header,
                    rows=rows,
                    raw_data=batch.raw_data,
                    poll_raw_history=None,
                    file_name=self._request["file_name"],
                    save_location=self._request["save_location"],
                    ext=self._request["ext"],
                    include_raw=self._request["include_raw"],
                    use_timestamp=self._request["use_timestamp"],
                    metadata=metadata,
                )
            elif mode == "poll" and self._request.get("auto_save"):
                formatted_path = self._request["poll_path"]
                append_poll_csv(
                    formatted_path,
                    header,
                    rows,
                    timestamp_dt.isoformat(timespec="seconds"),
                )

            payload = {
                "batch": batch,
                "header": header,
                "rows": rows,
                "timestamp_dt": timestamp_dt,
                "timestamp_str": timestamp_str,
                "formatted_path": formatted_path,
                "raw_path": raw_path,
                "request": self._request,
            }
            self.read_completed.emit(True, payload, "")
        except InterruptedError:
            self.read_completed.emit(False, None, "Operation cancelled.")
        except Exception as exc:
            self.read_completed.emit(False, None, str(exc))


class PlcIdentitiesDialog(QDialog):
    """Manage named PLC IP/path identities (e.g. 'CompanyX' -> '192.168.1.50/2')."""

    def __init__(
        self,
        identities: dict[str, str],
        initial_ip: str = "",
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("Manage PLC Identities")
        self.resize(560, 400)

        self.identities: dict[str, str] = dict(identities)
        self.selected_identity_name: str = ""

        root = QVBoxLayout(self)

        hint = QLabel(
            "Save friendly names for PLC IP addresses or CIP paths so you don't "
            "have to remember them.",
            self,
        )
        hint.setObjectName("mutedLabel")
        hint.setWordWrap(True)
        root.addWidget(hint)

        self.table = QTableWidget(0, 2, self)
        self.table.setHorizontalHeaderLabels(["Identity Name", "IP Address / CIP Path"])
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table.setSelectionMode(QAbstractItemView.SingleSelection)
        self.table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.table.setAlternatingRowColors(True)
        self.table.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeToContents)
        self.table.horizontalHeader().setSectionResizeMode(1, QHeaderView.Stretch)
        root.addWidget(self.table, 1)

        form_box = QGroupBox("Add / Edit Identity", self)
        form = QFormLayout(form_box)
        self.name_input = QLineEdit(form_box)
        self.name_input.setPlaceholderText("e.g. CompanyX or Line3_Sta30")
        self.name_input.setClearButtonEnabled(True)

        self.ip_input = QLineEdit(form_box)
        self.ip_input.setPlaceholderText("e.g. 192.168.1.50/2 or sim://demo")
        self.ip_input.setClearButtonEnabled(True)
        if initial_ip:
            self.ip_input.setText(initial_ip)

        form.addRow("Name:", self.name_input)
        form.addRow("IP / Path:", self.ip_input)

        edit_btns = QHBoxLayout()
        self.save_btn = QPushButton("Save", form_box)
        self.save_btn.setObjectName("primaryButton")
        self.delete_btn = QPushButton("Delete", form_box)
        self.delete_btn.setEnabled(False)
        edit_btns.addWidget(self.save_btn)
        edit_btns.addWidget(self.delete_btn)
        edit_btns.addStretch()
        form.addRow("", edit_btns)
        root.addWidget(form_box)

        bottom_row = QHBoxLayout()
        self.use_btn = QPushButton("Use Selected", self)
        self.use_btn.setEnabled(False)
        close_btn = QPushButton("Close", self)
        bottom_row.addWidget(self.use_btn)
        bottom_row.addStretch()
        bottom_row.addWidget(close_btn)
        root.addLayout(bottom_row)

        self.table.itemSelectionChanged.connect(self._on_selection_changed)
        self.table.cellDoubleClicked.connect(lambda _r, _c: self._use_selected())
        self.save_btn.clicked.connect(self._save_identity)
        self.delete_btn.clicked.connect(self._delete_identity)
        self.use_btn.clicked.connect(self._use_selected)
        close_btn.clicked.connect(self.accept)

        self._refresh_table()

    def _refresh_table(self, select_name: str = "") -> None:
        names = sorted(self.identities.keys(), key=str.lower)
        self.table.setRowCount(len(names))
        selected_row = -1
        for row, name in enumerate(names):
            self.table.setItem(row, 0, QTableWidgetItem(name))
            self.table.setItem(row, 1, QTableWidgetItem(self.identities[name]))
            if select_name and name == select_name:
                selected_row = row
        if selected_row >= 0:
            self.table.selectRow(selected_row)
        self._on_selection_changed()

    def _on_selection_changed(self) -> None:
        row = self.table.currentRow()
        has_sel = 0 <= row < self.table.rowCount()
        self.delete_btn.setEnabled(has_sel)
        self.use_btn.setEnabled(has_sel)
        if has_sel:
            name = self.table.item(row, 0).text()
            ip = self.table.item(row, 1).text()
            self.name_input.setText(name)
            self.ip_input.setText(ip)

    def _save_identity(self) -> None:
        name = self.name_input.text().strip()
        ip = self.ip_input.text().strip()
        if not name:
            QMessageBox.warning(self, "Invalid Identity", "Identity name cannot be empty.")
            return
        if not ip:
            QMessageBox.warning(self, "Invalid Identity", "IP address / path cannot be empty.")
            return

        # Replace existing key matching case-insensitively so renaming case stays clean
        existing_match = next((k for k in self.identities if k.lower() == name.lower()), None)
        if existing_match and existing_match != name:
            del self.identities[existing_match]
        self.identities[name] = ip
        self._refresh_table(select_name=name)

    def _delete_identity(self) -> None:
        row = self.table.currentRow()
        if row < 0 or row >= self.table.rowCount():
            return
        name = self.table.item(row, 0).text()
        self.identities.pop(name, None)
        self.name_input.clear()
        self.ip_input.clear()
        self._refresh_table()

    def _use_selected(self) -> None:
        row = self.table.currentRow()
        if 0 <= row < self.table.rowCount():
            self.selected_identity_name = self.table.item(row, 0).text()
            self.accept()


class HelpDialog(QDialog):
    """Scrollable, resizable usage guide with formatted HTML and examples."""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("Tag Reader Tool — Usage Guide")
        self.resize(760, 650)

        layout = QVBoxLayout(self)
        browser = QTextBrowser(self)
        browser.setOpenExternalLinks(True)
        browser.setHtml(
            f"""
            <h2>Tag Reader Tool v{__version__}</h2>
            <p>Read tags, arrays, and UDT structures from Allen-Bradley Logix PLCs
            (or the built-in simulated PLC), inspect them in a live table or chart,
            and export to CSV, Excel, or JSON only when you ask.</p>

            <h3>Quick Start</h3>
            <ol>
              <li>Enter a PLC IP/path (e.g. <code>192.168.1.10</code> or
                  <code>192.168.1.10/2</code>), choose a saved <b>Identity</b>
                  (e.g. <code>CompanyX</code>), or check <b>Demo PLC</b> to test offline.</li>
              <li>Optionally click <b>Connect</b> and <b>Browse Tags...</b> to search the
                  controller's tags and UDT members.</li>
              <li>Click <b>Read</b> (or press <b>Enter</b>) to load data into the preview
                  table without writing any file. Click <b>Export</b> anytime to save the
                  loaded data, or <b>Read &amp; Export</b> to do both at once.</li>
            </ol>

            <h3>Named PLC Identities</h3>
            <p>Click <b>Identities...</b> next to the PLC IP field (or
            <b>File → Manage PLC Identities...</b>) to save named addresses like
            <code>CompanyX → 192.168.1.50/2</code>. You can select them from the dropdown
            or type the identity name directly.</p>

            <h3>Polling &amp; Live Chart</h3>
            <ul>
              <li>Click <b>Start Polling</b> to read on an interval. Each sample is appended
                  to the <b>Table</b> tab with a <code>timestamp</code> column.</li>
              <li>By default, polling keeps samples in memory until you click <b>Export</b>.
                  Check <b>Auto-save CSV</b> to also stream samples to a rolling CSV file.</li>
              <li>With <b>Live Chart</b> checked, switch to the <b>Live Chart</b> tab to watch
                  live trend lines. For UDTs or multi-tag reads, use the <b>Chart Tags</b>
                  sidebar to search and check/uncheck which numeric tags are plotted.</li>
              <li>Click <b>Pop Out</b> to move the Live Chart onto another monitor, and
                  <b>Dock Back</b> (or close the pop-out window) to return it without losing data.</li>
            </ul>

            <h3>Offline Testing (Demo PLC)</h3>
            <p>Toggle <b>Demo PLC</b> (or type <code>sim://demo</code>) to explore
            simulated tags including nested UDT arrays, 2D arrays, UTF-8 strings,
            leading-zero barcodes, and float rounding artifacts.</p>
            <ul>
              <li><code>sim://offline</code> — test unreachable PLC error handling.</li>
              <li><code>sim://slow</code> — test cancelling an in-flight connection.</li>
              <li><code>sim://slowtags</code> — instant connect, slow tag-list upload (tests progress + Cancel).</li>
              <li>Use <b>Help → Load Demo Example</b> to load sample queries in one click.</li>
            </ul>

            <h3>Tag Syntax &amp; Multi-Index Control</h3>
            <table border="1" cellspacing="0" cellpadding="5">
              <tr><th>Example</th><th>Behavior</th></tr>
              <tr><td><code>Stations[3].PressA_Force[0]{{11}}</code></td>
                  <td>Only child array varies → 11 rows (<code>index</code> 0..10).</td></tr>
              <tr><td><code>Stations[3]{{1}}.PressA_Force[0]{{10}}</code></td>
                  <td>Explicit outer count keeps <code>Stations</code> index 3 as the row in Wide/Compact,
                      or emits <code>(Stations_index, PressA_Force_index)</code> rows in Long.</td></tr>
              <tr><td><code>Stations[0]{{5}}.PressA_Force[0]{{11}}</code></td>
                  <td>Inline multi-index range → 5 batched PLC requests (not 55!).</td></tr>
              <tr><td><code>Stations[0].PressA_Force[0]{{5}}{{11}}</code></td>
                  <td>Trailing shorthand <code>{{y}}{{z}}</code> — identical to inline above.</td></tr>
              <tr><td><code>Stations[0]{{*}}.Steps[0]{{*}}</code></td>
                  <td>Wildcard <code>{{*}}</code> resolves full array length from PLC metadata.</td></tr>
              <tr><td><code>Program:Sta30.Conveyor_DataHistory[0]{{10}}</code></td>
                  <td>Program-scoped tag array.</td></tr>
              <tr><td><code>PalletGrid[1,0]{{8}}</code></td>
                  <td>2D array slice with exact row-major <code>[row,col]</code> coordinates.</td></tr>
              <tr><td><code>Stations[0]{{6}}.PartID; Stations[0]{{6}}.Status</code></td>
                  <td>Multi-tag batch (semicolon or newline separated in Multi-Tag mode).</td></tr>
            </table>

            <h3>Output Layouts &amp; Formats</h3>
            <ul>
              <li><b>Wide:</b> One row per outer index, one column per field or nested element.</li>
              <li><b>Compact Wide:</b> Collapses nested scalar arrays into comma-separated cells.</li>
              <li><b>Multi-Index (Long):</b> Explodes nested/multi-index arrays into tidy rows
                  with explicit index columns.</li>
              <li>Supports <b>CSV (UTF-8-SIG)</b>, <b>Excel (.xlsx)</b> (preserves leading zeros),
                  and <b>JSON</b>. Changing Layout or Round Floats after a single <b>Read</b>
                  updates the preview table immediately.</li>
              <li>Existing files are never overwritten. Formatted files and <code>_raw.csv</code>
                  share the exact same revision number (<code>_1</code>, <code>_2</code>) or
                  timestamp when <b>Timestamp Filenames</b> is enabled.</li>
            </ul>
            """
        )
        layout.addWidget(browser)

        buttons = QDialogButtonBox(QDialogButtonBox.Close, self)
        buttons.rejected.connect(self.reject)
        buttons.accepted.connect(self.accept)
        layout.addWidget(buttons)


class TagBrowserDialog(QDialog):
    """Searchable PLC tag and UDT member browser."""

    def __init__(
        self,
        tags: dict[str, Any],
        data_types: dict[str, Any],
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("Browse PLC Tags")
        self.resize(820, 560)

        self._tags = tags
        self._data_types = data_types
        self._filtered_keys: list[str] = []
        self._current_tag_key: str | None = None
        self._current_members: list[dict[str, Any]] = []
        self.selected_query: str = ""

        root = QVBoxLayout(self)

        filter_bar = QHBoxLayout()
        self.search_input = QLineEdit(self)
        self.search_input.setPlaceholderText("Search tags by name or data type...")
        self.search_input.setClearButtonEnabled(True)

        self.scope_combo = QComboBox(self)
        self.scope_combo.addItems(["All Scopes", "Controller", "Program"])

        filter_bar.addWidget(QLabel("Search:"))
        filter_bar.addWidget(self.search_input, 1)
        filter_bar.addWidget(QLabel("Scope:"))
        filter_bar.addWidget(self.scope_combo)
        root.addLayout(filter_bar)

        splitter = QSplitter(Qt.Vertical, self)

        self.tag_table = QTableWidget(0, 4, self)
        self.tag_table.setHorizontalHeaderLabels(["Tag Name", "Data Type", "Dimensions", "Scope"])
        self.tag_table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.tag_table.setSelectionMode(QAbstractItemView.SingleSelection)
        self.tag_table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.tag_table.setAlternatingRowColors(True)
        self.tag_table.horizontalHeader().setStretchLastSection(False)
        self.tag_table.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.tag_table.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeToContents)
        self.tag_table.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeToContents)
        self.tag_table.horizontalHeader().setSectionResizeMode(3, QHeaderView.ResizeToContents)
        splitter.addWidget(self.tag_table)

        member_box = QGroupBox("UDT / Structure Members (select a member for nested queries)")
        member_layout = QVBoxLayout(member_box)
        self.member_table = QTableWidget(0, 3, self)
        self.member_table.setHorizontalHeaderLabels(["Member", "Data Type", "Array Length"])
        self.member_table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.member_table.setSelectionMode(QAbstractItemView.SingleSelection)
        self.member_table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.member_table.setAlternatingRowColors(True)
        self.member_table.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.member_table.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeToContents)
        self.member_table.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeToContents)
        member_layout.addWidget(self.member_table)
        splitter.addWidget(member_box)
        splitter.setSizes([250, 250])
        root.addWidget(splitter, 1)

        self.preview_label = QLabel("Select a tag to insert.", self)
        self.preview_label.setObjectName("mutedLabel")
        root.addWidget(self.preview_label)

        btn_row = QHBoxLayout()
        self.use_tag_btn = QPushButton("Use Selected Tag", self)
        self.use_tag_btn.setObjectName("primaryButton")
        self.use_tag_btn.setEnabled(False)

        self.use_child_btn = QPushButton("Use Child Array", self)
        self.use_child_btn.setEnabled(False)

        self.use_both_btn = QPushButton("Use All Parents × Children", self)
        self.use_both_btn.setEnabled(False)

        cancel_btn = QPushButton("Cancel", self)

        btn_row.addWidget(self.use_tag_btn)
        btn_row.addWidget(self.use_child_btn)
        btn_row.addWidget(self.use_both_btn)
        btn_row.addStretch()
        btn_row.addWidget(cancel_btn)
        root.addLayout(btn_row)

        self.search_input.textChanged.connect(self._refresh_tags)
        self.scope_combo.currentIndexChanged.connect(self._refresh_tags)
        self.tag_table.itemSelectionChanged.connect(self._on_tag_selected)
        self.tag_table.cellDoubleClicked.connect(lambda _r, _c: self._accept_tag())
        self.member_table.itemSelectionChanged.connect(self._update_buttons)
        self.member_table.cellDoubleClicked.connect(lambda _r, _c: self._accept_child())

        self.use_tag_btn.clicked.connect(self._accept_tag)
        self.use_child_btn.clicked.connect(self._accept_child)
        self.use_both_btn.clicked.connect(self._accept_both)
        cancel_btn.clicked.connect(self.reject)

        self._refresh_tags()

    def _active_dims(self, tag_def: dict[str, Any]) -> list[int]:
        raw = tag_def.get("dimensions", [])
        if isinstance(raw, (list, tuple)):
            return [int(d) for d in raw if isinstance(d, int) and d > 0]
        return []

    def _refresh_tags(self) -> None:
        query = self.search_input.text().strip().lower()
        scope_filter = self.scope_combo.currentText()

        matched: list[str] = []
        for key in sorted(self._tags.keys(), key=str.lower):
            tdef = self._tags[key]
            is_prog = key.startswith("Program:")
            if scope_filter == "Controller" and is_prog:
                continue
            if scope_filter == "Program" and not is_prog:
                continue
            dtype = str(tdef.get("data_type_name", ""))
            if query and query not in key.lower() and query not in dtype.lower():
                continue
            matched.append(key)

        self._filtered_keys = matched
        self.tag_table.setRowCount(len(matched))
        for row, key in enumerate(matched):
            tdef = self._tags[key]
            dims = self._active_dims(tdef)
            dims_text = f"[{', '.join(map(str, dims))}]" if dims else "scalar"
            scope = "Program" if key.startswith("Program:") else "Controller"
            self.tag_table.setItem(row, 0, QTableWidgetItem(key))
            self.tag_table.setItem(row, 1, QTableWidgetItem(str(tdef.get("data_type_name", ""))))
            self.tag_table.setItem(row, 2, QTableWidgetItem(dims_text))
            self.tag_table.setItem(row, 3, QTableWidgetItem(scope))

        self._current_tag_key = None
        self._current_members = []
        self.member_table.setRowCount(0)
        self._update_buttons()

    def _on_tag_selected(self) -> None:
        row = self.tag_table.currentRow()
        if row < 0 or row >= len(self._filtered_keys):
            self._current_tag_key = None
            self._current_members = []
            self.member_table.setRowCount(0)
            self._update_buttons()
            return

        key = self._filtered_keys[row]
        self._current_tag_key = key
        tdef = self._tags[key]
        self._current_members = []

        if tdef.get("tag_type") == "struct":
            dt = tdef.get("data_type")
            if not (isinstance(dt, dict) and "internal_tags" in dt):
                dt = self._data_types.get(tdef.get("data_type_name", ""))
            if isinstance(dt, dict):
                internal = dt.get("internal_tags", {})
                attrs = dt.get("attributes") or list(internal.keys())
                for name in attrs:
                    mdef = internal.get(name)
                    if not mdef:
                        continue
                    self._current_members.append(
                        {
                            "name": name,
                            "type": str(mdef.get("data_type_name", "")),
                            "array": int(mdef.get("array", 0) or 0),
                        }
                    )

        self.member_table.setRowCount(len(self._current_members))
        for r_idx, member in enumerate(self._current_members):
            arr_text = f"[{member['array']}]" if member["array"] > 0 else "scalar"
            self.member_table.setItem(r_idx, 0, QTableWidgetItem(member["name"]))
            self.member_table.setItem(r_idx, 1, QTableWidgetItem(member["type"]))
            self.member_table.setItem(r_idx, 2, QTableWidgetItem(arr_text))

        self._update_buttons()

    def _build_tag_query(self) -> str:
        if not self._current_tag_key:
            return ""
        tdef = self._tags[self._current_tag_key]
        dims = self._active_dims(tdef)
        if not dims:
            return self._current_tag_key
        if len(dims) == 1:
            return f"{self._current_tag_key}[0]{{{dims[0]}}}"
        total = 1
        for d in dims:
            total *= d
        zeros = ",".join("0" for _ in dims)
        return f"{self._current_tag_key}[{zeros}]{{{total}}}"

    def _build_child_queries(self) -> tuple[str, str]:
        if not self._current_tag_key:
            return "", ""
        m_row = self.member_table.currentRow()
        if m_row < 0 or m_row >= len(self._current_members):
            return "", ""
        member = self._current_members[m_row]
        tdef = self._tags[self._current_tag_key]
        dims = self._active_dims(tdef)
        m_name = member["name"]
        m_len = member["array"]

        if dims and len(dims) == 1:
            if m_len > 0:
                child_only = f"{self._current_tag_key}[0].{m_name}[0]{{{m_len}}}"
                both = f"{self._current_tag_key}[0]{{{dims[0]}}}.{m_name}[0]{{{m_len}}}"
                return child_only, both
            return f"{self._current_tag_key}[0]{{{dims[0]}}}.{m_name}", ""
        if m_len > 0:
            return f"{self._current_tag_key}.{m_name}[0]{{{m_len}}}", ""
        return f"{self._current_tag_key}.{m_name}", ""

    def _update_buttons(self) -> None:
        tag_q = self._build_tag_query()
        child_q, both_q = self._build_child_queries()

        self.use_tag_btn.setEnabled(bool(tag_q))
        self.use_child_btn.setEnabled(bool(child_q))
        self.use_both_btn.setEnabled(bool(both_q))

        self.use_child_btn.setText(
            f"Use Child Array ({child_q})" if child_q else "Use Child Array"
        )
        self.use_both_btn.setText(
            f"Use All Parents × Children ({both_q})"
            if both_q
            else "Use All Parents × Children"
        )
        self.preview_label.setText(
            f"Tag query: {tag_q}" if tag_q else "Select a tag to insert."
        )

    def _accept_tag(self) -> None:
        q = self._build_tag_query()
        if q:
            self.selected_query = q
            self.accept()

    def _accept_child(self) -> None:
        child_q, _ = self._build_child_queries()
        if child_q:
            self.selected_query = child_q
            self.accept()

    def _accept_both(self) -> None:
        _, both_q = self._build_child_queries()
        if both_q:
            self.selected_query = both_q
            self.accept()


class MainWindow(QMainWindow):
    """Main application window for Tag Reader Tool."""

    def __init__(self, settings: QSettings | None = None) -> None:
        super().__init__()
        self.settings = settings or QSettings("PM Development", "Tag Reader Tool")
        self.session = PlcSessionManager()

        self._active_workers: set[QThread] = set()
        self._cancel_event: threading.Event | None = None
        self._is_busy = False
        self._is_polling = False
        self._poll_csv_path = ""
        self._poll_count = 0
        self._poll_snapshot: dict[str, Any] | None = None
        self._poll_header: list[str] = []
        self._poll_rows: list[list[Any]] = []
        self._poll_raw_history: list[tuple[str, dict[str, Any]]] = []

        self._last_batch: ReadBatchResult | None = None
        self._last_read_tag_text = ""

        self._connected_tags: dict[str, Any] = {}
        self._connected_data_types: dict[str, Any] = {}
        self._connected_info: dict[str, Any] = {}
        self._connected_is_demo = False
        self._connected_identity_name: str | None = None
        self._last_exported_path = ""
        self._last_raw_path = ""
        self._presets: dict[str, str] = {}
        self._ip_identities: dict[str, str] = {}
        self._recent_ips: list[str] = []

        self._chart_popout: LiveChartPopoutWindow | None = None
        self._is_chart_popped_out = False

        self._poll_timer = QTimer(self)
        self._poll_timer.timeout.connect(self._on_poll_tick)

        self._busy_timer = QTimer(self)
        self._busy_timer.setInterval(500)
        self._busy_timer.timeout.connect(self._on_busy_timer_tick)
        self._busy_base_text = ""
        self._busy_started = 0.0
        self._busy_timeout_sec = 0.0
        self._busy_timeout_conf = 0.0

        self.setWindowTitle(f"Tag Reader Tool v{__version__}")
        self.setMinimumSize(940, 780)
        self.resize(1040, 860)

        self._build_menus()
        self._build_ui()
        self._build_status_bar()
        self._connect_signals()
        self._load_settings()
        self._update_query_hint()
        self._update_badges()
        self._update_connection_ui(False)

    def _build_menus(self) -> None:
        mb = self.menuBar()

        # File menu
        file_menu = mb.addMenu("&File")
        self.manage_identities_action = QAction("Manage PLC Identities...", self)
        self.open_folder_action = QAction("Open Save Folder", self)
        self.open_folder_action.setShortcut(QKeySequence("Ctrl+O"))
        self.open_last_file_action = QAction("Open Last Exported File", self)
        self.open_last_file_action.setShortcut(QKeySequence("Ctrl+Shift+O"))
        self.open_last_file_action.setEnabled(False)
        self.save_preset_action = QAction("Save Current Tag as Preset...", self)
        self.exit_action = QAction("Exit", self)
        self.exit_action.setShortcut(QKeySequence("Ctrl+Q"))

        file_menu.addAction(self.manage_identities_action)
        file_menu.addSeparator()
        file_menu.addAction(self.open_folder_action)
        file_menu.addAction(self.open_last_file_action)
        file_menu.addSeparator()
        file_menu.addAction(self.save_preset_action)
        file_menu.addSeparator()
        file_menu.addAction(self.exit_action)

        # Options menu
        opts_menu = mb.addMenu("&Options")
        self.demo_mode_action = QAction("Use Simulated PLC (Demo Mode)", self, checkable=True)
        self.skip_program_tags_action = QAction(
            "Skip Program Tags on Connect (Faster)", self, checkable=True
        )
        self.timestamp_action = QAction("Timestamp Filenames", self, checkable=True)
        self.debug_log_action = QAction("Enable Debug Logging", self, checkable=True)
        self.open_log_action = QAction("Open Debug Log File", self)

        opts_menu.addAction(self.demo_mode_action)
        opts_menu.addAction(self.skip_program_tags_action)
        opts_menu.addSeparator()

        round_menu = opts_menu.addMenu("Round Floats")
        self.round_group = QActionGroup(self)
        self.round_group.setExclusive(True)
        self._round_actions: dict[int | None, QAction] = {}
        for label, digits in _ROUND_OPTIONS:
            act = QAction(label, self, checkable=True)
            act.setData(digits)
            act.triggered.connect(lambda _c, d=digits: self._set_round_digits(d))
            self.round_group.addAction(act)
            round_menu.addAction(act)
            self._round_actions[digits] = act
        self._round_actions[None].setChecked(True)

        opts_menu.addAction(self.timestamp_action)
        opts_menu.addSeparator()

        theme_menu = opts_menu.addMenu("Theme")
        self.theme_group = QActionGroup(self)
        self.theme_group.setExclusive(True)
        self._theme_actions: dict[str, QAction] = {}
        for label, mode in [("Dark", "dark"), ("Light", "light"), ("System", "system")]:
            act = QAction(label, self, checkable=True)
            act.setData(mode)
            act.triggered.connect(lambda _c, m=mode: self._set_theme(m))
            self.theme_group.addAction(act)
            theme_menu.addAction(act)
            self._theme_actions[mode] = act
        self._theme_actions["dark"].setChecked(True)

        opts_menu.addSeparator()
        opts_menu.addAction(self.debug_log_action)
        opts_menu.addAction(self.open_log_action)

        # Help menu
        help_menu = mb.addMenu("&Help")
        self.help_action = QAction("Usage Guide", self)
        self.help_action.setShortcut(QKeySequence("F1"))
        help_menu.addAction(self.help_action)

        demo_menu = help_menu.addMenu("Load Demo Example")
        for label, query in DEMO_EXAMPLES:
            act = QAction(label, self)
            act.triggered.connect(lambda _c, q=query: self._load_demo_example(q))
            demo_menu.addAction(act)

        help_menu.addSeparator()
        self.about_action = QAction("About", self)
        help_menu.addAction(self.about_action)

    def _build_ui(self) -> None:
        central = QWidget(self)
        root = QVBoxLayout(central)
        root.setContentsMargins(12, 10, 12, 8)
        root.setSpacing(8)

        # ── Group 1: PLC Connection ────────────────────────────────────────
        conn_group = QGroupBox("PLC Connection", central)
        conn_group.setSizePolicy(QSizePolicy.Preferred, QSizePolicy.Maximum)
        conn_v = QVBoxLayout(conn_group)
        conn_v.setSpacing(6)

        conn_row = QHBoxLayout()
        conn_row.addWidget(QLabel("PLC IP / Path:"))
        self.ip_combo = QComboBox(conn_group)
        self.ip_combo.setEditable(True)
        self.ip_combo.setInsertPolicy(QComboBox.NoInsert)
        self.ip_combo.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
        self.ip_combo.lineEdit().setPlaceholderText(
            "e.g. CompanyX, 192.168.1.10/2, or sim://demo"
        )
        self.ip_combo.lineEdit().setClearButtonEnabled(True)
        self.ip_combo.setToolTip(
            "Accepts a saved identity name (e.g. CompanyX), an IP/slot path "
            "(e.g. 192.168.1.10/2), or sim://demo for offline testing."
        )
        self.ip_completer_model = QStringListModel(self)
        self.ip_completer = QCompleter(self.ip_completer_model, self)
        self.ip_completer.setCaseSensitivity(Qt.CaseInsensitive)
        self.ip_completer.setFilterMode(Qt.MatchContains)
        self.ip_combo.lineEdit().setCompleter(self.ip_completer)
        conn_row.addWidget(self.ip_combo, 1)

        self.identities_btn = QPushButton("Identities...", conn_group)
        self.identities_btn.setToolTip("Manage named PLC IP addresses (e.g. CompanyX).")
        conn_row.addWidget(self.identities_btn)

        conn_row.addWidget(QLabel("Timeout (s):"))
        self.timeout_spin = QSpinBox(conn_group)
        self.timeout_spin.setRange(1, 60)
        self.timeout_spin.setValue(5)
        self.timeout_spin.setToolTip("Socket timeout in seconds for real PLC connections.")
        conn_row.addWidget(self.timeout_spin)

        self.demo_checkbox = QCheckBox("Demo PLC", conn_group)
        self.demo_checkbox.setToolTip("Use the built-in simulated PLC with no hardware required.")
        conn_row.addWidget(self.demo_checkbox)

        self.connect_btn = QPushButton("Connect", conn_group)
        self.browse_tags_btn = QPushButton("Browse Tags...", conn_group)
        self.browse_tags_btn.setEnabled(False)
        conn_row.addWidget(self.connect_btn)
        conn_row.addWidget(self.browse_tags_btn)
        conn_v.addLayout(conn_row)

        self.conn_info_label = QLabel("Not connected (reads connect on demand).", conn_group)
        self.conn_info_label.setObjectName("mutedLabel")
        conn_v.addWidget(self.conn_info_label)
        root.addWidget(conn_group)

        # ── Group 2: Tag Query ─────────────────────────────────────────────
        tag_group = QGroupBox("Tag Query", central)
        tag_group.setSizePolicy(QSizePolicy.Preferred, QSizePolicy.Maximum)
        tag_v = QVBoxLayout(tag_group)
        tag_v.setSpacing(6)

        # Dedicated middle container keeps Tag(s): label and Multi-Tag button rock-steady
        tag_top_row = QHBoxLayout()
        tag_label = QLabel("Tag(s):", tag_group)
        tag_label.setContentsMargins(0, 5, 0, 0)
        tag_top_row.addWidget(tag_label, 0, Qt.AlignTop)

        tag_input_stack = QVBoxLayout()
        tag_input_stack.setContentsMargins(0, 0, 0, 0)
        tag_input_stack.setSpacing(0)

        self.tag_combo = QComboBox(tag_group)
        self.tag_combo.setEditable(True)
        self.tag_combo.setInsertPolicy(QComboBox.NoInsert)
        self.tag_combo.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
        self.tag_combo.lineEdit().setPlaceholderText(
            "e.g. Stations[3].PressA_Force[0]{11} or Stations[0]{5}.PressA_Force[0]{11}"
        )
        self.tag_combo.lineEdit().setClearButtonEnabled(True)
        self.tag_completer_model = QStringListModel(self)
        self.tag_completer = QCompleter(self.tag_completer_model, self)
        self.tag_completer.setCaseSensitivity(Qt.CaseInsensitive)
        self.tag_completer.setFilterMode(Qt.MatchContains)
        self.tag_combo.lineEdit().setCompleter(self.tag_completer)
        tag_input_stack.addWidget(self.tag_combo)

        self.multi_tag_edit = QPlainTextEdit(tag_group)
        self.multi_tag_edit.setPlaceholderText(
            "Enter one tag query per line (or separate with ';')...\n"
            "Example:\nStations[0]{6}.PartID\nStations[0]{6}.Status\nStations[0]{6}.RejectCode"
        )
        self.multi_tag_edit.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
        self.multi_tag_edit.setFixedHeight(68)
        self.multi_tag_edit.setVisible(False)
        tag_input_stack.addWidget(self.multi_tag_edit)

        tag_top_row.addLayout(tag_input_stack, 1)

        self.multi_tag_toggle = QPushButton("Multi-Tag", tag_group)
        self.multi_tag_toggle.setCheckable(True)
        self.multi_tag_toggle.setToolTip("Switch to a multi-line box for pasting vertical tag lists.")
        tag_top_row.addWidget(self.multi_tag_toggle, 0, Qt.AlignTop)
        tag_v.addLayout(tag_top_row)

        self.query_hint_label = QLabel("", tag_group)
        self.query_hint_label.setObjectName("mutedLabel")
        self.query_hint_label.setWordWrap(True)
        tag_v.addWidget(self.query_hint_label)

        preset_row = QHBoxLayout()
        preset_row.addWidget(QLabel("Preset:"))
        self.preset_combo = QComboBox(tag_group)
        self.preset_combo.setMinimumWidth(200)
        self.preset_save_btn = QPushButton("Save", tag_group)
        self.preset_delete_btn = QPushButton("Delete", tag_group)
        preset_row.addWidget(self.preset_combo, 1)
        preset_row.addWidget(self.preset_save_btn)
        preset_row.addWidget(self.preset_delete_btn)
        preset_row.addStretch(1)
        tag_v.addLayout(preset_row)
        root.addWidget(tag_group)

        # ── Group 3: Output & Export ───────────────────────────────────────
        out_group = QGroupBox("Output && Export", central)
        out_group.setSizePolicy(QSizePolicy.Preferred, QSizePolicy.Maximum)
        out_form = QFormLayout(out_group)
        out_form.setSpacing(6)
        out_form.setLabelAlignment(Qt.AlignRight | Qt.AlignVCenter)

        self.file_name_input = QLineEdit(out_group)
        self.file_name_input.setPlaceholderText("Optional — defaults to tag name")
        self.file_name_input.setClearButtonEnabled(True)
        out_form.addRow("Output File:", self.file_name_input)

        folder_row = QHBoxLayout()
        self.csv_save_path_input = QLineEdit(out_group)
        self.csv_save_path_input.setPlaceholderText(
            f"Optional — defaults to {get_default_save_location()}"
        )
        self.csv_save_path_input.setClearButtonEnabled(True)
        self.browse_folder_btn = QPushButton("Browse...", out_group)
        self.open_folder_btn = QPushButton("Open", out_group)
        folder_row.addWidget(self.csv_save_path_input, 1)
        folder_row.addWidget(self.browse_folder_btn)
        folder_row.addWidget(self.open_folder_btn)
        out_form.addRow("Save Folder:", folder_row)

        opt_row = QHBoxLayout()
        self.layout_combo = QComboBox(out_group)
        for label, value in _LAYOUT_OPTIONS:
            self.layout_combo.addItem(label, value)
        self.layout_combo.setToolTip(
            "Wide: 1 row per outer index, 1 col per nested element.\n"
            "Compact Wide: nested scalar arrays collapsed to comma-separated cells.\n"
            "Multi-Index (Long): explicit index columns for nested arrays."
        )

        self.format_combo = QComboBox(out_group)
        for label, ext in _FORMAT_OPTIONS:
            self.format_combo.addItem(label, ext)

        self.raw_csv_checkbox = QCheckBox("Also save _raw CSV", out_group)
        opt_row.addWidget(QLabel("Layout:"))
        opt_row.addWidget(self.layout_combo)
        opt_row.addSpacing(10)
        opt_row.addWidget(QLabel("Format:"))
        opt_row.addWidget(self.format_combo)
        opt_row.addSpacing(10)
        opt_row.addWidget(self.raw_csv_checkbox)
        opt_row.addStretch()
        out_form.addRow("Options:", opt_row)
        root.addWidget(out_group)

        # ── Action Bar ─────────────────────────────────────────────────────
        action_bar = QHBoxLayout()
        self.read_btn = QPushButton("Read", central)
        self.read_btn.setObjectName("primaryButton")
        self.read_btn.setToolTip("Read tag(s) into preview without exporting. (Enter / Ctrl+Enter)")

        self.read_export_btn = QPushButton("Read && Export", central)
        self.read_export_btn.setToolTip("Read tag(s) and export immediately. (Ctrl+Shift+Enter)")

        self.export_btn = QPushButton("Export", central)
        self.export_btn.setEnabled(False)
        self.export_btn.setToolTip("Export currently loaded table/poll data without re-reading. (Ctrl+S)")

        self.poll_btn = QPushButton("Start Polling", central)
        self.poll_interval_spin = QSpinBox(central)
        self.poll_interval_spin.setRange(1, 3600)
        self.poll_interval_spin.setValue(5)
        self.poll_interval_spin.setSuffix(" s")
        self.poll_interval_spin.setToolTip("Interval between poll reads.")

        self.poll_live_chart_checkbox = QCheckBox("Live Chart", central)
        self.poll_live_chart_checkbox.setChecked(True)
        self.poll_live_chart_checkbox.setToolTip("Plot numeric/boolean values on the Live Chart tab while polling.")

        self.poll_auto_save_checkbox = QCheckBox("Auto-save CSV", central)
        self.poll_auto_save_checkbox.setChecked(False)
        self.poll_auto_save_checkbox.setToolTip("When checked, stream each poll sample directly to a rolling CSV file.")

        self.cancel_btn = QPushButton("Cancel", central)
        self.cancel_btn.setEnabled(False)

        action_bar.addWidget(self.read_btn)
        action_bar.addWidget(self.read_export_btn)
        action_bar.addWidget(self.export_btn)
        action_bar.addSpacing(12)
        action_bar.addWidget(self.poll_btn)
        action_bar.addWidget(QLabel("every"))
        action_bar.addWidget(self.poll_interval_spin)
        action_bar.addWidget(self.poll_live_chart_checkbox)
        action_bar.addWidget(self.poll_auto_save_checkbox)
        action_bar.addStretch()
        action_bar.addWidget(self.cancel_btn)
        root.addLayout(action_bar)

        # ── Group 4: Data Preview (Tabbed: Table | Live Chart) ─────────────
        preview_group = QGroupBox("Data Preview", central)
        preview_group.setMinimumHeight(290)
        preview_v = QVBoxLayout(preview_group)
        preview_v.setSpacing(6)

        summary_row = QHBoxLayout()
        self.preview_summary_label = QLabel("No data read yet.", preview_group)
        self.preview_summary_label.setObjectName("mutedLabel")
        self.open_file_btn = QPushButton("Open File", preview_group)
        self.open_file_btn.setEnabled(False)
        self.open_export_folder_btn = QPushButton("Open Folder", preview_group)
        self.open_export_folder_btn.setEnabled(False)
        summary_row.addWidget(self.preview_summary_label, 1)
        summary_row.addWidget(self.open_file_btn)
        summary_row.addWidget(self.open_export_folder_btn)
        preview_v.addLayout(summary_row)

        self.preview_tabs = QTabWidget(preview_group)

        # Tab 0: Table
        self.table_model = PreviewTableModel(self)
        self.preview_table = QTableView(self.preview_tabs)
        self.preview_table.setModel(self.table_model)
        self.preview_table.setAlternatingRowColors(True)
        self.preview_table.setSelectionBehavior(QAbstractItemView.SelectItems)
        self.preview_table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.preview_table.horizontalHeader().setStretchLastSection(False)
        self.preview_table.verticalHeader().setDefaultSectionSize(24)
        self.preview_tabs.addTab(self.preview_table, "Table")

        # Tab 1: Live Chart (with pop-out placeholder)
        self._chart_tab_container = QWidget(self.preview_tabs)
        self._chart_tab_layout = QVBoxLayout(self._chart_tab_container)
        self._chart_tab_layout.setContentsMargins(6, 6, 6, 6)

        self.live_chart_widget = LiveChartWidget(self._chart_tab_container)
        self._chart_tab_layout.addWidget(self.live_chart_widget, 1)

        self._chart_popped_placeholder = QWidget(self._chart_tab_container)
        ph_layout = QVBoxLayout(self._chart_popped_placeholder)
        ph_layout.addStretch()
        ph_label = QLabel("Live Chart is open in a separate window.", self._chart_popped_placeholder)
        ph_label.setAlignment(Qt.AlignCenter)
        ph_label.setObjectName("mutedLabel")
        self.bring_chart_back_btn = QPushButton("Bring Chart Back", self._chart_popped_placeholder)
        ph_btn_row = QHBoxLayout()
        ph_btn_row.addStretch()
        ph_btn_row.addWidget(self.bring_chart_back_btn)
        ph_btn_row.addStretch()
        ph_layout.addWidget(ph_label)
        ph_layout.addLayout(ph_btn_row)
        ph_layout.addStretch()
        self._chart_popped_placeholder.setVisible(False)
        self._chart_tab_layout.addWidget(self._chart_popped_placeholder, 1)

        self.preview_tabs.addTab(self._chart_tab_container, "Live Chart")
        preview_v.addWidget(self.preview_tabs, 1)
        root.addWidget(preview_group, 1)

        self.setCentralWidget(central)

        # Keyboard shortcuts
        self._shortcut_read = QShortcut(QKeySequence("Ctrl+Return"), self)
        self._shortcut_read.activated.connect(lambda: self._start_read(mode="read"))
        self._shortcut_read_export = QShortcut(QKeySequence("Ctrl+Shift+Return"), self)
        self._shortcut_read_export.activated.connect(lambda: self._start_read(mode="export"))
        self._shortcut_export = QShortcut(QKeySequence("Ctrl+S"), self)
        self._shortcut_export.activated.connect(self._export_current_data)
        self._shortcut_copy = QShortcut(QKeySequence.Copy, self.preview_table)
        self._shortcut_copy.activated.connect(self._copy_table_selection)

    def _build_status_bar(self) -> None:
        sb = self.statusBar()
        self.status_label = QLabel("Ready", self)
        sb.addWidget(self.status_label, 1)

        self.progress_bar = QProgressBar(self)
        self.progress_bar.setRange(0, 0)
        self.progress_bar.setTextVisible(False)
        self.progress_bar.setVisible(False)
        sb.addPermanentWidget(self.progress_bar)

        self.demo_badge = QLabel("DEMO PLC", self)
        self.demo_badge.setObjectName("statusBadge")
        self.demo_badge.setVisible(False)
        sb.addPermanentWidget(self.demo_badge)

        self.round_badge = QLabel("", self)
        self.round_badge.setObjectName("statusBadge")
        self.round_badge.setVisible(False)
        sb.addPermanentWidget(self.round_badge)

        self.log_badge = QLabel("DEBUG LOG", self)
        self.log_badge.setObjectName("statusBadge")
        self.log_badge.setVisible(False)
        sb.addPermanentWidget(self.log_badge)

    def _connect_signals(self) -> None:
        # Menus
        self.manage_identities_action.triggered.connect(self._open_identities_dialog)
        self.open_folder_action.triggered.connect(self._open_current_save_folder)
        self.open_last_file_action.triggered.connect(self._open_last_file)
        self.save_preset_action.triggered.connect(self._save_preset)
        self.exit_action.triggered.connect(self.close)

        self.demo_mode_action.toggled.connect(self._on_demo_toggled)
        self.demo_checkbox.toggled.connect(self._on_demo_checkbox_toggled)
        self.skip_program_tags_action.toggled.connect(self._persist_options)
        self.timestamp_action.toggled.connect(self._persist_options)
        self.debug_log_action.toggled.connect(self._on_debug_log_toggled)
        self.open_log_action.triggered.connect(self._open_log_file)
        self.help_action.triggered.connect(self._show_help)
        self.about_action.triggered.connect(self._show_about)

        # Controls
        self.identities_btn.clicked.connect(self._open_identities_dialog)
        self.connect_btn.clicked.connect(self._on_connect_clicked)
        self.browse_tags_btn.clicked.connect(self._open_tag_browser)

        # Enter always triggers Read (never accidental export)
        self.ip_combo.lineEdit().returnPressed.connect(lambda: self._start_read(mode="read"))
        self.tag_combo.lineEdit().returnPressed.connect(lambda: self._start_read(mode="read"))
        self.file_name_input.returnPressed.connect(lambda: self._start_read(mode="read"))
        self.csv_save_path_input.returnPressed.connect(lambda: self._start_read(mode="read"))

        self.tag_combo.editTextChanged.connect(lambda _t: self._update_query_hint())
        self.multi_tag_edit.textChanged.connect(self._update_query_hint)
        self.multi_tag_toggle.toggled.connect(self._on_multi_tag_toggled)

        self.preset_combo.activated.connect(self._on_preset_selected)
        self.preset_save_btn.clicked.connect(self._save_preset)
        self.preset_delete_btn.clicked.connect(self._delete_preset)

        self.browse_folder_btn.clicked.connect(self._browse_save_folder)
        self.open_folder_btn.clicked.connect(self._open_current_save_folder)

        self.layout_combo.currentIndexChanged.connect(self._on_layout_changed)
        self.format_combo.currentIndexChanged.connect(lambda _i: self._persist_options())
        self.raw_csv_checkbox.toggled.connect(self._persist_options)
        self.timeout_spin.valueChanged.connect(lambda _v: self._persist_options())
        self.poll_live_chart_checkbox.toggled.connect(self._persist_options)
        self.poll_auto_save_checkbox.toggled.connect(self._persist_options)

        self.read_btn.clicked.connect(lambda: self._start_read(mode="read"))
        self.read_export_btn.clicked.connect(lambda: self._start_read(mode="export"))
        self.export_btn.clicked.connect(self._export_current_data)
        self.poll_btn.clicked.connect(self._toggle_polling)
        self.cancel_btn.clicked.connect(self._cancel_active_operation)

        self.open_file_btn.clicked.connect(self._open_last_file)
        self.open_export_folder_btn.clicked.connect(self._open_last_export_folder)

        self.live_chart_widget.popout_requested.connect(self._toggle_chart_popout)
        self.bring_chart_back_btn.clicked.connect(self._dock_chart_back)

    # ── PLC Identities ─────────────────────────────────────────────────────

    @staticmethod
    def _format_identity_entry(name: str, ip: str) -> str:
        return f"{name} ({ip})"

    def _resolve_ip_input(self, raw_text: str) -> tuple[str, str | None]:
        """Resolve an identity name, formatted 'Name (ip)', or raw IP to (ip, name)."""
        cleaned = raw_text.strip()
        if not cleaned:
            return "", None

        # Exact identity name match (case-insensitive)
        for name, ip in self._ip_identities.items():
            if name.lower() == cleaned.lower():
                return ip, name

        # Formatted dropdown label "Name (ip)"
        match = _IDENTITY_ENTRY_RE.match(cleaned)
        if match:
            cand_name = match.group(1).strip()
            cand_ip = match.group(2).strip()
            for name, ip in self._ip_identities.items():
                if name.lower() == cand_name.lower() and ip == cand_ip:
                    return ip, name

        # Raw IP matching a saved identity value
        for name, ip in self._ip_identities.items():
            if ip.lower() == cleaned.lower():
                return ip, name

        return cleaned, None

    def _refresh_ip_combo(self, keep_text: str | None = None) -> None:
        current = self.ip_combo.currentText() if keep_text is None else keep_text
        items: list[str] = []
        identity_ips_lower = {ip.lower() for ip in self._ip_identities.values()}
        completer_entries: list[str] = []

        for name in sorted(self._ip_identities.keys(), key=str.lower):
            ip = self._ip_identities[name]
            formatted = self._format_identity_entry(name, ip)
            items.append(formatted)
            completer_entries.extend([name, formatted, ip])

        for ip in self._recent_ips:
            if ip.lower() not in identity_ips_lower:
                items.append(ip)
                completer_entries.append(ip)

        self.ip_combo.blockSignals(True)
        self.ip_combo.clear()
        self.ip_combo.addItems(items[: MAX_RECENT_ITEMS + len(self._ip_identities)])
        self.ip_combo.setEditText(current)
        self.ip_combo.blockSignals(False)

        self.ip_completer_model.setStringList(completer_entries)

    def _open_identities_dialog(self) -> None:
        raw_ip, _ = self._resolve_ip_input(self.ip_combo.currentText())
        dlg = PlcIdentitiesDialog(self._ip_identities, initial_ip=raw_ip, parent=self)
        dlg.exec()
        self._ip_identities = dlg.identities
        if dlg.selected_identity_name and dlg.selected_identity_name in self._ip_identities:
            chosen = dlg.selected_identity_name
            display = self._format_identity_entry(chosen, self._ip_identities[chosen])
            self._refresh_ip_combo(keep_text=display)
            self.status_label.setText(f"Selected PLC identity '{chosen}'.")
        else:
            self._refresh_ip_combo()
        self._persist_options()

    # ── Settings Persistence ───────────────────────────────────────────────

    def _load_settings(self) -> None:
        try:
            raw_ids = self.settings.value("plc_identities_json", "{}")
            loaded_ids = json.loads(str(raw_ids))
            if isinstance(loaded_ids, dict):
                self._ip_identities = {str(k): str(v) for k, v in loaded_ids.items()}
        except Exception:
            self._ip_identities = {}

        self._recent_ips = self._read_str_list("recent_ips")
        last_ip = str(self.settings.value("ip", "")).strip()
        if last_ip and last_ip not in self._recent_ips:
            resolved_ip, matched_name = self._resolve_ip_input(last_ip)
            if not matched_name and resolved_ip:
                self._recent_ips.insert(0, resolved_ip)
        self._refresh_ip_combo(keep_text=last_ip)

        recent_tags = self._read_str_list("recent_tags")
        last_tag = str(self.settings.value("tag", "")).strip()
        if last_tag and last_tag not in recent_tags:
            recent_tags.insert(0, last_tag)
        self._set_combo_items(self.tag_combo, recent_tags, last_tag)

        self.file_name_input.setText(str(self.settings.value("file", "")))
        self.csv_save_path_input.setText(str(self.settings.value("save_path", "")))
        self.raw_csv_checkbox.setChecked(self.settings.value("raw", False, type=bool))
        self.timeout_spin.setValue(max(1, int(self.settings.value("timeout", 5, type=int))))
        self.poll_interval_spin.setValue(
            max(1, int(self.settings.value("poll_interval", 5, type=int)))
        )
        self.poll_live_chart_checkbox.setChecked(
            self.settings.value("poll_live_chart", True, type=bool)
        )
        self.poll_auto_save_checkbox.setChecked(
            self.settings.value("poll_auto_save", False, type=bool)
        )

        # Backwards-compatible migration from legacy compact_wide bool
        saved_layout = self.settings.value("layout", None)
        if saved_layout is None:
            legacy_compact = self.settings.value("compact_wide", False, type=bool)
            saved_layout = "compact" if legacy_compact else "wide"
        idx = self.layout_combo.findData(str(saved_layout))
        if idx >= 0:
            self.layout_combo.blockSignals(True)
            self.layout_combo.setCurrentIndex(idx)
            self.layout_combo.blockSignals(False)

        saved_ext = str(self.settings.value("export_ext", ".csv"))
        f_idx = self.format_combo.findData(saved_ext)
        if f_idx >= 0:
            self.format_combo.setCurrentIndex(f_idx)

        demo = self.settings.value("demo_mode", False, type=bool)
        self.demo_mode_action.blockSignals(True)
        self.demo_checkbox.blockSignals(True)
        self.demo_mode_action.setChecked(demo)
        self.demo_checkbox.setChecked(demo)
        self.demo_mode_action.blockSignals(False)
        self.demo_checkbox.blockSignals(False)

        skip_prog = self.settings.value("skip_program_tags", False, type=bool)
        self.skip_program_tags_action.setChecked(skip_prog)

        use_ts = self.settings.value("timestamp_files", False, type=bool)
        self.timestamp_action.setChecked(use_ts)

        round_raw = self.settings.value("round_digits", -1, type=int)
        round_val = None if round_raw < 0 else round_raw
        if round_val in self._round_actions:
            self._round_actions[round_val].setChecked(True)

        theme = str(self.settings.value("theme", "dark")).lower()
        if theme not in self._theme_actions:
            theme = "dark"
        self._theme_actions[theme].setChecked(True)
        app = QApplication.instance()
        is_dark = True
        if app is not None:
            is_dark = apply_theme(app, theme)
        self.live_chart_widget.apply_theme(is_dark)

        debug_log = self.settings.value("debug_log", False, type=bool)
        self.debug_log_action.blockSignals(True)
        self.debug_log_action.setChecked(debug_log)
        self.debug_log_action.blockSignals(False)
        if debug_log:
            set_debug_logging(True)

        try:
            raw_presets = self.settings.value("presets_json", "{}")
            loaded = json.loads(str(raw_presets))
            if isinstance(loaded, dict):
                self._presets = {str(k): str(v) for k, v in loaded.items()}
        except Exception:
            self._presets = {}
        self._refresh_preset_combo()

        geom = self.settings.value("geometry")
        if geom is not None:
            self.restoreGeometry(geom)

    def _read_str_list(self, key: str) -> list[str]:
        val = self.settings.value(key, [])
        if isinstance(val, str):
            return [val] if val.strip() else []
        if isinstance(val, (list, tuple)):
            return [str(x).strip() for x in val if str(x).strip()]
        return []

    def _set_combo_items(self, combo: QComboBox, items: list[str], text: str) -> None:
        combo.blockSignals(True)
        combo.clear()
        combo.addItems(items[:MAX_RECENT_ITEMS])
        combo.setEditText(text)
        combo.blockSignals(False)

    def _add_recent(self, combo: QComboBox, key: str, value: str) -> None:
        cleaned = value.strip()
        if not cleaned:
            return
        items = [cleaned] + [
            combo.itemText(i)
            for i in range(combo.count())
            if combo.itemText(i) != cleaned
        ]
        items = items[:MAX_RECENT_ITEMS]
        self._set_combo_items(combo, items, cleaned)
        self.settings.setValue(key, items)

    def _add_recent_ip(self, resolved_ip: str, identity_name: str | None) -> None:
        cleaned = resolved_ip.strip()
        if not cleaned:
            return
        self._recent_ips = [cleaned] + [
            ip for ip in self._recent_ips if ip.lower() != cleaned.lower()
        ]
        self._recent_ips = self._recent_ips[:MAX_RECENT_ITEMS]
        self.settings.setValue("recent_ips", self._recent_ips)

        display = (
            self._format_identity_entry(identity_name, cleaned)
            if identity_name
            else cleaned
        )
        self._refresh_ip_combo(keep_text=display)

    def _current_round_digits(self) -> int | None:
        checked = self.round_group.checkedAction()
        return checked.data() if checked else None

    def _current_theme(self) -> str:
        checked = self.theme_group.checkedAction()
        return str(checked.data()) if checked else "dark"

    def _persist_options(self) -> None:
        self.settings.setValue("raw", self.raw_csv_checkbox.isChecked())
        self.settings.setValue("layout", self.layout_combo.currentData())
        self.settings.setValue("compact_wide", self.layout_combo.currentData() == "compact")
        self.settings.setValue("export_ext", self.format_combo.currentData())
        self.settings.setValue("demo_mode", self.demo_mode_action.isChecked())
        self.settings.setValue("skip_program_tags", self.skip_program_tags_action.isChecked())
        self.settings.setValue("timestamp_files", self.timestamp_action.isChecked())
        self.settings.setValue("debug_log", self.debug_log_action.isChecked())
        self.settings.setValue("timeout", self.timeout_spin.value())
        self.settings.setValue("poll_interval", self.poll_interval_spin.value())
        self.settings.setValue("poll_live_chart", self.poll_live_chart_checkbox.isChecked())
        self.settings.setValue("poll_auto_save", self.poll_auto_save_checkbox.isChecked())
        rd = self._current_round_digits()
        self.settings.setValue("round_digits", -1 if rd is None else rd)
        self.settings.setValue("theme", self._current_theme())
        self.settings.setValue("presets_json", json.dumps(self._presets))
        self.settings.setValue("plc_identities_json", json.dumps(self._ip_identities))
        self.settings.sync()

    def _save_all_state(self) -> None:
        self.settings.setValue("ip", self.ip_combo.currentText().strip())
        self.settings.setValue("tag", self._get_tag_text().strip())
        self.settings.setValue("file", self.file_name_input.text().strip())
        self.settings.setValue("save_path", self.csv_save_path_input.text().strip())
        self.settings.setValue("geometry", self.saveGeometry())
        self._persist_options()

    # ── UI Helpers & Slots ─────────────────────────────────────────────────

    def _get_tag_text(self) -> str:
        if self.multi_tag_toggle.isChecked():
            return self.multi_tag_edit.toPlainText()
        return self.tag_combo.currentText()

    def _set_tag_text(self, text: str) -> None:
        if "\n" in text:
            self.multi_tag_toggle.setChecked(True)
            self.multi_tag_edit.setPlainText(text)
        else:
            if self.multi_tag_toggle.isChecked():
                self.multi_tag_toggle.setChecked(False)
            self.tag_combo.setEditText(text)
        self._update_query_hint()

    def _on_multi_tag_toggled(self, checked: bool) -> None:
        if checked:
            current = self.tag_combo.currentText().strip()
            if current and not self.multi_tag_edit.toPlainText().strip():
                self.multi_tag_edit.setPlainText(current)
            self.tag_combo.setVisible(False)
            self.multi_tag_edit.setVisible(True)
            self.multi_tag_edit.setFocus()
        else:
            parts = split_tag_inputs(self.multi_tag_edit.toPlainText())
            if parts:
                self.tag_combo.setEditText("; ".join(parts) if len(parts) > 1 else parts[0])
            self.multi_tag_edit.setVisible(False)
            self.tag_combo.setVisible(True)
            self.tag_combo.setFocus()
        self._update_query_hint()

    def _update_query_hint(self) -> None:
        valid, msg = describe_query(self._get_tag_text())
        self.query_hint_label.setText(msg)
        obj_name = "mutedLabel" if valid else "errorLabel"
        if self.query_hint_label.objectName() != obj_name:
            self.query_hint_label.setObjectName(obj_name)
            self.query_hint_label.style().unpolish(self.query_hint_label)
            self.query_hint_label.style().polish(self.query_hint_label)

    def _update_badges(self) -> None:
        self.demo_badge.setVisible(self.demo_mode_action.isChecked() or self._connected_is_demo)
        rd = self._current_round_digits()
        if rd is not None:
            self.round_badge.setText(f"ROUND: {rd}dp")
            self.round_badge.setVisible(True)
        else:
            self.round_badge.setVisible(False)
        self.log_badge.setVisible(self.debug_log_action.isChecked())

    def _on_demo_toggled(self, checked: bool) -> None:
        self.demo_checkbox.blockSignals(True)
        self.demo_checkbox.setChecked(checked)
        self.demo_checkbox.blockSignals(False)
        if checked and not self.ip_combo.currentText().strip():
            self.ip_combo.setEditText(DEMO_PATH)
        self._persist_options()
        self._update_badges()

    def _on_demo_checkbox_toggled(self, checked: bool) -> None:
        self.demo_mode_action.setChecked(checked)

    def _on_layout_changed(self, _index: int) -> None:
        self._persist_options()
        self._reformat_current_preview()

    def _set_round_digits(self, digits: int | None) -> None:
        if digits in self._round_actions:
            self._round_actions[digits].setChecked(True)
        self._persist_options()
        self._update_badges()
        self._reformat_current_preview()

    def _reformat_current_preview(self) -> None:
        if self._last_batch is None or self._is_polling:
            return
        header, rows = format_table(
            self._last_batch.raw_data,
            layout=str(self.layout_combo.currentData() or "wide"),
            expanded_queries=self._last_batch.expanded_queries,
            round_digits=self._current_round_digits(),
        )
        self._populate_table(header, rows)
        row_count, col_count = len(rows), len(header)
        self.preview_summary_label.setText(
            f"{row_count} row{'' if row_count == 1 else 's'} × "
            f"{col_count} column{'' if col_count == 1 else 's'} • "
            f"{self._last_batch.elapsed_sec:.2f}s • Ready to export"
        )

    def _populate_table(self, header: list[str], rows: list[list[Any]]) -> None:
        self.table_model.set_data(header, rows)
        if header and len(header) <= 25:
            self.preview_table.resizeColumnsToContents()
        elif header:
            for c in range(min(len(header), 25)):
                self.preview_table.setColumnWidth(c, 120)

    def _set_theme(self, mode: str) -> None:
        if mode in self._theme_actions:
            self._theme_actions[mode].setChecked(True)
        app = QApplication.instance()
        if app is not None:
            is_dark = apply_theme(app, mode)
            self.live_chart_widget.apply_theme(is_dark)
        self._persist_options()

    def _on_debug_log_toggled(self, enabled: bool) -> None:
        try:
            log_path = set_debug_logging(enabled)
            self.status_label.setText(
                f"Debug logging enabled → {log_path}" if enabled else "Debug logging disabled."
            )
        except Exception as exc:
            QMessageBox.warning(self, "Logging Error", f"Could not toggle debug log:\n{exc}")
            self.debug_log_action.blockSignals(True)
            self.debug_log_action.setChecked(False)
            self.debug_log_action.blockSignals(False)
        self._persist_options()
        self._update_badges()

    def _open_log_file(self) -> None:
        log_path = get_log_file_path()
        if os.path.exists(log_path):
            QDesktopServices.openUrl(QUrl.fromLocalFile(log_path))
        else:
            QMessageBox.information(
                self,
                "Debug Log",
                f"No log file exists yet at:\n{log_path}\n\n"
                "Enable Options → Enable Debug Logging to start writing logs.",
            )

    def _load_demo_example(self, query: str) -> None:
        if not self.demo_mode_action.isChecked():
            self.demo_mode_action.setChecked(True)
        if not self.ip_combo.currentText().strip() or not self._connected_is_demo:
            self.ip_combo.setEditText(DEMO_PATH)
        self._set_tag_text(query)
        self.status_label.setText(f"Loaded demo query: {query}")

    def _browse_save_folder(self) -> None:
        start = self.csv_save_path_input.text().strip() or get_default_save_location()
        selected = QFileDialog.getExistingDirectory(self, "Select Save Folder", start)
        if selected:
            self.csv_save_path_input.setText(selected)

    def _open_current_save_folder(self) -> None:
        try:
            folder = resolve_save_location(self.csv_save_path_input.text())
            QDesktopServices.openUrl(QUrl.fromLocalFile(folder))
        except ValueError as exc:
            QMessageBox.warning(self, "Invalid Folder", str(exc))

    def _open_last_file(self) -> None:
        if self._last_exported_path and os.path.exists(self._last_exported_path):
            QDesktopServices.openUrl(QUrl.fromLocalFile(self._last_exported_path))

    def _open_last_export_folder(self) -> None:
        if self._last_exported_path:
            folder = os.path.dirname(self._last_exported_path)
            if os.path.isdir(folder):
                QDesktopServices.openUrl(QUrl.fromLocalFile(folder))

    def _copy_table_selection(self) -> None:
        indexes = self.preview_table.selectionModel().selectedIndexes()
        if not indexes:
            return
        rows_map: dict[int, list[tuple[int, str]]] = {}
        for idx in indexes:
            rows_map.setdefault(idx.row(), []).append((idx.column(), str(idx.data() or "")))
        lines = []
        for r in sorted(rows_map):
            cols = [text for _, text in sorted(rows_map[r])]
            lines.append("\t".join(cols))
        QApplication.clipboard().setText("\n".join(lines))

    # ── Live Chart Pop-Out / Dock ──────────────────────────────────────────

    def _toggle_chart_popout(self) -> None:
        if self._is_chart_popped_out:
            self._dock_chart_back()
        else:
            self._pop_out_chart()

    def _pop_out_chart(self) -> None:
        if self._is_chart_popped_out:
            return
        self._is_chart_popped_out = True
        self._chart_tab_layout.removeWidget(self.live_chart_widget)

        popout = LiveChartPopoutWindow(self)
        popout.dock_requested.connect(self._dock_chart_back)
        popout.container_layout.addWidget(self.live_chart_widget, 1)
        self.live_chart_widget.set_popped_out(True)
        self.live_chart_widget.setVisible(True)
        self._chart_popped_placeholder.setVisible(True)
        self._chart_popout = popout
        popout.show()
        popout.raise_()

    def _dock_chart_back(self) -> None:
        if not self._is_chart_popped_out:
            return
        self._is_chart_popped_out = False
        popout = self._chart_popout
        self._chart_popout = None

        if popout is not None:
            popout.container_layout.removeWidget(self.live_chart_widget)

        self._chart_popped_placeholder.setVisible(False)
        self._chart_tab_layout.insertWidget(0, self.live_chart_widget, 1)
        self.live_chart_widget.set_popped_out(False)
        self.live_chart_widget.setVisible(True)

        if popout is not None:
            popout.force_close()
            popout.deleteLater()

        self.preview_tabs.setCurrentWidget(self._chart_tab_container)

    # ── Presets ────────────────────────────────────────────────────────────

    def _refresh_preset_combo(self) -> None:
        self.preset_combo.blockSignals(True)
        self.preset_combo.clear()
        self.preset_combo.addItem("— Select Preset —", "")
        for name in sorted(self._presets.keys(), key=str.lower):
            self.preset_combo.addItem(name, self._presets[name])
        self.preset_combo.blockSignals(False)

    def _on_preset_selected(self, index: int) -> None:
        query = self.preset_combo.itemData(index)
        if query:
            self._set_tag_text(str(query))

    def _save_preset(self) -> None:
        tag_text = self._get_tag_text().strip()
        if not tag_text:
            QMessageBox.information(self, "Save Preset", "Enter a tag query first.")
            return
        name, ok = QInputDialog.getText(
            self, "Save Preset", "Preset name:", text=tag_text.splitlines()[0][:40]
        )
        if ok and name.strip():
            self._presets[name.strip()] = tag_text
            self._refresh_preset_combo()
            idx = self.preset_combo.findText(name.strip())
            if idx >= 0:
                self.preset_combo.setCurrentIndex(idx)
            self._persist_options()
            self.status_label.setText(f"Saved preset '{name.strip()}'.")

    def _delete_preset(self) -> None:
        idx = self.preset_combo.currentIndex()
        if idx <= 0:
            return
        name = self.preset_combo.currentText()
        if name in self._presets:
            del self._presets[name]
            self._refresh_preset_combo()
            self._persist_options()
            self.status_label.setText(f"Deleted preset '{name}'.")

    # ── Busy / Connection State ────────────────────────────────────────────

    def _has_exportable_data(self) -> bool:
        return bool(self._poll_rows or self._last_batch is not None)

    def _set_busy(
        self,
        busy: bool,
        status_text: str = "",
        timeout_sec: float = 0.0,
    ) -> None:
        self._is_busy = busy
        self.progress_bar.setVisible(busy)
        self.cancel_btn.setEnabled(busy)

        if busy and timeout_sec > 0:
            self._busy_base_text = status_text or "Working..."
            self._busy_started = time.monotonic()
            self._busy_timeout_sec = float(timeout_sec)
            self._busy_timeout_conf = float(timeout_sec)
            self._busy_timer.start()
        elif not busy:
            self._busy_timer.stop()
            self._busy_base_text = ""
            self._busy_timeout_sec = 0.0

        lock_controls = busy
        self.ip_combo.setEnabled(not lock_controls)
        self.identities_btn.setEnabled(not lock_controls)
        self.timeout_spin.setEnabled(not lock_controls)
        self.demo_checkbox.setEnabled(not lock_controls)
        self.connect_btn.setEnabled(not lock_controls)
        self.browse_tags_btn.setEnabled((not lock_controls) and bool(self._connected_tags))
        self.tag_combo.setEnabled(not lock_controls)
        self.multi_tag_edit.setEnabled(not lock_controls)
        self.multi_tag_toggle.setEnabled(not lock_controls)
        self.file_name_input.setEnabled(not lock_controls)
        self.csv_save_path_input.setEnabled(not lock_controls)
        self.browse_folder_btn.setEnabled(not lock_controls)
        self.layout_combo.setEnabled(not lock_controls)
        self.format_combo.setEnabled(not lock_controls)
        self.raw_csv_checkbox.setEnabled(not lock_controls)
        self.read_btn.setEnabled(not lock_controls and not self._is_polling)
        self.read_export_btn.setEnabled(not lock_controls and not self._is_polling)
        self.export_btn.setEnabled(not lock_controls and self._has_exportable_data())
        self.poll_interval_spin.setEnabled(not lock_controls and not self._is_polling)
        self.poll_auto_save_checkbox.setEnabled(not lock_controls and not self._is_polling)

        if status_text:
            self.status_label.setText(status_text)

    def _on_busy_status(self, text: str) -> None:
        """Phase update from a worker thread (e.g. connecting -> uploading tag list)."""
        if not self._is_busy:
            return
        self._busy_base_text = text
        if text.startswith(("Connected.", "Uploading")):
            # The connect timeout no longer applies once the PLC answered; the tag
            # upload can legitimately take a while, so show elapsed time + hint.
            self._busy_timeout_sec = 0.0
            self._busy_base_text = f"{text} (press Cancel to abort)"
            self._busy_started = time.monotonic() if text.startswith("Connected.") else self._busy_started
        else:
            self._busy_timeout_sec = getattr(self, "_busy_timeout_conf", 0.0)
        if not self._busy_timer.isActive():
            self._busy_timer.start()
        self._on_busy_timer_tick()

    def _on_busy_timer_tick(self) -> None:
        if not self._is_busy or not self._busy_base_text:
            self._busy_timer.stop()
            return
        elapsed = int(time.monotonic() - self._busy_started)
        if self._busy_timeout_sec > 0:
            self.status_label.setText(
                f"{self._busy_base_text} ({elapsed}s / {int(self._busy_timeout_sec)}s timeout)"
            )
        else:
            self.status_label.setText(f"{self._busy_base_text} ({elapsed}s)")

    def _update_connection_ui(
        self,
        connected: bool,
        info: dict[str, Any] | None = None,
        identity_name: str | None = None,
    ) -> None:
        if connected and info:
            self._connected_tags = info.get("tags", {})
            self._connected_data_types = info.get("data_types", {})
            self._connected_info = info.get("info", {})
            self._connected_is_demo = bool(info.get("is_demo", False))
            self._connected_identity_name = identity_name
            plc_name = self._connected_info.get("name", "PLC")
            dev = self._connected_info.get("device_type", "Logix")
            rev = self._connected_info.get("revision", "?")
            ks = self._connected_info.get("keyswitch", "?")
            tag_count = len(self._connected_tags)
            mode_tag = " [DEMO]" if self._connected_is_demo else ""
            id_prefix = f"{identity_name} ({info.get('path', '')}) — " if identity_name else ""
            self.conn_info_label.setText(
                f"Connected{mode_tag}: {id_prefix}{plc_name} ({dev}, Rev {rev}, {ks}) — "
                f"{tag_count} tags loaded"
            )
            self.connect_btn.setText("Disconnect")
            self.browse_tags_btn.setEnabled(not self._is_busy and tag_count > 0)
            self.tag_completer_model.setStringList(sorted(self._connected_tags.keys()))
        else:
            self._connected_tags = {}
            self._connected_data_types = {}
            self._connected_info = {}
            self._connected_is_demo = False
            self._connected_identity_name = None
            self.conn_info_label.setText("Not connected (reads connect on demand).")
            self.connect_btn.setText("Connect")
            self.browse_tags_btn.setEnabled(False)
            self.tag_completer_model.setStringList([])
        self._update_badges()

    def _track_worker(self, worker: QThread) -> None:
        self._active_workers.add(worker)

        def _cleanup() -> None:
            self._active_workers.discard(worker)
            worker.deleteLater()

        worker.finished.connect(_cleanup)

    def _on_connect_clicked(self) -> None:
        if self.session.is_connected and self._connected_tags:
            self.session.disconnect()
            self._update_connection_ui(False)
            self.status_label.setText("Disconnected from PLC.")
            return

        ip_path, identity_name = self._resolve_ip_input(self.ip_combo.currentText())
        force_demo = self.demo_mode_action.isChecked()
        if not ip_path and force_demo:
            ip_path = DEMO_PATH
            self.ip_combo.setEditText(ip_path)
        if not ip_path:
            QMessageBox.critical(
                self, "Input Error", "Enter a PLC IP/path, select an identity, or enable Demo PLC."
            )
            return

        self.timeout_spin.interpretText()
        timeout_val = float(self.timeout_spin.value())
        label = f"{identity_name} ({ip_path})" if identity_name else ip_path
        self._cancel_event = threading.Event()
        self._set_busy(True, f"Connecting to {label}...", timeout_sec=timeout_val)

        worker = PlcConnectWorker(
            self.session,
            ip_path,
            init_program_tags=not self.skip_program_tags_action.isChecked(),
            timeout=timeout_val,
            force_demo=force_demo,
            cancel_event=self._cancel_event,
            identity_name=identity_name,
            parent=self,
        )
        worker.status_changed.connect(self._on_busy_status, Qt.QueuedConnection)
        worker.connect_completed.connect(self._on_connect_finished, Qt.QueuedConnection)
        self._track_worker(worker)
        worker.start()

    def _on_connect_finished(
        self,
        ok: bool,
        info: Any,
        err: str,
        ip_path: str,
        identity_name: Any,
    ) -> None:
        cancelled = bool(self._cancel_event and self._cancel_event.is_set()) or (
            err == "Connection cancelled."
        )
        self._cancel_event = None
        self._set_busy(False)
        if cancelled:
            self.session.disconnect()
            self._update_connection_ui(False)
            self.status_label.setText("Connection cancelled.")
            return

        if ok and info:
            self._add_recent_ip(ip_path, identity_name)
            self._update_connection_ui(True, info, identity_name=identity_name)
            label = f"{identity_name} ({info['path']})" if identity_name else info["path"]
            self.status_label.setText(f"Connected to {label} ({len(info['tags'])} tags).")
        else:
            self._update_connection_ui(False)
            self.status_label.setText(f"Connection failed: {err}")
            QMessageBox.warning(self, "Connection Failed", err)

    def _open_tag_browser(self) -> None:
        if not self._connected_tags:
            QMessageBox.information(
                self, "Browse Tags", "Connect to a PLC (or Demo PLC) first."
            )
            return
        dlg = TagBrowserDialog(self._connected_tags, self._connected_data_types, self)
        if dlg.exec() == QDialog.Accepted and dlg.selected_query:
            self._set_tag_text(dlg.selected_query)
            self.status_label.setText(f"Selected tag: {dlg.selected_query}")

    # ── Reading, Exporting, Polling ────────────────────────────────────────

    def _build_read_request(self, mode: str) -> dict[str, Any]:
        self.timeout_spin.interpretText()
        tag_text = self._get_tag_text().strip()
        ip_path, identity_name = self._resolve_ip_input(self.ip_combo.currentText())
        force_demo = self.demo_mode_action.isChecked()
        auto_save = self.poll_auto_save_checkbox.isChecked() if mode == "poll" else False

        if not tag_text:
            raise ValueError("Tag name cannot be empty.")

        parts = split_tag_inputs(tag_text)
        if not parts:
            raise ValueError("Tag name cannot be empty.")
        valid, desc = describe_query(tag_text)
        if not valid:
            raise ValueError(desc)

        if not ip_path:
            if force_demo:
                ip_path = DEMO_PATH
                self.ip_combo.setEditText(ip_path)
            else:
                raise ValueError("IP address / path cannot be empty (or enable Demo PLC).")

        file_name = ""
        save_location = ""
        if mode == "export" or (mode == "poll" and auto_save):
            raw_file_name = self.file_name_input.text().strip()
            default_name = parts[0] if len(parts) == 1 else f"{parts[0]}_batch"
            file_name = sanitize_filename(raw_file_name if raw_file_name else default_name)
            save_location = resolve_save_location(self.csv_save_path_input.text())

        return {
            "mode": mode,
            "tag_text": tag_text,
            "ip_path": ip_path,
            "identity_name": identity_name,
            "file_name": file_name,
            "save_location": save_location,
            "ext": str(self.format_combo.currentData() or ".csv"),
            "layout": str(self.layout_combo.currentData() or "wide"),
            "include_raw": self.raw_csv_checkbox.isChecked(),
            "use_timestamp": self.timestamp_action.isChecked(),
            "round_digits": self._current_round_digits(),
            "init_program_tags": not self.skip_program_tags_action.isChecked(),
            "timeout": float(self.timeout_spin.value()),
            "force_demo": force_demo,
            "auto_save": auto_save,
            "poll_path": self._poll_csv_path,
        }

    def _start_read(self, mode: str = "read") -> None:
        if self._is_busy or self._is_polling:
            return
        try:
            request = self._build_read_request(mode)
        except ValueError as exc:
            QMessageBox.critical(self, "Input Error", str(exc))
            return

        self._launch_read_worker(request)

    def _launch_read_worker(self, request: dict[str, Any]) -> None:
        self._cancel_event = threading.Event()
        self._set_busy(True, "Starting read...", timeout_sec=float(request["timeout"]))

        worker = TagReadWorker(self.session, request, self._cancel_event, parent=self)
        worker.status_changed.connect(self._on_busy_status, Qt.QueuedConnection)
        worker.read_completed.connect(self._on_read_finished, Qt.QueuedConnection)
        self._track_worker(worker)
        worker.start()

    def _on_read_finished(self, ok: bool, payload: Any, err: str) -> None:
        self._cancel_event = None
        if not ok:
            self._set_busy(False)
            if self._is_polling:
                self._stop_polling(f"Polling stopped due to error: {err}")
            else:
                self.status_label.setText(err)
                if err != "Operation cancelled.":
                    QMessageBox.warning(self, "Tag Read Failed", err)
            return

        batch: ReadBatchResult = payload["batch"]
        header: list[str] = payload["header"]
        rows: list[list[Any]] = payload["rows"]
        timestamp_dt: datetime = payload["timestamp_dt"]
        timestamp_str: str = payload["timestamp_str"]
        formatted_path: str = payload["formatted_path"]
        raw_path: str | None = payload["raw_path"]
        req: dict[str, Any] = payload["request"]

        # Refresh connection metadata silently if read connected us
        if not self._connected_tags and self.session.is_connected:
            try:
                info = self.session.connect(
                    req["ip_path"],
                    init_program_tags=req["init_program_tags"],
                    timeout=req["timeout"],
                    force_demo=req["force_demo"],
                )
                self._update_connection_ui(True, info, identity_name=req.get("identity_name"))
            except Exception:
                pass

        self._add_recent_ip(req["ip_path"], req.get("identity_name"))
        if "\n" not in req["tag_text"]:
            self._add_recent(self.tag_combo, "recent_tags", req["tag_text"])
        self._last_read_tag_text = req["tag_text"]

        if req["mode"] == "poll":
            self._last_batch = None
            ts_header = ["timestamp"] + header
            ts_rows = [[timestamp_str] + r for r in rows]

            if self._poll_count == 0 or ts_header != self._poll_header:
                self._poll_header = ts_header
                self._poll_rows = list(ts_rows)
                self._poll_raw_history = [(timestamp_str, batch.raw_data)]
                self._populate_table(ts_header, ts_rows)
            else:
                self._poll_rows.extend(ts_rows)
                self._poll_raw_history.append((timestamp_str, batch.raw_data))
                if len(self._poll_rows) > _MAX_POLL_ROWS:
                    overflow = len(self._poll_rows) - _MAX_POLL_ROWS
                    self._poll_rows = self._poll_rows[overflow:]
                    self._poll_raw_history = self._poll_raw_history[-_MAX_POLL_ROWS:]
                    self.table_model.set_data(self._poll_header, self._poll_rows)
                else:
                    self.table_model.append_rows(ts_rows)
                self.preview_table.scrollToBottom()

            self._poll_count += 1

            if self.poll_live_chart_checkbox.isChecked():
                self.live_chart_widget.add_sample(
                    timestamp_dt, batch.raw_data, round_digits=req["round_digits"]
                )

            if formatted_path:
                self._last_exported_path = formatted_path
                self._last_raw_path = ""
                self.open_last_file_action.setEnabled(True)
                self.open_file_btn.setEnabled(True)
                self.open_export_folder_btn.setEnabled(True)
                save_note = f" • Auto-saved: {os.path.basename(formatted_path)}"
            else:
                save_note = " • In memory (click Export to save)"

            total_rows = len(self._poll_rows)
            self.preview_summary_label.setText(
                f"Poll #{self._poll_count} • {total_rows} row{'' if total_rows == 1 else 's'} × "
                f"{len(self._poll_header)} cols • {batch.elapsed_sec:.2f}s{save_note}"
            )
            self.status_label.setText(
                f"Polling active — sample #{self._poll_count} ({total_rows} rows)"
            )
        else:
            # Single Read or Read & Export replaces any previous poll history
            self._poll_header = []
            self._poll_rows = []
            self._poll_raw_history = []
            self._poll_count = 0
            self._last_batch = batch
            self._populate_table(header, rows)

            row_count = len(rows)
            col_count = len(header)
            summary = (
                f"{row_count} row{'' if row_count == 1 else 's'} × "
                f"{col_count} column{'' if col_count == 1 else 's'} • {batch.elapsed_sec:.2f}s"
            )

            if formatted_path:
                self._last_exported_path = formatted_path
                self._last_raw_path = raw_path or ""
                self.open_last_file_action.setEnabled(True)
                self.open_file_btn.setEnabled(True)
                self.open_export_folder_btn.setEnabled(True)
                base = os.path.basename(formatted_path)
                raw_note = f" (+ {os.path.basename(raw_path)})" if raw_path else ""
                summary += f" • Saved: {base}{raw_note}"
                self.status_label.setText(f"Saved {base}{raw_note} in {batch.elapsed_sec:.2f}s.")
            else:
                summary += " • Loaded (not exported)"
                self.status_label.setText(f"Read completed in {batch.elapsed_sec:.2f}s (not exported).")

            self.preview_summary_label.setText(summary)

        self._save_all_state()
        self._set_busy(False)

    def _export_current_data(self) -> None:
        if self._is_busy or not self._has_exportable_data():
            if not self._is_busy:
                QMessageBox.information(
                    self, "Export", "Nothing to export yet — click Read or Start Polling first."
                )
            return

        try:
            parts = split_tag_inputs(self._last_read_tag_text or self._get_tag_text())
            default_base = parts[0] if parts else "tag_export"
            if self._poll_rows:
                default_base = f"{default_base}_poll"
            elif len(parts) > 1:
                default_base = f"{default_base}_batch"

            raw_file_name = self.file_name_input.text().strip()
            file_name = sanitize_filename(raw_file_name if raw_file_name else default_base)
            save_location = resolve_save_location(self.csv_save_path_input.text())
        except ValueError as exc:
            QMessageBox.critical(self, "Input Error", str(exc))
            return

        ext = str(self.format_combo.currentData() or ".csv")
        include_raw = self.raw_csv_checkbox.isChecked()
        use_timestamp = self.timestamp_action.isChecked()
        round_digits = self._current_round_digits()
        layout = str(self.layout_combo.currentData() or "wide")

        try:
            if self._poll_rows:
                header = list(self._poll_header)
                rows = [list(r) for r in self._poll_rows]
                resolved_ip, _ = self._resolve_ip_input(self.ip_combo.currentText())
                metadata = {
                    "version": __version__,
                    "mode": "poll",
                    "samples": self._poll_count,
                    "plc_path": resolved_ip,
                    "plc_identity": self._connected_identity_name,
                    "tag_query": self._last_read_tag_text,
                    "layout": layout,
                    "round_digits": round_digits,
                    "exported_at": datetime.now().isoformat(timespec="seconds"),
                }
                formatted_path, raw_path = _write_export_files(
                    header=header,
                    rows=rows,
                    raw_data=None,
                    poll_raw_history=self._poll_raw_history,
                    file_name=file_name,
                    save_location=save_location,
                    ext=ext,
                    include_raw=include_raw,
                    use_timestamp=use_timestamp,
                    metadata=metadata,
                )
            else:
                assert self._last_batch is not None
                header, rows = format_table(
                    self._last_batch.raw_data,
                    layout=layout,
                    expanded_queries=self._last_batch.expanded_queries,
                    round_digits=round_digits,
                )
                metadata = {
                    "version": __version__,
                    "plc_path": self._last_batch.ip_path,
                    "plc_identity": self._connected_identity_name,
                    "plc_info": self._last_batch.plc_info,
                    "demo_mode": self._last_batch.is_demo,
                    "tag_query": self._last_read_tag_text,
                    "layout": layout,
                    "round_digits": round_digits,
                    "elapsed_sec": round(self._last_batch.elapsed_sec, 4),
                    "exported_at": datetime.now().isoformat(timespec="seconds"),
                }
                formatted_path, raw_path = _write_export_files(
                    header=header,
                    rows=rows,
                    raw_data=self._last_batch.raw_data,
                    poll_raw_history=None,
                    file_name=file_name,
                    save_location=save_location,
                    ext=ext,
                    include_raw=include_raw,
                    use_timestamp=use_timestamp,
                    metadata=metadata,
                )
        except Exception as exc:
            QMessageBox.critical(self, "Export Failed", f"Could not export data:\n{exc}")
            return

        self._last_exported_path = formatted_path
        self._last_raw_path = raw_path or ""
        self.open_last_file_action.setEnabled(True)
        self.open_file_btn.setEnabled(True)
        self.open_export_folder_btn.setEnabled(True)

        base = os.path.basename(formatted_path)
        raw_note = f" (+ {os.path.basename(raw_path)})" if raw_path else ""
        self.preview_summary_label.setText(
            f"{len(rows)} row{'' if len(rows) == 1 else 's'} × "
            f"{len(header)} cols • Exported: {base}{raw_note}"
        )
        self.status_label.setText(f"Exported {base}{raw_note}.")
        self._save_all_state()

    def _toggle_polling(self) -> None:
        if self._is_polling:
            self._stop_polling("Polling stopped.")
            return

        if self._is_busy:
            return

        try:
            probe_req = self._build_read_request("poll")
        except ValueError as exc:
            QMessageBox.critical(self, "Input Error", str(exc))
            return

        poll_path = ""
        if probe_req["auto_save"]:
            poll_path, _ = resolve_output_paths(
                f"{probe_req['file_name']}_poll",
                probe_req["save_location"],
                ext=".csv",
                include_raw=False,
                use_timestamp=True,
            )

        # Fresh session buffers for accumulated timestamped preview & live chart
        self._last_batch = None
        self._poll_header = []
        self._poll_rows = []
        self._poll_raw_history = []
        self._poll_count = 0
        self.table_model.clear()
        self.live_chart_widget.reset_session(clear_selection=True)

        probe_req["poll_path"] = poll_path
        self._poll_csv_path = poll_path
        self._poll_snapshot = probe_req
        self._is_polling = True

        self.poll_btn.setText("Stop Polling")
        self.poll_btn.setObjectName("dangerButton")
        self.poll_btn.style().unpolish(self.poll_btn)
        self.poll_btn.style().polish(self.poll_btn)
        self.read_btn.setEnabled(False)
        self.read_export_btn.setEnabled(False)
        self.export_btn.setEnabled(False)
        self.poll_interval_spin.setEnabled(False)
        self.poll_auto_save_checkbox.setEnabled(False)

        interval_ms = self.poll_interval_spin.value() * 1000
        self._poll_timer.start(interval_ms)
        self._launch_read_worker(dict(self._poll_snapshot))

    def _on_poll_tick(self) -> None:
        if not self._is_polling or self._is_busy or not self._poll_snapshot:
            return
        self._launch_read_worker(dict(self._poll_snapshot))

    def _stop_polling(self, message: str = "Polling stopped.") -> None:
        self._poll_timer.stop()
        self._is_polling = False
        self._poll_snapshot = None
        self.poll_btn.setText("Start Polling")
        self.poll_btn.setObjectName("")
        self.poll_btn.style().unpolish(self.poll_btn)
        self.poll_btn.style().polish(self.poll_btn)
        self.read_btn.setEnabled(not self._is_busy)
        self.read_export_btn.setEnabled(not self._is_busy)
        self.export_btn.setEnabled(not self._is_busy and self._has_exportable_data())
        self.poll_interval_spin.setEnabled(not self._is_busy)
        self.poll_auto_save_checkbox.setEnabled(not self._is_busy)
        self.status_label.setText(message)

    def _cancel_active_operation(self) -> None:
        if self._is_polling:
            self._stop_polling("Polling cancelled.")
        if self._cancel_event is not None:
            self._cancel_event.set()
            self.session.abort_pending()
            self.status_label.setText("Cancelling...")
            self.cancel_btn.setEnabled(False)

    # ── Dialogs & Shutdown ─────────────────────────────────────────────────

    def _show_help(self) -> None:
        dlg = HelpDialog(self)
        dlg.exec()

    def _show_about(self) -> None:
        QMessageBox.about(
            self,
            "About Tag Reader Tool",
            f"<b>Tag Reader Tool v{__version__}</b><br><br>"
            "Written by Parker Mojsiejenko.<br><br>"
            "Libraries:<br>"
            "• pycomm3<br>• PySide6 (incl. QtCharts)<br>• openpyxl",
        )

    def closeEvent(self, event: QCloseEvent) -> None:
        self._stop_polling("Shutting down...")
        if self._is_chart_popped_out and self._chart_popout is not None:
            self._dock_chart_back()
        if self._cancel_event is not None:
            self._cancel_event.set()
        self.session.abort_pending()
        for worker in list(self._active_workers):
            if worker.isRunning():
                worker.wait(2000)
        self._save_all_state()
        self.session.disconnect()
        set_debug_logging(False)
        super().closeEvent(event)
