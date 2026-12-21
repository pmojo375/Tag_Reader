"""Live trend chart widget and pop-out window using PySide6.QtCharts."""

from __future__ import annotations

from datetime import datetime
import math
import re
from typing import Any

from PySide6.QtCharts import QChart, QChartView, QDateTimeAxis, QLineSeries, QValueAxis
from PySide6.QtCore import QDateTime, Qt, Signal
from PySide6.QtGui import QBrush, QCloseEvent, QColor, QIcon, QPainter, QPen, QPixmap
from PySide6.QtWidgets import (
    QComboBox,
    QDialog,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QPushButton,
    QSplitter,
    QVBoxLayout,
    QWidget,
)

_PROGRAM_PREFIX_RE = re.compile(r"^(program:[^.]+\.)", re.IGNORECASE)
_MAX_STORED_SAMPLES = 50_000

SERIES_PALETTE = [
    "#3b82f6",  # blue
    "#10b981",  # emerald
    "#f59e0b",  # amber
    "#ef4444",  # red
    "#a855f7",  # purple
    "#06b6d4",  # cyan
    "#f97316",  # orange
    "#84cc16",  # lime
    "#ec4899",  # pink
    "#14b8a6",  # teal
]

_MAX_POINTS_OPTIONS: list[tuple[str, int | None]] = [
    ("Last 50", 50),
    ("Last 200", 200),
    ("Last 1000", 1000),
    ("All", None),
]


def extract_numeric_series(
    raw_data: dict[str, Any],
    round_digits: int | None = None,
) -> dict[str, float]:
    """Extract numeric and boolean tag values as float series."""
    if not raw_data:
        return {}

    # Strip a shared Program:<name>. prefix to keep legend labels compact
    prefixes = set()
    for key in raw_data:
        match = _PROGRAM_PREFIX_RE.match(key)
        prefixes.add(match.group(1) if match else "")
    strip_prefix = next(iter(prefixes)) if len(prefixes) == 1 else ""

    series_values: dict[str, float] = {}
    for key, value in raw_data.items():
        if value is None or isinstance(value, str):
            continue
        if isinstance(value, bool):
            numeric = 1.0 if value else 0.0
        elif isinstance(value, float):
            if not math.isfinite(value):
                continue
            numeric = round(value, round_digits) if round_digits is not None else value
        elif isinstance(value, int):
            numeric = float(value)
        else:
            continue

        label = key[len(strip_prefix) :] if strip_prefix and key.startswith(strip_prefix) else key
        series_values[label] = numeric

    return series_values


def _color_swatch(color_hex: str) -> QIcon:
    pixmap = QPixmap(10, 10)
    pixmap.fill(QColor(color_hex))
    return QIcon(pixmap)


class LiveChartWidget(QWidget):
    """Live trend chart with series selector sidebar and pop-out support."""

    popout_requested = Signal()

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._samples: list[tuple[int, dict[str, float]]] = []
        self._all_series_names: list[str] = []
        self._series_color_map: dict[str, str] = {}
        self._series_items: dict[str, QListWidgetItem] = {}
        self._selected_series: set[str] = set()
        self._is_dark = True

        self._build_ui()
        self.apply_theme(True)
        self._rebuild_chart()

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(6)

        # Toolbar
        toolbar = QHBoxLayout()
        toolbar.setSpacing(8)

        self.toggle_selector_btn = QPushButton("Chart Tags", self)
        self.toggle_selector_btn.setCheckable(True)
        self.toggle_selector_btn.setChecked(False)
        self.toggle_selector_btn.setToolTip("Show or hide the tag selector panel.")

        self.max_points_combo = QComboBox(self)
        for label, value in _MAX_POINTS_OPTIONS:
            self.max_points_combo.addItem(label, value)
        self.max_points_combo.setCurrentIndex(1)  # Last 200

        self.clear_btn = QPushButton("Clear Chart", self)
        self.popout_btn = QPushButton("Pop Out", self)
        self.popout_btn.setToolTip("Open the live chart in a separate movable window.")

        toolbar.addWidget(self.toggle_selector_btn)
        toolbar.addWidget(QLabel("Max Points:"))
        toolbar.addWidget(self.max_points_combo)
        toolbar.addStretch()
        toolbar.addWidget(self.clear_btn)
        toolbar.addWidget(self.popout_btn)
        root.addLayout(toolbar)

        # Main splitter: series selector | chart view
        self.splitter = QSplitter(Qt.Horizontal, self)

        self.selector_panel = QWidget(self.splitter)
        self.selector_panel.setMinimumWidth(220)
        self.selector_panel.setMaximumWidth(340)
        sel_layout = QVBoxLayout(self.selector_panel)
        sel_layout.setContentsMargins(0, 0, 6, 0)
        sel_layout.setSpacing(4)

        self.series_search = QLineEdit(self.selector_panel)
        self.series_search.setPlaceholderText("Filter tags...")
        self.series_search.setClearButtonEnabled(True)
        sel_layout.addWidget(self.series_search)

        sel_btns = QHBoxLayout()
        sel_btns.setSpacing(4)
        self.select_all_btn = QPushButton("All", self.selector_panel)
        self.select_all_btn.setStyleSheet("padding: 2px 8px;")
        self.select_none_btn = QPushButton("None", self.selector_panel)
        self.select_none_btn.setStyleSheet("padding: 2px 8px;")
        self.series_count_label = QLabel("0 / 0 selected", self.selector_panel)
        self.series_count_label.setObjectName("mutedLabel")
        sel_btns.addWidget(self.select_all_btn)
        sel_btns.addWidget(self.select_none_btn)
        sel_btns.addStretch()
        sel_btns.addWidget(self.series_count_label)
        sel_layout.addLayout(sel_btns)

        self.auto_select_hint = QLabel("", self.selector_panel)
        self.auto_select_hint.setObjectName("mutedLabel")
        self.auto_select_hint.setVisible(False)
        sel_layout.addWidget(self.auto_select_hint)

        self.series_list = QListWidget(self.selector_panel)
        self.series_list.setAlternatingRowColors(True)
        sel_layout.addWidget(self.series_list, 1)

        self.selector_panel.setVisible(False)

        # QtCharts view
        self.chart = QChart()
        from PySide6.QtCore import QMargins
        self.chart.setMargins(QMargins(6, 4, 10, 4))
        self.chart.legend().setAlignment(Qt.AlignBottom)

        self.axis_x = QDateTimeAxis()
        self.axis_x.setFormat("HH:mm:ss")
        self.axis_x.setTickCount(6)
        self.chart.addAxis(self.axis_x, Qt.AlignBottom)

        self.axis_y = QValueAxis()
        self.axis_y.setTickCount(6)
        self.chart.addAxis(self.axis_y, Qt.AlignLeft)

        self.chart_view = QChartView(self.chart, self.splitter)
        self.chart_view.setRenderHint(QPainter.Antialiasing)
        self.chart_view.setMinimumHeight(200)

        self.splitter.addWidget(self.selector_panel)
        self.splitter.addWidget(self.chart_view)
        self.splitter.setSizes([240, 620])
        root.addWidget(self.splitter, 1)

        # Signals
        self.toggle_selector_btn.toggled.connect(self.selector_panel.setVisible)
        self.max_points_combo.currentIndexChanged.connect(lambda _i: self._rebuild_chart())
        self.clear_btn.clicked.connect(lambda: self.reset_session(clear_selection=True))
        self.popout_btn.clicked.connect(self.popout_requested.emit)
        self.series_search.textChanged.connect(self._filter_series_list)
        self.select_all_btn.clicked.connect(lambda: self._set_visible_checked(True))
        self.select_none_btn.clicked.connect(lambda: self._set_visible_checked(False))
        self.series_list.itemChanged.connect(self._on_series_item_changed)

    def set_popped_out(self, popped: bool) -> None:
        self.popout_btn.setText("Dock Back" if popped else "Pop Out")
        self.popout_btn.setToolTip(
            "Dock the live chart back into the Live Chart tab."
            if popped
            else "Open the live chart in a separate movable window."
        )

    def apply_theme(self, is_dark: bool) -> None:
        self._is_dark = is_dark
        if is_dark:
            bg = QColor("#16191e")
            plot_bg = QColor("#1b1f26")
            text = QColor("#e6e9ef")
            grid = QColor("#2f3542")
            axis_line = QColor("#4b5563")
        else:
            bg = QColor("#ffffff")
            plot_bg = QColor("#f8fafc")
            text = QColor("#1f242d")
            grid = QColor("#e2e8f0")
            axis_line = QColor("#94a3b8")

        self.chart.setBackgroundBrush(QBrush(bg))
        self.chart.setPlotAreaBackgroundBrush(QBrush(plot_bg))
        self.chart.setPlotAreaBackgroundVisible(True)
        self.chart.setTitleBrush(QBrush(text))
        self.chart.legend().setLabelColor(text)

        self.axis_x.setLabelsColor(text)
        self.axis_x.setTitleBrush(QBrush(text))
        self.axis_x.setGridLineColor(grid)
        self.axis_x.setLinePenColor(axis_line)

        self.axis_y.setLabelsColor(text)
        self.axis_y.setTitleBrush(QBrush(text))
        self.axis_y.setGridLineColor(grid)
        self.axis_y.setLinePenColor(axis_line)

    @property
    def sample_count(self) -> int:
        return len(self._samples)

    @property
    def all_series_names(self) -> list[str]:
        return list(self._all_series_names)

    @property
    def selected_series_names(self) -> list[str]:
        return [name for name in self._all_series_names if name in self._selected_series]

    def reset_session(self, clear_selection: bool = True) -> None:
        self._samples.clear()
        if clear_selection:
            self._all_series_names.clear()
            self._series_color_map.clear()
            self._series_items.clear()
            self._selected_series.clear()
            self.series_list.blockSignals(True)
            self.series_list.clear()
            self.series_list.blockSignals(False)
            self.auto_select_hint.setVisible(False)
            self.toggle_selector_btn.setChecked(False)
            self._update_count_label()
        self._rebuild_chart()

    def set_series_selected(self, name: str, selected: bool) -> None:
        item = self._series_items.get(name)
        if item is None:
            return
        item.setCheckState(Qt.Checked if selected else Qt.Unchecked)

    def add_sample(
        self,
        timestamp_dt: datetime,
        raw_data: dict[str, Any],
        round_digits: int | None = None,
    ) -> None:
        numeric = extract_numeric_series(raw_data, round_digits=round_digits)
        if not numeric:
            if not self._samples:
                self.chart.setTitle("No numeric or boolean tags found to plot.")
            return

        epoch_ms = int(timestamp_dt.timestamp() * 1000)
        self._samples.append((epoch_ms, numeric))
        if len(self._samples) > _MAX_STORED_SAMPLES:
            self._samples = self._samples[-_MAX_STORED_SAMPLES:]

        is_first_discovery = not self._all_series_names
        new_names = [name for name in numeric if name not in self._series_items]

        if new_names:
            self.series_list.blockSignals(True)
            for name in new_names:
                idx = len(self._all_series_names)
                color_hex = SERIES_PALETTE[idx % len(SERIES_PALETTE)]
                self._all_series_names.append(name)
                self._series_color_map[name] = color_hex

                item = QListWidgetItem(_color_swatch(color_hex), name)
                item.setFlags(item.flags() | Qt.ItemIsUserCheckable | Qt.ItemIsSelectable | Qt.ItemIsEnabled)
                item.setCheckState(Qt.Unchecked)
                self.series_list.addItem(item)
                self._series_items[name] = item

            if is_first_discovery:
                count = len(self._all_series_names)
                if count == 1:
                    pick = self._all_series_names[:1]
                    self.toggle_selector_btn.setChecked(False)
                    self.auto_select_hint.setVisible(False)
                elif count <= 5:
                    pick = list(self._all_series_names)
                    self.toggle_selector_btn.setChecked(True)
                    self.auto_select_hint.setVisible(False)
                else:
                    pick = self._all_series_names[:3]
                    self.toggle_selector_btn.setChecked(True)
                    self.auto_select_hint.setText(
                        f"Auto-selected 3 of {count} tags."
                    )
                    self.auto_select_hint.setVisible(True)

                for name in pick:
                    self._selected_series.add(name)
                    self._series_items[name].setCheckState(Qt.Checked)

            self.series_list.blockSignals(False)
            self._filter_series_list(self.series_search.text())
            self._update_count_label()

        self._rebuild_chart()

    def _filter_series_list(self, text: str) -> None:
        query = text.strip().lower()
        for name, item in self._series_items.items():
            item.setHidden(bool(query) and query not in name.lower())

    def _set_visible_checked(self, checked: bool) -> None:
        self.series_list.blockSignals(True)
        for name, item in self._series_items.items():
            if item.isHidden():
                continue
            item.setCheckState(Qt.Checked if checked else Qt.Unchecked)
            if checked:
                self._selected_series.add(name)
            else:
                self._selected_series.discard(name)
        self.series_list.blockSignals(False)
        self._update_count_label()
        self._rebuild_chart()

    def _on_series_item_changed(self, item: QListWidgetItem) -> None:
        name = item.text()
        if item.checkState() == Qt.Checked:
            self._selected_series.add(name)
        else:
            self._selected_series.discard(name)
        self._update_count_label()
        self._rebuild_chart()

    def _update_count_label(self) -> None:
        total = len(self._all_series_names)
        selected = len(self._selected_series)
        self.series_count_label.setText(f"{selected} / {total} selected")

    def _visible_samples(self) -> list[tuple[int, dict[str, float]]]:
        max_pts = self.max_points_combo.currentData()
        if isinstance(max_pts, int) and max_pts > 0:
            return self._samples[-max_pts:]
        return self._samples

    def _rebuild_chart(self) -> None:
        self.chart.removeAllSeries()

        if not self._samples:
            self.chart.setTitle(
                "Start Polling with Live Chart enabled to plot live values"
            )
            self.chart.legend().setVisible(False)
            now_ms = int(datetime.now().timestamp() * 1000)
            self.axis_x.setRange(
                QDateTime.fromMSecsSinceEpoch(now_ms - 10_000),
                QDateTime.fromMSecsSinceEpoch(now_ms),
            )
            self.axis_y.setRange(0.0, 10.0)
            return

        selected_names = self.selected_series_names
        if not selected_names:
            self.chart.setTitle("No tags selected — check one or more tags in Chart Tags")
            self.chart.legend().setVisible(False)
            return

        self.chart.setTitle("")
        visible = self._visible_samples()

        min_t: int | None = None
        max_t: int | None = None
        min_y: float | None = None
        max_y: float | None = None

        for name in selected_names:
            series = QLineSeries()
            series.setName(name)
            color_hex = self._series_color_map.get(name, SERIES_PALETTE[0])
            pen = QPen(QColor(color_hex))
            pen.setWidthF(2.0)
            series.setPen(pen)

            points_added = 0
            for epoch_ms, values in visible:
                if name not in values:
                    continue
                val = values[name]
                series.append(float(epoch_ms), float(val))
                points_added += 1
                min_t = epoch_ms if min_t is None else min(min_t, epoch_ms)
                max_t = epoch_ms if max_t is None else max(max_t, epoch_ms)
                min_y = val if min_y is None else min(min_y, val)
                max_y = val if max_y is None else max(max_y, val)

            if points_added > 0:
                if points_added == 1:
                    series.setPointsVisible(True)
                self.chart.addSeries(series)
                series.attachAxis(self.axis_x)
                series.attachAxis(self.axis_y)

        if min_t is not None and max_t is not None:
            if min_t == max_t:
                self.axis_x.setRange(
                    QDateTime.fromMSecsSinceEpoch(min_t - 1000),
                    QDateTime.fromMSecsSinceEpoch(max_t + 1000),
                )
            else:
                self.axis_x.setRange(
                    QDateTime.fromMSecsSinceEpoch(min_t),
                    QDateTime.fromMSecsSinceEpoch(max_t),
                )

        if min_y is not None and max_y is not None:
            if min_y == max_y:
                pad = max(abs(min_y) * 0.1, 1.0)
                self.axis_y.setRange(min_y - pad, max_y + pad)
            else:
                pad = (max_y - min_y) * 0.08
                self.axis_y.setRange(min_y - pad, max_y + pad)

        self.chart.legend().setVisible(len(selected_names) <= 10)


class LiveChartPopoutWindow(QDialog):
    """Movable top-level window hosting a popped-out LiveChartWidget."""

    dock_requested = Signal()

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("Tag Reader Tool — Live Chart")
        self.setWindowFlags(
            self.windowFlags()
            | Qt.Window
            | Qt.WindowMinMaxButtonsHint
            | Qt.WindowCloseButtonHint
        )
        self.resize(900, 520)
        self._force_closing = False

        self.container_layout = QVBoxLayout(self)
        self.container_layout.setContentsMargins(8, 8, 8, 8)

    def force_close(self) -> None:
        self._force_closing = True
        self.close()

    def closeEvent(self, event: QCloseEvent) -> None:
        if not self._force_closing:
            event.accept()
            self.dock_requested.emit()
            return
        super().closeEvent(event)
