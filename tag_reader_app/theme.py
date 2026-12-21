"""Native Qt 6 Fusion theme engine replacing the abandoned pyqtdarktheme package."""

from __future__ import annotations

from PySide6.QtCore import Qt
from PySide6.QtGui import QColor, QPalette
from PySide6.QtWidgets import QApplication


def _resolve_is_dark(app: QApplication, mode: str) -> bool:
    normalized = (mode or "dark").lower()
    if normalized == "light":
        return False
    if normalized == "system":
        try:
            scheme = app.styleHints().colorScheme()
            if scheme == Qt.ColorScheme.Light:
                return False
            if scheme == Qt.ColorScheme.Dark:
                return True
        except AttributeError:
            pass
    return True


def _dark_palette() -> QPalette:
    p = QPalette()
    bg = QColor("#181a1f")
    surface = QColor("#21252b")
    input_bg = QColor("#1b1e24")
    text = QColor("#e6e9ef")
    muted = QColor("#8f98a8")
    accent = QColor("#3b82f6")
    accent_text = QColor("#ffffff")
    border = QColor("#343942")

    p.setColor(QPalette.Window, bg)
    p.setColor(QPalette.WindowText, text)
    p.setColor(QPalette.Base, input_bg)
    p.setColor(QPalette.AlternateBase, surface)
    p.setColor(QPalette.ToolTipBase, surface)
    p.setColor(QPalette.ToolTipText, text)
    p.setColor(QPalette.Text, text)
    p.setColor(QPalette.Button, surface)
    p.setColor(QPalette.ButtonText, text)
    p.setColor(QPalette.BrightText, QColor("#ff6b6b"))
    p.setColor(QPalette.Link, QColor("#60a5fa"))
    p.setColor(QPalette.Highlight, accent)
    p.setColor(QPalette.HighlightedText, accent_text)
    p.setColor(QPalette.PlaceholderText, muted)
    p.setColor(QPalette.Mid, border)
    p.setColor(QPalette.Disabled, QPalette.WindowText, QColor("#636b78"))
    p.setColor(QPalette.Disabled, QPalette.Text, QColor("#636b78"))
    p.setColor(QPalette.Disabled, QPalette.ButtonText, QColor("#636b78"))
    return p


def _light_palette() -> QPalette:
    p = QPalette()
    bg = QColor("#f4f6f9")
    surface = QColor("#ffffff")
    text = QColor("#1f242d")
    muted = QColor("#6b7280")
    accent = QColor("#2563eb")
    accent_text = QColor("#ffffff")

    p.setColor(QPalette.Window, bg)
    p.setColor(QPalette.WindowText, text)
    p.setColor(QPalette.Base, surface)
    p.setColor(QPalette.AlternateBase, QColor("#f8fafc"))
    p.setColor(QPalette.ToolTipBase, surface)
    p.setColor(QPalette.ToolTipText, text)
    p.setColor(QPalette.Text, text)
    p.setColor(QPalette.Button, QColor("#ffffff"))
    p.setColor(QPalette.ButtonText, text)
    p.setColor(QPalette.BrightText, QColor("#dc2626"))
    p.setColor(QPalette.Link, accent)
    p.setColor(QPalette.Highlight, accent)
    p.setColor(QPalette.HighlightedText, accent_text)
    p.setColor(QPalette.PlaceholderText, muted)
    p.setColor(QPalette.Disabled, QPalette.WindowText, QColor("#9ca3af"))
    p.setColor(QPalette.Disabled, QPalette.Text, QColor("#9ca3af"))
    p.setColor(QPalette.Disabled, QPalette.ButtonText, QColor("#9ca3af"))
    return p


def _stylesheet(is_dark: bool) -> str:
    if is_dark:
        card_bg = "#21252b"
        border = "#323842"
        input_bg = "#16191e"
        hover = "#2c313c"
        text = "#e6e9ef"
        muted = "#94a0b2"
        primary = "#2563eb"
        primary_hover = "#3b82f6"
        primary_pressed = "#1d4ed8"
        danger = "#b91c1c"
        danger_hover = "#dc2626"
        badge_bg = "#2d333f"
        header_bg = "#282c34"
    else:
        card_bg = "#ffffff"
        border = "#d1d5db"
        input_bg = "#ffffff"
        hover = "#f1f5f9"
        text = "#1f242d"
        muted = "#64748b"
        primary = "#2563eb"
        primary_hover = "#1d4ed8"
        primary_pressed = "#1e40af"
        danger = "#dc2626"
        danger_hover = "#b91c1c"
        badge_bg = "#e2e8f0"
        header_bg = "#f1f5f9"

    return f"""
    QMainWindow, QDialog {{
        font-size: 9.5pt;
    }}
    QGroupBox {{
        background-color: {card_bg};
        border: 1px solid {border};
        border-radius: 7px;
        margin-top: 12px;
        padding: 14px 10px 8px 10px;
        font-weight: 600;
    }}
    QGroupBox::title {{
        subcontrol-origin: margin;
        subcontrol-position: top left;
        left: 10px;
        padding: 0 5px;
        color: {text};
    }}
    QLineEdit, QPlainTextEdit, QSpinBox {{
        background-color: {input_bg};
        border: 1px solid {border};
        border-radius: 5px;
        padding: 4px 7px;
        color: {text};
        selection-background-color: {primary};
        selection-color: #ffffff;
    }}
    QComboBox {{
        padding: 3px 6px;
    }}
    QLineEdit:focus, QPlainTextEdit:focus, QSpinBox:focus {{
        border: 1px solid {primary_hover};
    }}
    QCheckBox::indicator:unchecked {{
        width: 15px;
        height: 15px;
        border: 1px solid {muted};
        border-radius: 3px;
        background-color: {input_bg};
    }}
    QPushButton {{
        background-color: {card_bg};
        border: 1px solid {border};
        border-radius: 5px;
        padding: 5px 12px;
        color: {text};
        font-weight: 500;
    }}
    QPushButton:hover {{
        background-color: {hover};
        border-color: {primary_hover};
    }}
    QPushButton:disabled {{
        color: {muted};
        border-color: {border};
    }}
    QPushButton#primaryButton {{
        background-color: {primary};
        border: 1px solid {primary};
        color: #ffffff;
        font-weight: 600;
        padding: 6px 16px;
    }}
    QPushButton#primaryButton:hover {{
        background-color: {primary_hover};
        border-color: {primary_hover};
    }}
    QPushButton#primaryButton:pressed {{
        background-color: {primary_pressed};
    }}
    QPushButton#primaryButton:disabled {{
        background-color: {hover};
        border-color: {border};
        color: {muted};
    }}
    QPushButton#dangerButton {{
        background-color: {danger};
        border: 1px solid {danger};
        color: #ffffff;
        font-weight: 600;
    }}
    QPushButton#dangerButton:hover {{
        background-color: {danger_hover};
    }}
    QLabel#mutedLabel {{
        color: {muted};
        font-weight: 400;
        font-size: 8.8pt;
    }}
    QLabel#errorLabel {{
        color: #f87171;
        font-weight: 500;
        font-size: 8.8pt;
    }}
    QLabel#statusBadge {{
        background-color: {badge_bg};
        border: 1px solid {border};
        border-radius: 4px;
        padding: 1px 6px;
        font-size: 8pt;
        font-weight: 600;
        color: {text};
    }}
    QTableView {{
        background-color: {input_bg};
        border: 1px solid {border};
        border-radius: 5px;
        gridline-color: {border};
    }}
    QHeaderView::section {{
        background-color: {header_bg};
        color: {text};
        border: none;
        border-right: 1px solid {border};
        border-bottom: 1px solid {border};
        padding: 4px 8px;
        font-weight: 600;
    }}
    QProgressBar {{
        border: 1px solid {border};
        border-radius: 4px;
        background-color: {input_bg};
        max-height: 12px;
        min-width: 110px;
    }}
    QProgressBar::chunk {{
        background-color: {primary};
        border-radius: 3px;
    }}
    QStatusBar {{
        border-top: 1px solid {border};
        font-size: 8.8pt;
    }}
    QCheckBox {{
        font-weight: 400;
        spacing: 6px;
    }}
    """


def apply_theme(app: QApplication, mode: str = "dark") -> bool:
    """Apply dark, light, or system theme. Returns True if dark mode was applied."""
    app.setStyle("Fusion")
    is_dark = _resolve_is_dark(app, mode)
    app.setPalette(_dark_palette() if is_dark else _light_palette())
    app.setStyleSheet(_stylesheet(is_dark))
    return is_dark
