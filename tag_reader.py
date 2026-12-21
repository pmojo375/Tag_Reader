"""Entrypoint for Tag Reader Tool."""

from __future__ import annotations

import sys

from PySide6.QtGui import QIcon
from PySide6.QtWidgets import QApplication

from tag_reader_app import __version__
from tag_reader_app.plc_client import get_resource_path
from tag_reader_app.ui import MainWindow


def _set_windows_app_id() -> None:
    try:
        from ctypes import windll  # Only exists on Windows.

        windll.shell32.SetCurrentProcessExplicitAppUserModelID(
            f"PM_Development.Tag_Reader_Tool.{__version__}"
        )
    except ImportError:
        pass


def main() -> int:
    _set_windows_app_id()
    app = QApplication(sys.argv)
    icon_path = get_resource_path("icon.ico")
    app.setWindowIcon(QIcon(icon_path))

    window = MainWindow()
    window.show()
    return app.exec()


if __name__ == "__main__":
    raise SystemExit(main())
