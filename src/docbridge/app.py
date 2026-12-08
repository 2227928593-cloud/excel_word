"""DocBridge 桌面应用程序入口（应用 Apple HIG 风格主题并兼容 PyInstaller 打包）。"""

from __future__ import annotations

import sys
from pathlib import Path

from PySide6.QtWidgets import QApplication

from docbridge.ui.main_window import MainWindow
from docbridge.ui.theme import APP_STYLESHEET


def resolve_app_data_dir() -> Path:
    """将方案与脱敏日志存放在程序同级数据目录下，方便随绿色包拷贝。"""
    if getattr(sys, "frozen", False):
        base = Path(sys.executable).resolve().parent
    else:
        base = Path(__file__).resolve().parents[2]
    data_dir = base / "docbridge_data"
    data_dir.mkdir(parents=True, exist_ok=True)
    return data_dir


def main() -> int:
    app = QApplication(sys.argv)
    app.setApplicationName("DocBridge")
    app.setStyle("Fusion")
    app.setStyleSheet(APP_STYLESHEET)
    window = MainWindow(resolve_app_data_dir())
    window.show()
    return app.exec()


if __name__ == "__main__":
    raise SystemExit(main())
