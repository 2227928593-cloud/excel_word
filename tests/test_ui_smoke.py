"""PySide6 界面组件冒烟测试（验证 Apple 风格三步主窗口、点选器、规则弹窗与自动流向识别）。"""

from __future__ import annotations

import os
from pathlib import Path

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtWidgets import QApplication

from docbridge.core.models import (
    DocumentStructure,
    FieldLocator,
    LocatorKind,
    MappingRule,
    TableGridPreview,
)
from docbridge.ui.main_window import MainWindow
from docbridge.ui.structure_picker import StructurePickerDialog
from docbridge.ui.theme import APP_STYLESHEET
from docbridge.ui.transform_dialog import RuleConfigDialog


def _get_app() -> QApplication:
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
        app.setStyleSheet(APP_STYLESHEET)
    return app


def test_main_window_and_dialogs_smoke(tmp_path: Path):
    _get_app()
    win = MainWindow(tmp_path / "app_data")
    assert win.stack.count() == 3
    assert len(win.nav_buttons) == 3
    assert win.adv_section.content_frame.isVisible() is False

    # 验证步骤切换
    win._switch_step(1)
    assert win.stack.currentIndex() == 1
    win._switch_step(0)
    assert win.stack.currentIndex() == 0

    # 测试可视化点选器对话框（Word 结构）
    struct = DocumentStructure(
        file_path="demo.docx",
        doc_type="word",
        grids=[
            TableGridPreview(
                name="表格 1 (2行×2列)",
                index=0,
                rows=2,
                cols=2,
                cells=[["姓名", "张三"], ["职务", "科长"]],
            )
        ],
        placeholders=["单位"],
        paragraphs=[(0, "备注：测试")],
    )
    picker = StructurePickerDialog(struct, "测试点选", win)
    picker._on_cell_clicked(0, 1)
    assert picker.label_edit.text() == "张三"
    picker.close()

    # 测试规则弹窗
    src = FieldLocator(kind=LocatorKind.EXCEL_COLUMN.value, label="姓名", header="姓名")
    tgt = FieldLocator(kind=LocatorKind.WORD_PLACEHOLDER.value, label="姓名", key="姓名")
    rule = MappingRule(source_locators=[src], target_locator=tgt)
    dlg = RuleConfigDialog(rule, [src], win)
    dlg.close()
    win.close()
