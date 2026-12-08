"""可视化文档结构点选器（Apple HIG 风格：点击任意表格格子即可定位，无需修改原模板）。"""

from __future__ import annotations

from openpyxl.utils import get_column_letter
from PySide6.QtCore import Qt
from PySide6.QtGui import QColor
from PySide6.QtWidgets import (
    QComboBox,
    QDialog,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMessageBox,
    QPushButton,
    QRadioButton,
    QTabWidget,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from docbridge.core.models import DocumentStructure, FieldLocator, LocatorKind
from docbridge.ui.theme import (
    COLOR_ACCENT_SOFT,
    COLOR_TEXT_PRIMARY,
    COLOR_TEXT_SECONDARY,
    make_card,
    make_page_header,
)


class StructurePickerDialog(QDialog):
    """可视化点选 Excel 单元格/列 或 Word 表格格子/邻格/占位符/书签/段落。"""

    def __init__(
        self,
        structure: DocumentStructure,
        role_title: str = "在文档中点选位置",
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.structure = structure
        self.selected_locator: FieldLocator | None = None
        self.setWindowTitle(role_title)
        self.resize(940, 640)
        self._build_ui()

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(22, 20, 22, 20)
        root.setSpacing(14)

        root.addWidget(
            make_page_header(
                self.windowTitle(),
                "直接用鼠标点击下方表格中的任意格子即可选中，无需修改原模板（浅蓝色格子表示合并单元格）。",
            )
        )

        self.tabs = QTabWidget()
        root.addWidget(self.tabs, 1)

        # Tab 1: 表格网格点选
        grid_tab = QWidget()
        grid_layout = QVBoxLayout(grid_tab)
        grid_layout.setContentsMargins(14, 14, 14, 14)
        grid_layout.setSpacing(10)

        top_bar = QHBoxLayout()
        top_bar.addWidget(QLabel("选择工作表 / 表格："))
        self.grid_combo = QComboBox()
        for g in self.structure.grids:
            self.grid_combo.addItem(g.name, g.index)
        self.grid_combo.currentIndexChanged.connect(self._render_current_grid)
        top_bar.addWidget(self.grid_combo, 1)
        grid_layout.addLayout(top_bar)

        self.table = QTableWidget()
        self.table.setEditTriggers(QTableWidget.NoEditTriggers)
        self.table.setSelectionMode(QTableWidget.SingleSelection)
        self.table.cellClicked.connect(self._on_cell_clicked)
        grid_layout.addWidget(self.table, 1)

        mode_bar = QHBoxLayout()
        mode_lbl = QLabel("如何定位：")
        mode_lbl.setStyleSheet("font-weight: 600;")
        mode_bar.addWidget(mode_lbl)
        if self.structure.doc_type == "excel":
            self.rb_primary = QRadioButton("就是这个格子（适合不规则表单）")
            self.rb_secondary = QRadioButton("这一整列（适合多行数据表）")
            self.rb_primary.setChecked(True)
            mode_bar.addWidget(self.rb_primary)
            mode_bar.addWidget(self.rb_secondary)
        else:
            self.rb_primary = QRadioButton("就是这个格子（精确坐标）")
            self.rb_secondary = QRadioButton("填到它的右侧格（点标签格时选此项）")
            self.rb_tertiary = QRadioButton("填到它的下方格")
            self.rb_primary.setChecked(True)
            mode_bar.addWidget(self.rb_primary)
            mode_bar.addWidget(self.rb_secondary)
            mode_bar.addWidget(self.rb_tertiary)
        mode_bar.addStretch()
        grid_layout.addLayout(mode_bar)

        self.tabs.addTab(grid_tab, "表格点选")

        # Tab 2: Word 段落 / 占位符 / 书签点选
        if self.structure.doc_type == "word":
            elem_tab = QWidget()
            elem_layout = QVBoxLayout(elem_tab)
            elem_layout.setContentsMargins(14, 14, 14, 14)
            elem_layout.setSpacing(8)
            elem_layout.addWidget(QLabel("文档中识别到的占位符、书签和正文段落（点击一项选中）："))
            self.elem_list = QListWidget()
            for ph in self.structure.placeholders:
                it = QListWidgetItem(f"占位符   {{{{{ph}}}}}")
                it.setData(
                    Qt.UserRole,
                    FieldLocator(kind=LocatorKind.WORD_PLACEHOLDER.value, label=ph, key=ph),
                )
                self.elem_list.addItem(it)
            for bm in self.structure.bookmarks:
                it = QListWidgetItem(f"书签   {bm}")
                it.setData(
                    Qt.UserRole,
                    FieldLocator(kind=LocatorKind.WORD_BOOKMARK.value, label=bm, bookmark=bm),
                )
                self.elem_list.addItem(it)
            for p_idx, p_txt in self.structure.paragraphs:
                short_txt = p_txt if len(p_txt) <= 60 else p_txt[:60] + "..."
                prefix = p_txt.split("：")[0] + "：" if "：" in p_txt[:20] else (p_txt.split(":")[0] + ":" if ":" in p_txt[:20] else "")
                label = prefix.rstrip(":：") or f"段落{p_idx + 1}"
                it = QListWidgetItem(f"正文第 {p_idx + 1} 段   {short_txt}")
                it.setData(
                    Qt.UserRole,
                    FieldLocator(
                        kind=LocatorKind.WORD_PARAGRAPH.value,
                        label=label,
                        paragraph_index=p_idx,
                        prefix=prefix,
                    ),
                )
                self.elem_list.addItem(it)
            self.elem_list.itemClicked.connect(self._on_elem_clicked)
            elem_layout.addWidget(self.elem_list, 1)
            self.tabs.addTab(elem_tab, "占位符 / 书签 / 正文段落")

        # 底部确认卡片
        foot_card = make_card()
        fl = QHBoxLayout(foot_card)
        fl.setContentsMargins(14, 10, 14, 10)
        fl.setSpacing(10)

        fl.addWidget(QLabel("给这个位置起个名字："))
        self.label_edit = QLineEdit()
        self.label_edit.setPlaceholderText("例如：姓名、出生年月、备注...")
        fl.addWidget(self.label_edit, 1)

        self.info_label = QLabel("请点击上方任意格子")
        self.info_label.setStyleSheet(f"color: {COLOR_TEXT_SECONDARY}; font-size: 12px;")
        fl.addWidget(self.info_label)

        btn_cancel = QPushButton("取消")
        btn_cancel.clicked.connect(self.reject)
        btn_ok = QPushButton("确认添加")
        btn_ok.setObjectName("PrimaryButton")
        btn_ok.setCursor(Qt.PointingHandCursor)
        btn_ok.clicked.connect(self._on_accept)
        fl.addWidget(btn_cancel)
        fl.addWidget(btn_ok)
        root.addWidget(foot_card)

        self._cur_cell: tuple[int, int] | None = None
        self._cur_elem_locator: FieldLocator | None = None
        if self.structure.grids:
            self._render_current_grid(0)

    def _render_current_grid(self, combo_idx: int) -> None:
        self._cur_cell = None
        if combo_idx < 0 or combo_idx >= len(self.structure.grids):
            self.table.clear()
            self.table.setRowCount(0)
            self.table.setColumnCount(0)
            return

        grid = self.structure.grids[combo_idx]
        self.table.clear()
        self.table.setRowCount(grid.rows)
        self.table.setColumnCount(grid.cols)

        if self.structure.doc_type == "excel":
            self.table.setHorizontalHeaderLabels([get_column_letter(c + 1) for c in range(grid.cols)])
        else:
            self.table.setHorizontalHeaderLabels([f"第{c + 1}列" for c in range(grid.cols)])
        self.table.setVerticalHeaderLabels([str(r + 1) for r in range(grid.rows)])

        merged_set: set[tuple[int, int]] = set()
        for r1, c1, r2, c2 in grid.merged_ranges:
            for r in range(r1, min(r2 + 1, grid.rows)):
                for c in range(c1, min(c2 + 1, grid.cols)):
                    merged_set.add((r, c))

        for r in range(grid.rows):
            for c in range(grid.cols):
                txt = grid.cells[r][c] if c < len(grid.cells[r]) else ""
                item = QTableWidgetItem(txt)
                if (r, c) in merged_set:
                    item.setBackground(QColor(COLOR_ACCENT_SOFT))
                self.table.setItem(r, c, item)

        self.table.resizeColumnsToContents()
        for c in range(grid.cols):
            if self.table.columnWidth(c) > 200:
                self.table.setColumnWidth(c, 200)

    def _on_cell_clicked(self, row: int, col: int) -> None:
        self._cur_cell = (row, col)
        self._cur_elem_locator = None
        grid = self.structure.grids[self.grid_combo.currentIndex()]
        cell_txt = grid.cells[row][col].strip() if row < len(grid.cells) and col < len(grid.cells[row]) else ""

        if self.structure.doc_type == "excel":
            coord = f"{get_column_letter(col + 1)}{row + 1}"
            self.info_label.setText(f"已选：{grid.name} · {coord}")
            guess = cell_txt
            if not guess and col > 0:
                guess = grid.cells[row][col - 1].strip()
            self.label_edit.setText(guess or coord)
        else:
            self.info_label.setText(f"已选：表{grid.index + 1} 第{row + 1}行 第{col + 1}列")
            guess = cell_txt.rstrip(":：")
            if not guess and col > 0:
                guess = grid.cells[row][col - 1].strip().rstrip(":：")
            self.label_edit.setText(guess or f"表{grid.index + 1}_R{row + 1}C{col + 1}")
        self.info_label.setStyleSheet(f"color: {COLOR_TEXT_PRIMARY}; font-weight: 600; font-size: 12px;")

    def _on_elem_clicked(self, item: QListWidgetItem) -> None:
        loc: FieldLocator = item.data(Qt.UserRole)
        self._cur_elem_locator = loc
        self._cur_cell = None
        self.label_edit.setText(loc.label)
        self.info_label.setText(f"已选：{loc.label}")

    def _on_accept(self) -> None:
        label = self.label_edit.text().strip()
        if self.tabs.currentIndex() == 1 and self._cur_elem_locator is not None:
            loc = self._cur_elem_locator
            if label:
                loc.label = label
            self.selected_locator = loc
            self.accept()
            return

        if self._cur_cell is None or not self.structure.grids:
            QMessageBox.information(self, "请先点选格子", "请在表格中点击一个单元格后再确认。")
            return

        row, col = self._cur_cell
        grid = self.structure.grids[self.grid_combo.currentIndex()]
        cell_txt = grid.cells[row][col].strip() if row < len(grid.cells) and col < len(grid.cells[row]) else ""

        if self.structure.doc_type == "excel":
            coord = f"{get_column_letter(col + 1)}{row + 1}"
            if self.rb_secondary.isChecked():
                header_name = cell_txt or label or coord
                self.selected_locator = FieldLocator(
                    kind=LocatorKind.EXCEL_COLUMN.value,
                    label=label or header_name,
                    sheet=grid.name,
                    header=header_name,
                )
            else:
                self.selected_locator = FieldLocator(
                    kind=LocatorKind.EXCEL_CELL.value,
                    label=label or coord,
                    sheet=grid.name,
                    coord=coord,
                )
        else:
            if self.rb_secondary.isChecked() or self.rb_tertiary.isChecked():
                direction = "down" if self.rb_tertiary.isChecked() else "right"
                key_txt = cell_txt.rstrip(":：") or label
                if not key_txt:
                    QMessageBox.information(self, "提示", "按标签找邻格时，请点击写有文字标签（如“姓名”）的那个格子。")
                    return
                self.selected_locator = FieldLocator(
                    kind=LocatorKind.WORD_TABLE_ADJACENT.value,
                    label=label or key_txt,
                    table_index=grid.index,
                    key=key_txt,
                    direction=direction,
                )
            else:
                self.selected_locator = FieldLocator(
                    kind=LocatorKind.WORD_TABLE_CELL.value,
                    label=label or f"表{grid.index + 1}_R{row + 1}C{col + 1}",
                    table_index=grid.index,
                    row=row,
                    col=col,
                )

        self.accept()
