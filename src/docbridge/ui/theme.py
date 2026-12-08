"""Apple HIG 风格视觉设计系统（颜色 Token、字体尺度、QSS 样式与可复用卡片/折叠组件）。"""

from __future__ import annotations

from PySide6.QtCore import Qt, Signal
from PySide6.QtGui import QDragEnterEvent, QDropEvent
from PySide6.QtWidgets import (
    QFrame,
    QHBoxLayout,
    QLabel,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

# ======================================================================
# Apple HIG 语义色 Token（均满足 WCAG AA 4.5:1 对比度标准）
# ======================================================================
COLOR_CANVAS = "#F5F5F7"         # 窗口浅灰底层
COLOR_SIDEBAR = "#ECECEE"        # macOS 风格侧边栏底色
COLOR_SURFACE = "#FFFFFF"        # 纯白卡片表层
COLOR_BORDER = "#E5E5EA"         # 1px 细腻分割线
COLOR_BORDER_STRONG = "#D1D1D6"  # 控件描边

COLOR_TEXT_PRIMARY = "#1D1D1F"   # 主文本（白底对比度 16.8:1）
COLOR_TEXT_SECONDARY = "#6E6E73" # 次文本（白底对比度 5.0:1）
COLOR_TEXT_TERTIARY = "#86868B"  # 提示文本

COLOR_ACCENT = "#0071E3"         # Apple 蓝主操作色（白字对比度 4.8:1）
COLOR_ACCENT_HOVER = "#0077ED"
COLOR_ACCENT_PRESSED = "#0062C4"
COLOR_ACCENT_SOFT = "#E8F3FF"    # 柔和选中底色

COLOR_SUCCESS = "#248A3D"
COLOR_SUCCESS_BG = "#EAF7ED"
COLOR_WARNING = "#B25000"
COLOR_WARNING_BG = "#FFF4E5"
COLOR_DANGER = "#D70015"
COLOR_DANGER_BG = "#FDECEC"

APP_STYLESHEET = f"""
QWidget {{
    font-family: "Microsoft YaHei UI", "Segoe UI", "PingFang SC", sans-serif;
    font-size: 13px;
    color: {COLOR_TEXT_PRIMARY};
}}

QMainWindow, QDialog {{
    background-color: {COLOR_CANVAS};
}}

/* 侧边栏 */
QFrame#Sidebar {{
    background-color: {COLOR_SIDEBAR};
    border-right: 1px solid {COLOR_BORDER};
}}

QPushButton#NavButton {{
    text-align: left;
    padding: 10px 14px;
    border-radius: 8px;
    border: none;
    background: transparent;
    color: {COLOR_TEXT_PRIMARY};
    font-size: 13px;
    font-weight: 500;
}}

QPushButton#NavButton:hover {{
    background-color: rgba(0, 0, 0, 0.05);
}}

QPushButton#NavButton[active="true"] {{
    background-color: {COLOR_ACCENT};
    color: #FFFFFF;
    font-weight: 600;
}}

/* 纯白卡片容器 */
QFrame#Card {{
    background-color: {COLOR_SURFACE};
    border: 1px solid {COLOR_BORDER};
    border-radius: 12px;
}}

/* 虚线拖拽投放区 */
QFrame#DropZone {{
    background-color: #FAFAFC;
    border: 1.5px dashed {COLOR_BORDER_STRONG};
    border-radius: 10px;
}}

QFrame#DropZone[dragOver="true"] {{
    background-color: {COLOR_ACCENT_SOFT};
    border: 1.5px dashed {COLOR_ACCENT};
}}

/* 次要按钮（默认样式放在前面，避免覆盖 PrimaryButton） */
QPushButton, QPushButton#SecondaryButton {{
    background-color: {COLOR_SURFACE};
    color: {COLOR_TEXT_PRIMARY};
    border: 1px solid {COLOR_BORDER_STRONG};
    border-radius: 8px;
    padding: 7px 14px;
    font-size: 13px;
    min-height: 18px;
}}

QPushButton:hover, QPushButton#SecondaryButton:hover {{
    background-color: #F2F2F7;
    border-color: #AEAEB2;
}}

QPushButton:pressed, QPushButton#SecondaryButton:pressed {{
    background-color: #E5E5EA;
}}

/* 主操作按钮（Apple 蓝胶囊/圆角） */
QPushButton#PrimaryButton {{
    background-color: {COLOR_ACCENT};
    color: #FFFFFF;
    border: none;
    border-radius: 8px;
    padding: 9px 20px;
    font-size: 13px;
    font-weight: 600;
    min-height: 22px;
}}

QPushButton#PrimaryButton:hover {{
    background-color: {COLOR_ACCENT_HOVER};
}}

QPushButton#PrimaryButton:pressed {{
    background-color: {COLOR_ACCENT_PRESSED};
}}

QPushButton#PrimaryButton:disabled {{
    background-color: #C7C7CC;
    color: #FFFFFF;
}}

/* 文字链接型按钮（用于折叠区/次要操作） */
QPushButton#GhostButton {{
    background: transparent;
    border: none;
    color: {COLOR_ACCENT};
    padding: 4px 8px;
    font-weight: 500;
}}

QPushButton#GhostButton:hover {{
    background-color: {COLOR_ACCENT_SOFT};
    border-radius: 6px;
}}

/* 危险/删除按钮 */
QPushButton#DangerButton {{
    background-color: {COLOR_SURFACE};
    color: {COLOR_DANGER};
    border: 1px solid #F5C2C7;
    border-radius: 8px;
    padding: 7px 14px;
}}

QPushButton#DangerButton:hover {{
    background-color: {COLOR_DANGER_BG};
}}

/* 输入框与下拉框 */
QLineEdit, QComboBox, QSpinBox {{
    background-color: {COLOR_SURFACE};
    border: 1px solid {COLOR_BORDER_STRONG};
    border-radius: 8px;
    padding: 6px 10px;
    min-height: 20px;
    selection-background-color: {COLOR_ACCENT};
}}

QLineEdit:focus, QComboBox:focus, QSpinBox:focus {{
    border: 1.5px solid {COLOR_ACCENT};
}}

QComboBox::drop-down {{
    border: none;
    width: 24px;
}}

/* 列表与表格 */
QListWidget, QTableWidget {{
    background-color: {COLOR_SURFACE};
    border: 1px solid {COLOR_BORDER};
    border-radius: 10px;
    outline: none;
    gridline-color: #EFEFF4;
}}

QListWidget::item {{
    padding: 8px 10px;
    border-radius: 6px;
    margin: 2px 4px;
}}

QListWidget::item:selected {{
    background-color: {COLOR_ACCENT_SOFT};
    color: {COLOR_ACCENT};
    font-weight: 600;
}}

QListWidget::item:hover:!selected {{
    background-color: #F5F5F7;
}}

QTableWidget::item {{
    padding: 6px 8px;
}}

QTableWidget::item:selected {{
    background-color: {COLOR_ACCENT_SOFT};
    color: {COLOR_TEXT_PRIMARY};
}}

QHeaderView::section {{
    background-color: #FAFAFC;
    color: {COLOR_TEXT_SECONDARY};
    font-weight: 600;
    font-size: 12px;
    padding: 7px 8px;
    border: none;
    border-bottom: 1px solid {COLOR_BORDER};
    border-right: 1px solid #F0F0F5;
}}

/* 进度条 */
QProgressBar {{
    background-color: #E5E5EA;
    border: none;
    border-radius: 5px;
    height: 10px;
    text-align: center;
    color: transparent;
}}

QProgressBar::chunk {{
    background-color: {COLOR_ACCENT};
    border-radius: 5px;
}}

/* 滚动条极简风格 */
QScrollBar:vertical {{
    background: transparent;
    width: 8px;
    margin: 2px;
}}

QScrollBar::handle:vertical {{
    background: #C7C7CC;
    border-radius: 4px;
    min-height: 24px;
}}

QScrollBar::handle:vertical:hover {{
    background: #AEAEB2;
}}

QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {{
    height: 0px;
}}

QScrollBar:horizontal {{
    background: transparent;
    height: 8px;
    margin: 2px;
}}

QScrollBar::handle:horizontal {{
    background: #C7C7CC;
    border-radius: 4px;
    min-width: 24px;
}}

QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal {{
    width: 0px;
}}

QTabWidget::pane {{
    border: 1px solid {COLOR_BORDER};
    border-radius: 10px;
    background: {COLOR_SURFACE};
    top: -1px;
}}

QTabBar::tab {{
    background: transparent;
    color: {COLOR_TEXT_SECONDARY};
    padding: 8px 16px;
    border: none;
    font-weight: 500;
}}

QTabBar::tab:selected {{
    color: {COLOR_ACCENT};
    border-bottom: 2px solid {COLOR_ACCENT};
    font-weight: 600;
}}
"""


def make_card(parent: QWidget | None = None) -> QFrame:
    card = QFrame(parent)
    card.setObjectName("Card")
    return card


def make_page_header(title: str, subtitle: str) -> QWidget:
    """Apple 风格大标题 + 副标题说明栏。"""
    box = QWidget()
    v = QVBoxLayout(box)
    v.setContentsMargins(0, 0, 0, 6)
    v.setSpacing(4)

    t = QLabel(title)
    t.setStyleSheet(f"font-size: 22px; font-weight: 700; color: {COLOR_TEXT_PRIMARY};")
    s = QLabel(subtitle)
    s.setWordWrap(True)
    s.setStyleSheet(f"font-size: 13px; color: {COLOR_TEXT_SECONDARY};")

    v.addWidget(t)
    v.addWidget(s)
    return box


class DropZoneFrame(QFrame):
    """支持拖拽文件/文件夹且带悬停高亮的 Apple 风格投放区。"""

    paths_dropped = Signal(list)

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setObjectName("DropZone")
        self.setAcceptDrops(True)

    def _set_drag_over(self, state: bool) -> None:
        self.setProperty("dragOver", state)
        self.style().unpolish(self)
        self.style().polish(self)

    def dragEnterEvent(self, event: QDragEnterEvent) -> None:
        if event.mimeData().hasUrls():
            self._set_drag_over(True)
            event.acceptProposedAction()

    def dragLeaveEvent(self, event) -> None:
        self._set_drag_over(False)
        super().dragLeaveEvent(event)

    def dropEvent(self, event: QDropEvent) -> None:
        self._set_drag_over(False)
        paths = [u.toLocalFile() for u in event.mimeData().urls() if u.isLocalFile()]
        if paths:
            self.paths_dropped.emit(paths)


class DisclosureSection(QWidget):
    """渐进式披露折叠区（默认收起高级设置，保持主界面极简）。"""

    def __init__(self, title: str, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._expanded = False
        self._title = title

        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(6)

        header = QHBoxLayout()
        header.setContentsMargins(0, 0, 0, 0)
        self.toggle_btn = QPushButton(f"▸  {title}")
        self.toggle_btn.setObjectName("GhostButton")
        self.toggle_btn.setCursor(Qt.PointingHandCursor)
        self.toggle_btn.clicked.connect(self.toggle)
        header.addWidget(self.toggle_btn)
        header.addStretch()
        root.addLayout(header)

        self.content_frame = QFrame()
        self.content_frame.setObjectName("Card")
        self.content_frame.setVisible(False)
        self.content_layout = QVBoxLayout(self.content_frame)
        self.content_layout.setContentsMargins(16, 14, 16, 14)
        self.content_layout.setSpacing(10)
        root.addWidget(self.content_frame)

    def toggle(self) -> None:
        self.set_expanded(not self._expanded)

    def set_expanded(self, expanded: bool) -> None:
        self._expanded = expanded
        self.content_frame.setVisible(expanded)
        arrow = "▾" if expanded else "▸"
        self.toggle_btn.setText(f"{arrow}  {self._title}")
