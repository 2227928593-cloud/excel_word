"""单条字段映射规则的清洗/拼接/格式转换配置对话框（Apple HIG 风格）。"""

from __future__ import annotations

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QDialog,
    QFormLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

from docbridge.core.models import FieldLocator, MappingRule, TransformStep
from docbridge.ui.theme import make_card, make_page_header

DATE_PRESETS: list[tuple[str, str]] = [
    ("保持原样（不转换日期）", ""),
    ("2023年5月1日（中文无前导零）", "%Y年%-m月%-d日"),
    ("2023年05月01日（中文补零）", "%Y年%m月%d日"),
    ("2023年5月（仅年月）", "%Y年%-m月"),
    ("2023.05（点号年月）", "%Y.%m"),
    ("2023-05-01（标准短横线）", "%Y-%m-%d"),
    ("2023/05/01（斜杠格式）", "%Y/%m/%d"),
]


class RuleConfigDialog(QDialog):
    """配置多字段拼接、日期格式化、值替换、正则提取与空值默认值。"""

    def __init__(
        self,
        rule: MappingRule,
        available_sources: list[FieldLocator],
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.rule = rule
        self.available_sources = available_sources
        self.setWindowTitle(f"格式与拼接设置 · {rule.target_locator.label}")
        self.resize(560, 560)
        self._build_ui()
        self._load_rule()

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(22, 20, 22, 20)
        root.setSpacing(14)

        root.addWidget(
            make_page_header(
                f"设置“{self.rule.target_locator.label}”的写入方式",
                "支持把多个源字段拼在一起（如“单位 + 职务”），以及统一日期格式或设置空值默认文字。",
            )
        )

        # 源字段勾选卡片
        src_card = make_card()
        sv = QVBoxLayout(src_card)
        sv.setContentsMargins(14, 12, 14, 12)
        sv.setSpacing(8)
        sv.addWidget(QLabel("勾选数据来源（可多选，按勾选顺序拼接）："))
        self.src_list = QListWidget()
        self.src_list.setMaximumHeight(140)
        selected_uids = {loc.unique_id() for loc in self.rule.source_locators}
        for loc in self.available_sources:
            item = QListWidgetItem(loc.label)
            item.setData(Qt.UserRole, loc)
            item.setFlags(item.flags() | Qt.ItemIsUserCheckable)
            item.setCheckState(Qt.Checked if loc.unique_id() in selected_uids else Qt.Unchecked)
            self.src_list.addItem(item)
        sv.addWidget(self.src_list)
        root.addWidget(src_card)

        # 格式设置卡片
        fmt_card = make_card()
        fv = QFormLayout(fmt_card)
        fv.setContentsMargins(16, 14, 16, 14)
        fv.setSpacing(10)

        self.sep_edit = QLineEdit()
        self.sep_edit.setPlaceholderText("多个字段中间用什么隔开（如空格、- 或留空）")
        fv.addRow("多字段拼接分隔符：", self.sep_edit)

        self.date_combo = QComboBox()
        for text, fmt in DATE_PRESETS:
            self.date_combo.addItem(text, fmt)
        fv.addRow("统一日期格式：", self.date_combo)

        self.default_edit = QLineEdit()
        self.default_edit.setPlaceholderText("当源数据为空时自动填入（如“无”或留空）")
        fv.addRow("空值默认填入：", self.default_edit)

        self.vmap_edit = QLineEdit()
        self.vmap_edit.setPlaceholderText("可选替换规则，如：1=男;2=女")
        fv.addRow("内容替换字典：", self.vmap_edit)

        self.regex_edit = QLineEdit()
        self.regex_edit.setPlaceholderText("可选高级提取（正则表达式），一般留空即可")
        fv.addRow("正则提取：", self.regex_edit)

        self.strip_cb = QCheckBox("自动去掉前后多余空格和换行")
        fv.addRow("", self.strip_cb)

        self.required_cb = QCheckBox("标记为必填项（数据缺失时标红提醒）")
        fv.addRow("", self.required_cb)

        root.addWidget(fmt_card)

        foot = QHBoxLayout()
        foot.addStretch()
        btn_cancel = QPushButton("取消")
        btn_cancel.clicked.connect(self.reject)
        btn_ok = QPushButton("保存设置")
        btn_ok.setObjectName("PrimaryButton")
        btn_ok.setCursor(Qt.PointingHandCursor)
        btn_ok.clicked.connect(self._on_save)
        foot.addWidget(btn_cancel)
        foot.addWidget(btn_ok)
        root.addLayout(foot)

    def _load_rule(self) -> None:
        self.sep_edit.setText(self.rule.concat_separator)
        self.default_edit.setText(self.rule.default_value)
        self.required_cb.setChecked(self.rule.required)

        for step in self.rule.transforms:
            if step.type == "strip":
                self.strip_cb.setChecked(True)
            elif step.type == "date_format":
                fmt = step.params.get("output_format", "")
                idx = self.date_combo.findData(fmt)
                if idx >= 0:
                    self.date_combo.setCurrentIndex(idx)
            elif step.type == "regex_extract":
                self.regex_edit.setText(step.params.get("pattern", ""))
            elif step.type == "value_map":
                mp: dict[str, str] = step.params.get("mapping", {})
                self.vmap_edit.setText(";".join(f"{k}={v}" for k, v in mp.items()))

    def _on_save(self) -> None:
        chosen: list[FieldLocator] = []
        for i in range(self.src_list.count()):
            it = self.src_list.item(i)
            if it.checkState() == Qt.Checked:
                chosen.append(it.data(Qt.UserRole))
        if chosen:
            self.rule.source_locators = chosen

        self.rule.concat_separator = self.sep_edit.text()
        self.rule.default_value = self.default_edit.text()
        self.rule.required = self.required_cb.isChecked()

        steps: list[TransformStep] = []
        if self.strip_cb.isChecked():
            steps.append(TransformStep("strip", {}))

        date_fmt = self.date_combo.currentData()
        if date_fmt:
            steps.append(TransformStep("date_format", {"output_format": date_fmt}))

        regex_pat = self.regex_edit.text().strip()
        if regex_pat:
            steps.append(TransformStep("regex_extract", {"pattern": regex_pat, "group": 0}))

        vmap_raw = self.vmap_edit.text().strip()
        if vmap_raw:
            mp: dict[str, str] = {}
            for pair in vmap_raw.split(";"):
                if "=" in pair:
                    k, v = pair.split("=", 1)
                    mp[k.strip()] = v.strip()
            if mp:
                steps.append(TransformStep("value_map", {"mapping": mp}))

        self.rule.transforms = steps
        self.accept()
