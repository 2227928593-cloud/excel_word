"""DocBridge 主工作台窗口（Apple HIG 风格：侧边栏 + 极简三步工作流 + 渐进式披露）。"""

from __future__ import annotations

import datetime as dt
import os
from pathlib import Path

from docx import Document
from docx.shared import Pt
from openpyxl import Workbook
from PySide6.QtCore import Qt, QThread, Signal
from PySide6.QtGui import QColor
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QFileDialog,
    QFormLayout,
    QFrame,
    QHBoxLayout,
    QHeaderView,
    QInputDialog,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMainWindow,
    QMessageBox,
    QProgressBar,
    QPushButton,
    QRadioButton,
    QScrollArea,
    QSpinBox,
    QStackedWidget,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from docbridge.core.matcher import suggest_mappings
from docbridge.core.models import (
    DocumentStructure,
    ExecutionReport,
    FieldLocator,
    FlowDirection,
    MappingProfile,
    MappingRule,
    SourceConfig,
    TargetConfig,
    TransformStep,
)
from docbridge.core.profile_store import ProfileStore
from docbridge.engine.runner import BatchRunner
from docbridge.readers.excel_reader import inspect_excel
from docbridge.readers.word_reader import inspect_word
from docbridge.security.audit import SanitizedAuditLogger, SecureTempManager
from docbridge.ui.structure_picker import StructurePickerDialog
from docbridge.ui.theme import (
    COLOR_ACCENT,
    COLOR_ACCENT_SOFT,
    COLOR_BORDER,
    COLOR_DANGER_BG,
    COLOR_SUCCESS,
    COLOR_SUCCESS_BG,
    COLOR_TEXT_PRIMARY,
    COLOR_TEXT_SECONDARY,
    COLOR_WARNING_BG,
    DisclosureSection,
    DropZoneFrame,
    make_card,
    make_page_header,
)
from docbridge.ui.transform_dialog import RuleConfigDialog


EXCEL_EXTS = {".xlsx", ".xls"}
WORD_EXTS = {".docx", ".doc"}
ALL_SUPPORTED_EXTS = EXCEL_EXTS | WORD_EXTS


class BatchWorkerThread(QThread):
    """后台执行批量文档生成，避免阻塞 UI。"""

    progress = Signal(int, int, str)
    finished_report = Signal(object)
    failed_error = Signal(str)

    def __init__(
        self,
        runner: BatchRunner,
        source_files: list[Path],
        template_file: Path,
        output_dir: Path,
        profile: MappingProfile,
        single_record_index: int | None = None,
    ) -> None:
        super().__init__()
        self.runner = runner
        self.source_files = source_files
        self.template_file = template_file
        self.output_dir = output_dir
        self.profile = profile
        self.single_record_index = single_record_index
        self._cancelled = False

    def request_cancel(self) -> None:
        self._cancelled = True

    def run(self) -> None:
        try:
            report = self.runner.run_batch(
                self.source_files,
                self.template_file,
                self.output_dir,
                self.profile,
                progress_cb=lambda cur, tot, msg: self.progress.emit(cur, tot, msg),
                cancel_check=lambda: self._cancelled,
                single_record_index=self.single_record_index,
            )
            self.finished_report.emit(report)
        except Exception as exc:
            self.failed_error.emit(str(exc))


class MainWindow(QMainWindow):
    """DocBridge Apple 风格主窗口。"""

    def __init__(self, app_data_dir: Path) -> None:
        super().__init__()
        self.app_data_dir = Path(app_data_dir)
        self.profile_store = ProfileStore(self.app_data_dir / "profiles")
        self.audit_logger = SanitizedAuditLogger(self.app_data_dir / "logs")
        self.temp_mgr = SecureTempManager(self.app_data_dir / ".tmp_work")
        self.runner = BatchRunner(self.temp_mgr, self.audit_logger)

        self.source_files: list[Path] = []
        self.template_file: Path | None = None
        self.src_doc_type: str = "excel"
        self.tgt_doc_type: str = "word"
        self._auto_detected_src_mode: str = "table"
        self._last_inspected_pair: tuple[str, str] | None = None
        self._profile_loaded_flag: bool = False

        self.source_structure: DocumentStructure | None = None
        self.target_structure: DocumentStructure | None = None
        self.source_locators: list[FieldLocator] = []
        self.target_locators: list[FieldLocator] = []
        self.mapping_rules: list[MappingRule] = []
        self.worker: BatchWorkerThread | None = None

        self.setWindowTitle("DocBridge · 本地文档批量填表助手")
        self.resize(1160, 760)
        self.setMinimumSize(940, 640)
        self._build_ui()
        self._refresh_profile_combo()
        self._switch_step(0)

    # ------------------------------------------------------------------
    # 主骨架：macOS 侧边栏 + 三步内容画布
    # ------------------------------------------------------------------
    def _build_ui(self) -> None:
        central = QWidget()
        self.setCentralWidget(central)
        root = QHBoxLayout(central)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)

        root.addWidget(self._build_sidebar())

        self.stack = QStackedWidget()
        self.stack.addWidget(self._build_step1_files())
        self.stack.addWidget(self._build_step2_mapping())
        self.stack.addWidget(self._build_step3_preview_and_run())
        root.addWidget(self.stack, 1)

    def _build_sidebar(self) -> QFrame:
        sb = QFrame()
        sb.setObjectName("Sidebar")
        sb.setFixedWidth(228)
        v = QVBoxLayout(sb)
        v.setContentsMargins(16, 20, 16, 16)
        v.setSpacing(6)

        # 品牌标识
        brand = QLabel("DocBridge")
        brand.setStyleSheet(f"font-size: 19px; font-weight: 700; color: {COLOR_TEXT_PRIMARY}; padding-left: 4px;")
        v.addWidget(brand)

        badge = QLabel("●  完全离线 · 密不出机")
        badge.setStyleSheet(
            f"background-color: {COLOR_SUCCESS_BG}; color: {COLOR_SUCCESS}; "
            "border-radius: 6px; font-size: 11px; font-weight: 600; padding: 4px 8px;"
        )
        v.addWidget(badge)
        v.addSpacing(18)

        # 三步导航
        nav_lbl = QLabel("操作步骤")
        nav_lbl.setStyleSheet(f"font-size: 11px; font-weight: 600; color: {COLOR_TEXT_SECONDARY}; padding-left: 6px;")
        v.addWidget(nav_lbl)

        self.nav_buttons: list[QPushButton] = []
        steps = [
            ("1   选择文件", 0),
            ("2   对应字段", 1),
            ("3   预览并生成", 2),
        ]
        for text, idx in steps:
            btn = QPushButton(text)
            btn.setObjectName("NavButton")
            btn.setCursor(Qt.PointingHandCursor)
            btn.clicked.connect(lambda _checked=False, i=idx: self._switch_step(i))
            v.addWidget(btn)
            self.nav_buttons.append(btn)

        v.addSpacing(18)
        line = QFrame()
        line.setFrameShape(QFrame.HLine)
        line.setStyleSheet(f"background-color: {COLOR_BORDER}; max-height: 1px;")
        v.addWidget(line)
        v.addSpacing(12)

        # 快捷方案区
        prof_lbl = QLabel("常用方案（配置一次可复用）")
        prof_lbl.setStyleSheet(f"font-size: 11px; font-weight: 600; color: {COLOR_TEXT_SECONDARY}; padding-left: 4px;")
        v.addWidget(prof_lbl)

        self.profile_combo = QComboBox()
        v.addWidget(self.profile_combo)

        prof_btns = QHBoxLayout()
        prof_btns.setSpacing(6)
        btn_load = QPushButton("加载")
        btn_load.setCursor(Qt.PointingHandCursor)
        btn_load.clicked.connect(self._load_selected_profile)
        btn_save = QPushButton("保存当前")
        btn_save.setCursor(Qt.PointingHandCursor)
        btn_save.clicked.connect(self._save_current_profile)
        prof_btns.addWidget(btn_load)
        prof_btns.addWidget(btn_save)
        v.addLayout(prof_btns)

        v.addStretch()

        # 新手一键体验示例按钮
        demo_card = make_card()
        dv = QVBoxLayout(demo_card)
        dv.setContentsMargins(12, 12, 12, 12)
        dv.setSpacing(6)
        dt_lbl = QLabel("第一次使用？")
        dt_lbl.setStyleSheet(f"font-size: 12px; font-weight: 600; color: {COLOR_TEXT_PRIMARY};")
        ds_lbl = QLabel("点下方按钮自动生成一份虚构的干部表和模板，3 秒看懂全流程。")
        ds_lbl.setWordWrap(True)
        ds_lbl.setStyleSheet(f"font-size: 11px; color: {COLOR_TEXT_SECONDARY};")
        btn_demo = QPushButton("加载演示示例")
        btn_demo.setCursor(Qt.PointingHandCursor)
        btn_demo.clicked.connect(self._load_demo_workspace)
        dv.addWidget(dt_lbl)
        dv.addWidget(ds_lbl)
        dv.addWidget(btn_demo)
        v.addWidget(demo_card)

        v.addSpacing(6)
        btn_clean = QPushButton("清理本地临时文件")
        btn_clean.setObjectName("GhostButton")
        btn_clean.setCursor(Qt.PointingHandCursor)
        btn_clean.clicked.connect(self._clean_temp_files)
        v.addWidget(btn_clean)

        return sb

    def _switch_step(self, index: int) -> None:
        self.stack.setCurrentIndex(index)
        for i, btn in enumerate(self.nav_buttons):
            btn.setProperty("active", i == index)
            btn.style().unpolish(btn)
            btn.style().polish(btn)
        if index == 2 and self.source_files and self.mapping_rules:
            self._refresh_preview()

    # ------------------------------------------------------------------
    # 第 1 步：选择文件（极简双卡片 + 自动识别流向 + 折叠高级选项）
    # ------------------------------------------------------------------
    def _build_step1_files(self) -> QWidget:
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.NoFrame)
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        scroll.setObjectName("StepScrollArea")
        scroll.setStyleSheet(
            "QScrollArea#StepScrollArea { background: transparent; border: none; }"
            "QScrollArea#StepScrollArea > QWidget > QWidget { background: transparent; }"
        )

        page = QWidget()
        layout = QVBoxLayout(page)
        layout.setContentsMargins(28, 24, 28, 24)
        layout.setSpacing(16)

        layout.addWidget(
            make_page_header(
                "第 1 步：把要处理的文件放进来",
                "左边放“有数据的原文件”，右边放“要填写的空白模板”。支持新旧版 Excel（.xlsx / .xls）和 Word（.docx / .doc），程序会自动识别转换方向。",
            )
        )

        # 双卡片主区域
        cards_row = QHBoxLayout()
        cards_row.setSpacing(14)

        # 左卡：源文件
        src_card = make_card()
        sv = QVBoxLayout(src_card)
        sv.setContentsMargins(18, 16, 18, 16)
        sv.setSpacing(12)

        s_title = QLabel("① 从哪里取数据？（源文件）")
        s_title.setStyleSheet("font-size: 15px; font-weight: 600;")
        s_desc = QLabel("例如：干部信息台账.xlsx，或多份待汇总的 Word 登记表")
        s_desc.setStyleSheet(f"font-size: 12px; color: {COLOR_TEXT_SECONDARY};")
        sv.addWidget(s_title)
        sv.addWidget(s_desc)

        self.src_drop_zone = DropZoneFrame()
        self.src_drop_zone.paths_dropped.connect(self._add_source_paths)
        dz_l = QVBoxLayout(self.src_drop_zone)
        dz_l.setContentsMargins(14, 18, 14, 18)
        dz_l.setSpacing(8)
        dz_l.setAlignment(Qt.AlignCenter)

        self.src_empty_lbl = QLabel("把 Excel / Word 文件或文件夹拖到这里")
        self.src_empty_lbl.setAlignment(Qt.AlignCenter)
        self.src_empty_lbl.setStyleSheet(f"color: {COLOR_TEXT_SECONDARY}; font-size: 13px;")
        dz_l.addWidget(self.src_empty_lbl)

        s_btn_row = QHBoxLayout()
        s_btn_row.setAlignment(Qt.AlignCenter)
        btn_add_f = QPushButton("选择文件...")
        btn_add_f.setCursor(Qt.PointingHandCursor)
        btn_add_f.clicked.connect(self._browse_source_files)
        btn_add_d = QPushButton("选择整个文件夹...")
        btn_add_d.setCursor(Qt.PointingHandCursor)
        btn_add_d.clicked.connect(self._browse_source_folder)
        s_btn_row.addWidget(btn_add_f)
        s_btn_row.addWidget(btn_add_d)
        dz_l.addLayout(s_btn_row)
        sv.addWidget(self.src_drop_zone)

        self.src_list = QListWidget()
        self.src_list.setMinimumHeight(140)
        sv.addWidget(self.src_list, 1)

        s_foot = QHBoxLayout()
        self.src_count_lbl = QLabel("尚未添加文件")
        self.src_count_lbl.setStyleSheet(f"font-size: 12px; color: {COLOR_TEXT_SECONDARY};")
        btn_rm_src = QPushButton("移除选中")
        btn_rm_src.setObjectName("GhostButton")
        btn_rm_src.clicked.connect(self._remove_selected_sources)
        btn_clr_src = QPushButton("清空")
        btn_clr_src.setObjectName("GhostButton")
        btn_clr_src.clicked.connect(self._clear_sources)
        s_foot.addWidget(self.src_count_lbl)
        s_foot.addStretch()
        s_foot.addWidget(btn_rm_src)
        s_foot.addWidget(btn_clr_src)
        sv.addLayout(s_foot)

        cards_row.addWidget(src_card, 1)

        # 中间流向指示胶囊
        mid_box = QVBoxLayout()
        mid_box.setAlignment(Qt.AlignCenter)
        self.flow_pill = QLabel("自动识别\n→")
        self.flow_pill.setAlignment(Qt.AlignCenter)
        self.flow_pill.setFixedWidth(96)
        self.flow_pill.setStyleSheet(
            f"background-color: {COLOR_ACCENT_SOFT}; color: {COLOR_ACCENT}; "
            "border-radius: 10px; font-weight: 600; font-size: 12px; padding: 10px 6px;"
        )
        mid_box.addWidget(self.flow_pill)
        cards_row.addLayout(mid_box)

        # 右卡：目标模板
        tgt_card = make_card()
        tv = QVBoxLayout(tgt_card)
        tv.setContentsMargins(18, 16, 18, 16)
        tv.setSpacing(12)

        t_title = QLabel("② 要填到哪个模板里？（目标模板）")
        t_title.setStyleSheet("font-size: 15px; font-weight: 600;")
        t_desc = QLabel("程序会完整保留模板原有的字体、边框、表格和页眉页脚")
        t_desc.setStyleSheet(f"font-size: 12px; color: {COLOR_TEXT_SECONDARY};")
        tv.addWidget(t_title)
        tv.addWidget(t_desc)

        self.tpl_drop_zone = DropZoneFrame()
        self.tpl_drop_zone.paths_dropped.connect(self._set_template_from_drop)
        tdz = QVBoxLayout(self.tpl_drop_zone)
        tdz.setContentsMargins(14, 24, 14, 24)
        tdz.setSpacing(10)
        tdz.setAlignment(Qt.AlignCenter)

        self.tpl_name_lbl = QLabel("把目标 Word / Excel 模板拖到这里")
        self.tpl_name_lbl.setAlignment(Qt.AlignCenter)
        self.tpl_name_lbl.setWordWrap(True)
        self.tpl_name_lbl.setStyleSheet(f"color: {COLOR_TEXT_SECONDARY}; font-size: 13px;")
        tdz.addWidget(self.tpl_name_lbl)

        btn_pick_tpl = QPushButton("选择模板文件...")
        btn_pick_tpl.setCursor(Qt.PointingHandCursor)
        btn_pick_tpl.clicked.connect(self._browse_template_file)
        tdz.addWidget(btn_pick_tpl, 0, Qt.AlignCenter)
        tv.addWidget(self.tpl_drop_zone)

        # 最常用的 2 选 1 生成方式
        mode_lbl = QLabel("生成方式：")
        mode_lbl.setStyleSheet("font-weight: 600; margin-top: 6px;")
        tv.addWidget(mode_lbl)

        self.rb_one_per = QRadioButton("每条记录生成一份独立文件")
        self.rb_append = QRadioButton("全部汇总填进同一张模板表")
        self.rb_one_per.setChecked(True)
        tv.addWidget(self.rb_one_per)
        tv.addWidget(self.rb_append)
        mode_tip = QLabel("提示：如把 50 行干部表生成 50 份 Word 选第一项；把多份 Word 汇总到 1 张 Excel 选第二项。")
        mode_tip.setWordWrap(True)
        mode_tip.setStyleSheet(f"font-size: 12px; color: {COLOR_TEXT_SECONDARY};")
        tv.addWidget(mode_tip)
        tv.addStretch()

        cards_row.addWidget(tgt_card, 1)
        layout.addLayout(cards_row)

        # 渐进式披露：高级解析选项（默认折叠，不干扰普通用户）
        self.adv_section = DisclosureSection("高级解析设置（仅当表格有多行表头、指定工作表或特殊布局时才需展开）")
        adv_form = QFormLayout()
        adv_form.setSpacing(10)

        self.src_mode_combo = QComboBox()
        self.src_mode_combo.addItem("自动推荐（Excel按行读 / Word按表单读）", "auto")
        self.src_mode_combo.addItem("Excel 列表模式（每行一条记录）", "excel_table")
        self.src_mode_combo.addItem("Excel 自由表单模式（每个文件一条记录）", "excel_form")
        self.src_mode_combo.addItem("Word 自由表单模式（每个文件一条记录）", "word_form")
        self.src_mode_combo.addItem("Word 清单表格模式（读取表内多行）", "word_table")
        adv_form.addRow("源文件读取方式：", self.src_mode_combo)

        self.src_sheet_edit = QLineEdit()
        self.src_sheet_edit.setPlaceholderText("留空默认读取第 1 个工作表")
        adv_form.addRow("源 Excel 工作表名：", self.src_sheet_edit)

        self.src_header_edit = QLineEdit("1")
        self.src_header_edit.setPlaceholderText("普通表头填 1；两行合并表头填 1,2")
        adv_form.addRow("源 Excel 表头行号：", self.src_header_edit)

        self.src_data_start_spin = QSpinBox()
        self.src_data_start_spin.setRange(1, 9999)
        self.src_data_start_spin.setValue(2)
        adv_form.addRow("源 Excel 数据起始行：", self.src_data_start_spin)

        self.src_fill_merged_cb = QCheckBox("自动向下补齐纵向合并单元格（例如多个人员共用一个合并的单位格）")
        self.src_fill_merged_cb.setChecked(True)
        adv_form.addRow("", self.src_fill_merged_cb)

        self.tgt_sheet_edit = QLineEdit()
        self.tgt_sheet_edit.setPlaceholderText("留空默认写入第 1 个工作表")
        adv_form.addRow("目标 Excel 工作表名：", self.tgt_sheet_edit)

        self.tgt_header_spin = QSpinBox()
        self.tgt_header_spin.setRange(1, 999)
        self.tgt_header_spin.setValue(1)
        adv_form.addRow("目标 Excel 表头行（汇总模式）：", self.tgt_header_spin)

        self.tgt_start_spin = QSpinBox()
        self.tgt_start_spin.setRange(1, 9999)
        self.tgt_start_spin.setValue(2)
        adv_form.addRow("目标 Excel 写入起始行：", self.tgt_start_spin)

        self.word_tbl_spin = QSpinBox()
        self.word_tbl_spin.setRange(1, 100)
        self.word_tbl_spin.setValue(1)
        adv_form.addRow("Word 清单表格序号（第几个表）：", self.word_tbl_spin)

        self.adv_section.content_layout.addLayout(adv_form)
        layout.addWidget(self.adv_section)

        # 底部主操作栏
        foot = QHBoxLayout()
        self.step1_hint_lbl = QLabel("添加源文件和目标模板后，点击右侧按钮继续")
        self.step1_hint_lbl.setStyleSheet(f"color: {COLOR_TEXT_SECONDARY}; font-size: 12px;")
        foot.addWidget(self.step1_hint_lbl)
        foot.addStretch()

        self.btn_step1_next = QPushButton("读取文件内容并继续  →")
        self.btn_step1_next.setObjectName("PrimaryButton")
        self.btn_step1_next.setCursor(Qt.PointingHandCursor)
        self.btn_step1_next.clicked.connect(self._inspect_documents_and_next)
        foot.addWidget(self.btn_step1_next)
        layout.addLayout(foot)

        scroll.setWidget(page)
        return scroll

    # ------------------------------------------------------------------
    # 第 2 步：对应字段（傻瓜式智能匹配 + 鼠标点选表格格子）
    # ------------------------------------------------------------------
    def _build_step2_mapping(self) -> QWidget:
        page = QWidget()
        layout = QVBoxLayout(page)
        layout.setContentsMargins(28, 24, 28, 24)
        layout.setSpacing(14)

        layout.addWidget(
            make_page_header(
                "第 2 步：告诉程序“哪项填到哪里”",
                "先点“一键智能匹配”自动配对；如果表格结构不固定或没识别出某个格子，点“在表格里直接点选”用鼠标点击对应格子即可。",
            )
        )

        # 快捷操作栏
        action_bar = QHBoxLayout()
        btn_auto = QPushButton("⚡  一键智能匹配")
        btn_auto.setObjectName("PrimaryButton")
        btn_auto.setCursor(Qt.PointingHandCursor)
        btn_auto.clicked.connect(self._auto_match_fields)
        action_bar.addWidget(btn_auto)

        btn_pick_src = QPushButton("在源表格里直接点选...")
        btn_pick_src.setCursor(Qt.PointingHandCursor)
        btn_pick_src.clicked.connect(self._pick_source_locator)
        action_bar.addWidget(btn_pick_src)

        btn_pick_tgt = QPushButton("在模板表格里直接点选...")
        btn_pick_tgt.setCursor(Qt.PointingHandCursor)
        btn_pick_tgt.clicked.connect(self._pick_target_locator)
        action_bar.addWidget(btn_pick_tgt)

        action_bar.addStretch()
        self.match_status_lbl = QLabel("")
        self.match_status_lbl.setStyleSheet(f"color: {COLOR_TEXT_SECONDARY}; font-size: 12px;")
        action_bar.addWidget(self.match_status_lbl)
        layout.addLayout(action_bar)

        # 上半区：左源字段 + 中配对按钮 + 右目标位置
        upper = QHBoxLayout()
        upper.setSpacing(12)

        src_card = make_card()
        sv = QVBoxLayout(src_card)
        sv.setContentsMargins(14, 12, 14, 12)
        sv.setSpacing(8)
        sv.addWidget(QLabel("源文件里的数据项（选一项）"))
        self.src_field_list = QListWidget()
        sv.addWidget(self.src_field_list, 1)
        upper.addWidget(src_card, 1)

        mid_col = QVBoxLayout()
        mid_col.setAlignment(Qt.AlignCenter)
        btn_bind = QPushButton("配对  →")
        btn_bind.setCursor(Qt.PointingHandCursor)
        btn_bind.setStyleSheet("font-weight: 600; padding: 10px 14px;")
        btn_bind.clicked.connect(self._bind_selected_fields)
        mid_col.addWidget(btn_bind)
        upper.addLayout(mid_col)

        tgt_card = make_card()
        tv = QVBoxLayout(tgt_card)
        tv.setContentsMargins(14, 12, 14, 12)
        tv.setSpacing(8)
        tv.addWidget(QLabel("模板里的待填位置（选一项）"))
        self.tgt_field_list = QListWidget()
        tv.addWidget(self.tgt_field_list, 1)
        upper.addWidget(tgt_card, 1)

        layout.addLayout(upper, 5)

        # 下半区：已建立的对应关系卡片
        map_card = make_card()
        mv = QVBoxLayout(map_card)
        mv.setContentsMargins(14, 12, 14, 12)
        mv.setSpacing(8)

        mh = QHBoxLayout()
        m_title = QLabel("已建立的对应关系（双击某行可设置日期格式、多字段拼接或默认值）")
        m_title.setStyleSheet("font-weight: 600;")
        mh.addWidget(m_title)
        mh.addStretch()

        btn_edit_rule = QPushButton("设置格式/拼接")
        btn_edit_rule.setObjectName("GhostButton")
        btn_edit_rule.clicked.connect(self._edit_selected_mapping_rule)
        btn_del_rule = QPushButton("删除选中")
        btn_del_rule.setObjectName("GhostButton")
        btn_del_rule.clicked.connect(self._delete_selected_mapping)
        btn_clr_rule = QPushButton("清空")
        btn_clr_rule.setObjectName("GhostButton")
        btn_clr_rule.clicked.connect(self._clear_mappings)
        mh.addWidget(btn_edit_rule)
        mh.addWidget(btn_del_rule)
        mh.addWidget(btn_clr_rule)
        mv.addLayout(mh)

        self.map_table = QTableWidget(0, 4)
        self.map_table.setHorizontalHeaderLabels(["取自源文件", "填到模板位置", "格式与清洗", "必填"])
        self.map_table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        self.map_table.horizontalHeader().setSectionResizeMode(3, QHeaderView.ResizeToContents)
        self.map_table.setSelectionBehavior(QTableWidget.SelectRows)
        self.map_table.setEditTriggers(QTableWidget.NoEditTriggers)
        self.map_table.verticalHeader().setVisible(False)
        self.map_table.cellDoubleClicked.connect(lambda r, _c: self._edit_mapping_rule(r))
        mv.addWidget(self.map_table, 1)

        layout.addWidget(map_card, 5)

        # 底部翻页栏
        foot = QHBoxLayout()
        btn_back = QPushButton("←  返回选文件")
        btn_back.setCursor(Qt.PointingHandCursor)
        btn_back.clicked.connect(lambda: self._switch_step(0))
        foot.addWidget(btn_back)
        foot.addStretch()

        btn_next = QPushButton("下一步：预览效果  →")
        btn_next.setObjectName("PrimaryButton")
        btn_next.setCursor(Qt.PointingHandCursor)
        btn_next.clicked.connect(self._go_to_preview)
        foot.addWidget(btn_next)
        layout.addLayout(foot)

        return page

    # ------------------------------------------------------------------
    # 第 3 步：预览并批量生成（所见即所得 + 一键生成）
    # ------------------------------------------------------------------
    def _build_step3_preview_and_run(self) -> QWidget:
        page = QWidget()
        layout = QVBoxLayout(page)
        layout.setContentsMargins(28, 24, 28, 24)
        layout.setSpacing(14)

        layout.addWidget(
            make_page_header(
                "第 3 步：确认效果并批量生成",
                "先核对下方前 20 条数据；也可以先生成 1 份样例文件打开看看排版效果，没问题再一键批量生成全部文件。",
            )
        )

        # 预览卡片
        prev_card = make_card()
        pv = QVBoxLayout(prev_card)
        pv.setContentsMargins(16, 14, 16, 14)
        pv.setSpacing(10)

        ph = QHBoxLayout()
        self.preview_summary_lbl = QLabel("数据预览（前 20 条）")
        self.preview_summary_lbl.setStyleSheet("font-weight: 600;")
        ph.addWidget(self.preview_summary_lbl)
        ph.addStretch()

        btn_refresh = QPushButton("刷新预览")
        btn_refresh.setObjectName("GhostButton")
        btn_refresh.clicked.connect(self._refresh_preview)
        ph.addWidget(btn_refresh)

        btn_sample = QPushButton("生成第 1 份样例并打开看看")
        btn_sample.setCursor(Qt.PointingHandCursor)
        btn_sample.clicked.connect(self._generate_single_sample)
        ph.addWidget(btn_sample)
        pv.addLayout(ph)

        self.preview_table = QTableWidget()
        self.preview_table.setEditTriggers(QTableWidget.NoEditTriggers)
        self.preview_table.verticalHeader().setVisible(False)
        pv.addWidget(self.preview_table, 1)
        layout.addWidget(prev_card, 5)

        # 输出与执行卡片
        out_card = make_card()
        ov = QVBoxLayout(out_card)
        ov.setContentsMargins(18, 16, 18, 16)
        ov.setSpacing(12)

        form = QFormLayout()
        form.setSpacing(10)

        dir_row = QHBoxLayout()
        self.out_dir_edit = QLineEdit()
        self.out_dir_edit.setPlaceholderText("选择生成文件的保存文件夹...")
        btn_dir = QPushButton("更改目录...")
        btn_dir.setCursor(Qt.PointingHandCursor)
        btn_dir.clicked.connect(self._browse_output_dir)
        dir_row.addWidget(self.out_dir_edit, 1)
        dir_row.addWidget(btn_dir)
        form.addRow("保存到文件夹：", dir_row)

        name_row = QHBoxLayout()
        self.filename_pattern_edit = QLineEdit("{序号}_{主字段}")
        self.filename_pattern_edit.setPlaceholderText("例如：{姓名}_{单位}_任免表")
        name_row.addWidget(self.filename_pattern_edit, 1)
        for token in ("{序号}", "{主字段}", "{源文件名}"):
            b = QPushButton(f"+ {token}")
            b.setObjectName("GhostButton")
            b.clicked.connect(lambda _checked=False, t=token: self.filename_pattern_edit.insert(t))
            name_row.addWidget(b)
        form.addRow("生成文件命名：", name_row)
        ov.addLayout(form)

        # 更多输出设置（默认折叠）
        self.out_adv = DisclosureSection("更多输出选项（重名防覆盖 / 指定旧版 .doc 或 .xls 格式）")
        out_adv_form = QFormLayout()
        self.conflict_combo = QComboBox()
        self.conflict_combo.addItem("自动加序号防覆盖（推荐，如 _1, _2）", "auto_suffix")
        self.conflict_combo.addItem("跳过已存在的同名文件", "skip")
        self.conflict_combo.addItem("直接覆盖同名文件", "overwrite")
        out_adv_form.addRow("遇到重名文件时：", self.conflict_combo)

        self.ext_combo = QComboBox()
        self.ext_combo.addItem("与模板格式保持一致（推荐）", "")
        self.ext_combo.addItem("保存为新版 .docx", ".docx")
        self.ext_combo.addItem("保存为旧版 .doc（需本机有 Office/WPS）", ".doc")
        self.ext_combo.addItem("保存为新版 .xlsx", ".xlsx")
        self.ext_combo.addItem("保存为旧版 .xls（需本机有 Office/WPS）", ".xls")
        out_adv_form.addRow("输出文件格式：", self.ext_combo)
        self.out_adv.content_layout.addLayout(out_adv_form)
        ov.addWidget(self.out_adv)

        # 进度条与执行按钮
        self.progress_bar = QProgressBar()
        self.progress_bar.setValue(0)
        ov.addWidget(self.progress_bar)

        run_row = QHBoxLayout()
        btn_back = QPushButton("←  返回改字段")
        btn_back.setCursor(Qt.PointingHandCursor)
        btn_back.clicked.connect(lambda: self._switch_step(1))
        run_row.addWidget(btn_back)

        self.report_summary_lbl = QLabel("准备就绪")
        self.report_summary_lbl.setStyleSheet(f"color: {COLOR_TEXT_SECONDARY}; font-size: 12px; padding-left: 8px;")
        run_row.addWidget(self.report_summary_lbl, 1)

        self.btn_open_out = QPushButton("打开输出文件夹")
        self.btn_open_out.setCursor(Qt.PointingHandCursor)
        self.btn_open_out.clicked.connect(self._open_output_dir)
        run_row.addWidget(self.btn_open_out)

        self.btn_cancel = QPushButton("停止")
        self.btn_cancel.setObjectName("DangerButton")
        self.btn_cancel.setEnabled(False)
        self.btn_cancel.clicked.connect(self._cancel_batch_run)
        run_row.addWidget(self.btn_cancel)

        self.btn_run = QPushButton("开始批量生成")
        self.btn_run.setObjectName("PrimaryButton")
        self.btn_run.setCursor(Qt.PointingHandCursor)
        self.btn_run.setMinimumWidth(140)
        self.btn_run.clicked.connect(self._start_batch_run)
        run_row.addWidget(self.btn_run)
        ov.addLayout(run_row)

        # 异常明细表（有异常时才显示，平时保持清爽）
        self.issue_table = QTableWidget(0, 4)
        self.issue_table.setHorizontalHeaderLabels(["级别", "第几条", "相关字段", "原因说明（已脱敏）"])
        self.issue_table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        self.issue_table.setEditTriggers(QTableWidget.NoEditTriggers)
        self.issue_table.verticalHeader().setVisible(False)
        self.issue_table.setMaximumHeight(120)
        self.issue_table.setVisible(False)
        ov.addWidget(self.issue_table)

        layout.addWidget(out_card, 4)
        return page

    # ------------------------------------------------------------------
    # 智能识别方向 & 文件添加逻辑
    # ------------------------------------------------------------------
    def _update_detected_flow(self) -> None:
        if self.source_files:
            ext = self.source_files[0].suffix.lower()
            self.src_doc_type = "excel" if ext in EXCEL_EXTS else "word"
        if self.template_file is not None:
            ext = self.template_file.suffix.lower()
            self.tgt_doc_type = "excel" if ext in EXCEL_EXTS else "word"

        if self.source_files and self.template_file is not None:
            s_lbl = "Excel" if self.src_doc_type == "excel" else "Word"
            t_lbl = "Excel" if self.tgt_doc_type == "excel" else "Word"
            self.flow_pill.setText(f"{s_lbl}\n↓\n{t_lbl}")
            self.flow_pill.setStyleSheet(
                f"background-color: {COLOR_SUCCESS_BG}; color: {COLOR_SUCCESS}; "
                "border-radius: 10px; font-weight: 700; font-size: 13px; padding: 10px 6px;"
            )
            self.step1_hint_lbl.setText(f"已自动识别为：{s_lbl} → {t_lbl}，点击右侧按钮继续")
            # Word -> Excel 默认更常汇总到一张表
            if self.src_doc_type == "word" and self.tgt_doc_type == "excel":
                self.rb_append.setChecked(True)
        else:
            self.flow_pill.setText("自动识别\n→")
            self.flow_pill.setStyleSheet(
                f"background-color: {COLOR_ACCENT_SOFT}; color: {COLOR_ACCENT}; "
                "border-radius: 10px; font-weight: 600; font-size: 12px; padding: 10px 6px;"
            )

    def _add_source_paths(self, raw_paths: list[str]) -> None:
        existing = {str(p.resolve()) for p in self.source_files}
        # 若已有文件，保持同类型；若为空，以第一个拖入文件的类型为准
        target_exts = (
            (EXCEL_EXTS if self.src_doc_type == "excel" else WORD_EXTS)
            if self.source_files
            else ALL_SUPPORTED_EXTS
        )

        added = 0
        for item in raw_paths:
            p = Path(item)
            candidates = list(p.rglob("*")) if p.is_dir() else [p]
            for f in candidates:
                if f.is_file() and f.suffix.lower() in target_exts and not f.name.startswith("~$"):
                    if not self.source_files:
                        self.src_doc_type = "excel" if f.suffix.lower() in EXCEL_EXTS else "word"
                        target_exts = EXCEL_EXTS if self.src_doc_type == "excel" else WORD_EXTS
                    key = str(f.resolve())
                    if key not in existing:
                        existing.add(key)
                        self.source_files.append(f)
                        self.src_list.addItem(f"📄  {f.name}")
                        added += 1

        self.src_count_lbl.setText(f"已添加 {len(self.source_files)} 个源文件" if self.source_files else "尚未添加文件")
        self._update_detected_flow()
        if added == 0 and raw_paths:
            QMessageBox.information(self, "未添加文件", "请拖入有效的 Excel（.xlsx/.xls）或 Word（.docx/.doc）文件。")

    def _browse_source_files(self) -> None:
        files, _ = QFileDialog.getOpenFileNames(
            self, "选择源文件", "", "办公文档 (*.xlsx *.xls *.docx *.doc)"
        )
        if files:
            self._add_source_paths(files)

    def _browse_source_folder(self) -> None:
        folder = QFileDialog.getExistingDirectory(self, "选择包含源文件的文件夹")
        if folder:
            self._add_source_paths([folder])

    def _remove_selected_sources(self) -> None:
        rows = sorted({idx.row() for idx in self.src_list.selectedIndexes()}, reverse=True)
        for r in rows:
            self.src_list.takeItem(r)
            if 0 <= r < len(self.source_files):
                self.source_files.pop(r)
        self.src_count_lbl.setText(f"已添加 {len(self.source_files)} 个源文件" if self.source_files else "尚未添加文件")
        self._update_detected_flow()

    def _clear_sources(self) -> None:
        self.src_list.clear()
        self.source_files.clear()
        self.src_count_lbl.setText("尚未添加文件")
        self._update_detected_flow()

    def _set_template_path(self, path: Path) -> None:
        if not path.is_file() or path.suffix.lower() not in ALL_SUPPORTED_EXTS:
            QMessageBox.warning(self, "格式不支持", "请选择有效的 Word（.docx/.doc）或 Excel（.xlsx/.xls）模板文件。")
            return
        self.template_file = path
        self.tpl_name_lbl.setText(f"已选择模板：\n{path.name}")
        self.tpl_name_lbl.setStyleSheet(f"color: {COLOR_TEXT_PRIMARY}; font-weight: 600; font-size: 13px;")
        if not self.out_dir_edit.text().strip():
            self.out_dir_edit.setText(str(path.parent / "DocBridge_输出"))
        self._update_detected_flow()

    def _set_template_from_drop(self, paths: list[str]) -> None:
        if paths:
            self._set_template_path(Path(paths[0]))

    def _browse_template_file(self) -> None:
        file, _ = QFileDialog.getOpenFileName(
            self, "选择目标模板文件", "", "办公模板 (*.docx *.doc *.xlsx *.xls)"
        )
        if file:
            self._set_template_path(Path(file))

    def _parse_header_rows(self) -> list[int]:
        raw = self.src_header_edit.text().strip()
        rows = [int(p.strip()) for p in raw.replace("，", ",").split(",") if p.strip().isdigit()]
        return rows or [1]

    def _inspect_documents_and_next(self) -> None:
        if not self.source_files:
            QMessageBox.information(self, "请先选择源文件", "请先把有数据的 Excel 或 Word 文件拖到左侧卡片中。")
            return
        if self.template_file is None or not self.template_file.is_file():
            QMessageBox.information(self, "请先选择目标模板", "请把要填写的空白 Word 或 Excel 模板拖到右侧卡片中。")
            return

        try:
            chosen_mode = self.src_mode_combo.currentData()
            if self.src_doc_type == "excel":
                xl_force = "form" if chosen_mode == "excel_form" else ("table" if chosen_mode == "excel_table" else "auto")
                self.source_structure = inspect_excel(
                    self.source_files[0],
                    header_rows=self._parse_header_rows(),
                    force_mode=xl_force,
                )
                if "DETECTED_EXCEL_FORM" in self.source_structure.warnings:
                    self._auto_detected_src_mode = "form"
                else:
                    self._auto_detected_src_mode = "table"
            else:
                wd_is_table = chosen_mode == "word_table"
                self.source_structure = inspect_word(
                    self.source_files[0],
                    self.temp_mgr,
                    include_table_columns=wd_is_table,
                )
                self._auto_detected_src_mode = "table" if wd_is_table else "form"

            if self.tgt_doc_type == "excel":
                tgt_force = "table" if self.rb_append.isChecked() else "auto"
                self.target_structure = inspect_excel(
                    self.template_file,
                    header_rows=[self.tgt_header_spin.value()],
                    force_mode=tgt_force,
                )
            else:
                self.target_structure = inspect_word(
                    self.template_file,
                    self.temp_mgr,
                    include_table_columns=self.rb_append.isChecked(),
                )

            cur_pair = (str(self.source_files[0].resolve()), str(self.template_file.resolve()))
            if self._last_inspected_pair != cur_pair and not self._profile_loaded_flag:
                self.mapping_rules.clear()
            self._last_inspected_pair = cur_pair
            self._profile_loaded_flag = False

            self.source_locators = list(self.source_structure.suggested_locators)
            self.target_locators = list(self.target_structure.suggested_locators)
            self._refresh_locator_lists()

            if not self.mapping_rules:
                self._auto_match_fields(silent=True)

            mode_desc = "单人表单" if self._auto_detected_src_mode == "form" else "多行台账表"
            self.match_status_lbl.setText(
                f"已识别为{mode_desc} · 自动配对 {len(self.mapping_rules)} 项，可继续微调"
            )
            self._switch_step(1)
        except Exception as exc:
            QMessageBox.critical(self, "无法读取文件", f"读取文档内容时遇到问题：\n{exc}")

    # ------------------------------------------------------------------
    # 第 2 步：字段配对逻辑
    # ------------------------------------------------------------------
    def _format_locator_human(self, loc: FieldLocator) -> str:
        adj_dir = "下方格" if loc.direction == "down" else "右侧格"
        tag = {
            "excel_column": "Excel 列",
            "excel_cell": f"单元格 {loc.coord}",
            "word_placeholder": "占位符",
            "word_table_adjacent": f"表格{loc.table_index + 1}·{adj_dir}",
            "word_table_cell": f"表格{loc.table_index + 1}·第{loc.row + 1}行第{loc.col + 1}列",
            "word_table_column": f"表格{loc.table_index + 1}·列",
            "word_bookmark": "书签",
            "word_paragraph": f"正文第{loc.paragraph_index + 1}段",
        }.get(loc.kind, loc.kind)
        return f"{loc.label}   ({tag})"

    def _refresh_locator_lists(self) -> None:
        self.src_field_list.clear()
        for loc in self.source_locators:
            it = QListWidgetItem(self._format_locator_human(loc))
            it.setData(Qt.UserRole, loc)
            self.src_field_list.addItem(it)

        self.tgt_field_list.clear()
        for loc in self.target_locators:
            it = QListWidgetItem(self._format_locator_human(loc))
            it.setData(Qt.UserRole, loc)
            self.tgt_field_list.addItem(it)

    def _pick_source_locator(self) -> None:
        if self.source_structure is None:
            QMessageBox.information(self, "提示", "请先在第 1 步读取文件。")
            return
        dlg = StructurePickerDialog(self.source_structure, "从源文件中点选数据位置", self)
        if dlg.exec() and dlg.selected_locator is not None:
            loc = dlg.selected_locator
            if all(x.unique_id() != loc.unique_id() for x in self.source_locators):
                self.source_locators.append(loc)
                self._refresh_locator_lists()
            self.src_field_list.setCurrentRow(self.src_field_list.count() - 1)

    def _pick_target_locator(self) -> None:
        if self.target_structure is None:
            QMessageBox.information(self, "提示", "请先在第 1 步读取文件。")
            return
        dlg = StructurePickerDialog(self.target_structure, "从模板中点选要填写的格子", self)
        if dlg.exec() and dlg.selected_locator is not None:
            loc = dlg.selected_locator
            if all(x.unique_id() != loc.unique_id() for x in self.target_locators):
                self.target_locators.append(loc)
                self._refresh_locator_lists()
            self.tgt_field_list.setCurrentRow(self.tgt_field_list.count() - 1)

    def _auto_match_fields(self, silent: bool = False) -> None:
        if not self.source_locators or not self.target_locators:
            if not silent:
                QMessageBox.information(self, "提示", "暂无可匹配的字段，您可以点击“在表格里直接点选”手动选择。")
            return
        suggestions = suggest_mappings(self.source_locators, self.target_locators, threshold=0.65)
        existing_targets = {r.target_locator.unique_id() for r in self.mapping_rules}
        added = 0
        for src_loc, tgt_loc, _score in suggestions:
            if tgt_loc.unique_id() in existing_targets:
                continue
            self.mapping_rules.append(
                MappingRule(
                    source_locators=[src_loc],
                    target_locator=tgt_loc,
                    transforms=[TransformStep("strip", {})],
                )
            )
            existing_targets.add(tgt_loc.unique_id())
            added += 1
        self._refresh_mapping_table()
        self.match_status_lbl.setText(f"已自动配对 {len(self.mapping_rules)} 项，可继续手动微调")

    def _bind_selected_fields(self) -> None:
        s_item = self.src_field_list.currentItem()
        t_item = self.tgt_field_list.currentItem()
        if s_item is None or t_item is None:
            QMessageBox.information(self, "请选择要配对的项", "请先在左边点选一个源数据项，再在右边点选一个模板位置。")
            return
        src_loc: FieldLocator = s_item.data(Qt.UserRole)
        tgt_loc: FieldLocator = t_item.data(Qt.UserRole)

        for rule in self.mapping_rules:
            if rule.target_locator.unique_id() == tgt_loc.unique_id():
                rule.source_locators = [src_loc]
                self._refresh_mapping_table()
                return

        self.mapping_rules.append(
            MappingRule(
                source_locators=[src_loc],
                target_locator=tgt_loc,
                transforms=[TransformStep("strip", {})],
            )
        )
        self._refresh_mapping_table()
        self.match_status_lbl.setText(f"当前已配对 {len(self.mapping_rules)} 项")

    def _describe_transforms(self, rule: MappingRule) -> str:
        parts: list[str] = []
        if len(rule.source_locators) > 1:
            parts.append(f"多字段拼接")
        for st in rule.transforms:
            if st.type == "date_format":
                parts.append(f"日期格式")
            elif st.type == "regex_extract":
                parts.append("正则提取")
            elif st.type == "value_map":
                parts.append("值替换")
        if rule.default_value:
            parts.append(f"空值填“{rule.default_value}”")
        return "、".join(parts) or "直接填入"

    def _refresh_mapping_table(self) -> None:
        self.map_table.setRowCount(len(self.mapping_rules))
        for r, rule in enumerate(self.mapping_rules):
            src_txt = " + ".join(loc.label for loc in rule.source_locators)
            self.map_table.setItem(r, 0, QTableWidgetItem(src_txt))
            self.map_table.setItem(r, 1, QTableWidgetItem(self._format_locator_human(rule.target_locator)))
            self.map_table.setItem(r, 2, QTableWidgetItem(self._describe_transforms(rule)))
            self.map_table.setItem(r, 3, QTableWidgetItem("必填" if rule.required else "—"))

    def _edit_mapping_rule(self, row: int) -> None:
        if 0 <= row < len(self.mapping_rules):
            dlg = RuleConfigDialog(self.mapping_rules[row], self.source_locators, self)
            if dlg.exec():
                self._refresh_mapping_table()

    def _edit_selected_mapping_rule(self) -> None:
        row = self.map_table.currentRow()
        if row < 0:
            QMessageBox.information(self, "提示", "请先在下方列表选中一行。")
            return
        self._edit_mapping_rule(row)

    def _delete_selected_mapping(self) -> None:
        rows = sorted({idx.row() for idx in self.map_table.selectedIndexes()}, reverse=True)
        for r in rows:
            if 0 <= r < len(self.mapping_rules):
                self.mapping_rules.pop(r)
        self._refresh_mapping_table()

    def _clear_mappings(self) -> None:
        self.mapping_rules.clear()
        self._refresh_mapping_table()

    def _go_to_preview(self) -> None:
        if not self.mapping_rules:
            QMessageBox.information(self, "尚未配对字段", "请先点击“一键智能匹配”或手动配对至少一项字段。")
            return
        self._switch_step(2)

    # ------------------------------------------------------------------
    # 构建当前 Profile
    # ------------------------------------------------------------------
    def _resolve_direction(self) -> str:
        if self.src_doc_type == "excel" and self.tgt_doc_type == "word":
            return FlowDirection.EXCEL_TO_WORD.value
        if self.src_doc_type == "excel" and self.tgt_doc_type == "excel":
            return FlowDirection.EXCEL_TO_EXCEL.value
        if self.src_doc_type == "word" and self.tgt_doc_type == "excel":
            return FlowDirection.WORD_TO_EXCEL.value
        return FlowDirection.WORD_TO_WORD.value

    def _resolve_source_mode(self) -> str:
        chosen = self.src_mode_combo.currentData()
        if chosen == "excel_table":
            return "table"
        if chosen == "excel_form":
            return "form"
        if chosen == "word_form":
            return "form"
        if chosen == "word_table":
            return "table"
        return self._auto_detected_src_mode

    def _build_current_profile(self, name: str = "当前任务") -> MappingProfile:
        return MappingProfile(
            profile_name=name,
            direction=self._resolve_direction(),
            source_config=SourceConfig(
                doc_type=self.src_doc_type,
                mode=self._resolve_source_mode(),
                sheet_name=self.src_sheet_edit.text().strip(),
                header_rows=self._parse_header_rows(),
                data_start_row=self.src_data_start_spin.value(),
                skip_empty_rows=True,
                fill_merged_down=self.src_fill_merged_cb.isChecked(),
                word_table_index=self.word_tbl_spin.value() - 1,
            ),
            target_config=TargetConfig(
                doc_type=self.tgt_doc_type,
                mode="append_table" if self.rb_append.isChecked() else "one_per_record",
                sheet_name=self.tgt_sheet_edit.text().strip(),
                header_row=self.tgt_header_spin.value(),
                data_start_row=self.tgt_start_spin.value(),
                word_table_index=self.word_tbl_spin.value() - 1,
                filename_pattern=self.filename_pattern_edit.text().strip() or "{序号}_{主字段}",
                output_extension=self.ext_combo.currentData() or "",
                conflict_policy=self.conflict_combo.currentData() or "auto_suffix",
            ),
            mappings=list(self.mapping_rules),
        )

    # ------------------------------------------------------------------
    # 第 3 步：预览、样例与批量执行
    # ------------------------------------------------------------------
    def _refresh_preview(self) -> None:
        if not self.source_files or not self.mapping_rules:
            return
        try:
            profile = self._build_current_profile()
            rows, _warnings = self.runner.preview(self.source_files, profile, limit=20)
            headers = ["序号", "来源文件"] + [r.target_locator.label for r in self.mapping_rules]
            self.preview_table.clear()
            self.preview_table.setColumnCount(len(headers))
            self.preview_table.setHorizontalHeaderLabels(headers)
            self.preview_table.setRowCount(len(rows))

            issue_cnt = 0
            for r_idx, prow in enumerate(rows):
                issue_fields = {it.field_name: it.level for it in prow.issues}
                issue_cnt += len(prow.issues)
                self.preview_table.setItem(r_idx, 0, QTableWidgetItem(str(prow.record_index)))
                self.preview_table.setItem(r_idx, 1, QTableWidgetItem(prow.source_file))
                for c_idx, rule in enumerate(self.mapping_rules, start=2):
                    lbl = rule.target_locator.label
                    val = prow.target_values.get(lbl, "")
                    cell_item = QTableWidgetItem(val)
                    if lbl in issue_fields:
                        lvl = issue_fields[lbl]
                        cell_item.setBackground(QColor(COLOR_DANGER_BG if lvl == "error" else COLOR_WARNING_BG))
                    self.preview_table.setItem(r_idx, c_idx, cell_item)

            self.preview_table.resizeColumnsToContents()
            self.preview_summary_lbl.setText(
                f"已预览 {len(rows)} 条记录" + (f"（发现 {issue_cnt} 处缺失或格式提醒）" if issue_cnt else "（全部正常）")
            )
        except Exception as exc:
            QMessageBox.critical(self, "预览出错", str(exc))

    def _generate_single_sample(self) -> None:
        if not self.source_files or self.template_file is None or not self.mapping_rules:
            QMessageBox.information(self, "信息不完整", "请先完成文件选择和字段配对。")
            return
        try:
            sample_dir = self.temp_mgr.make_sub_dir("sample_")
            profile = self._build_current_profile("样例预览")
            report = self.runner.run_batch(
                self.source_files,
                self.template_file,
                sample_dir,
                profile,
                single_record_index=1,
            )
            if report.output_files:
                out_file = report.output_files[0]
                try:
                    os.startfile(out_file)
                except Exception:
                    QMessageBox.information(self, "样例已生成", f"样例路径：\n{out_file}")
            else:
                msg = report.issues[0].message if report.issues else "未生成文件"
                QMessageBox.warning(self, "样例生成失败", msg)
        except Exception as exc:
            QMessageBox.critical(self, "样例生成出错", str(exc))

    def _browse_output_dir(self) -> None:
        d = QFileDialog.getExistingDirectory(self, "选择输出文件夹")
        if d:
            self.out_dir_edit.setText(d)

    def _open_output_dir(self) -> None:
        out = self.out_dir_edit.text().strip()
        if out and Path(out).exists():
            os.startfile(out)
        else:
            QMessageBox.information(self, "提示", "输出文件夹还未生成，请先执行批量生成。")

    def _start_batch_run(self) -> None:
        out_dir = self.out_dir_edit.text().strip()
        if not self.source_files or self.template_file is None or not self.mapping_rules:
            QMessageBox.warning(self, "无法开始", "请先选择文件并完成字段配对。")
            return
        if not out_dir:
            QMessageBox.warning(self, "请选择保存位置", "请先选择输出文件夹。")
            return

        profile = self._build_current_profile()
        self.btn_run.setEnabled(False)
        self.btn_cancel.setEnabled(True)
        self.progress_bar.setValue(0)
        self.issue_table.setVisible(False)
        self.issue_table.setRowCount(0)
        self.report_summary_lbl.setText("正在批量生成，请稍候...")

        self.worker = BatchWorkerThread(
            self.runner,
            list(self.source_files),
            self.template_file,
            Path(out_dir),
            profile,
        )
        self.worker.progress.connect(self._on_worker_progress)
        self.worker.finished_report.connect(self._on_worker_finished)
        self.worker.failed_error.connect(self._on_worker_error)
        self.worker.start()

    def _cancel_batch_run(self) -> None:
        if self.worker is not None:
            self.worker.request_cancel()
            self.btn_cancel.setEnabled(False)
            self.report_summary_lbl.setText("正在安全停止...")

    def _on_worker_progress(self, current: int, total: int, message: str) -> None:
        pct = int(current * 100 / total) if total > 0 else 0
        self.progress_bar.setValue(pct)
        self.report_summary_lbl.setText(message)

    def _on_worker_finished(self, report: ExecutionReport) -> None:
        self.btn_run.setEnabled(True)
        self.btn_cancel.setEnabled(False)
        if not report.cancelled:
            self.progress_bar.setValue(100)

        title = "已停止" if report.cancelled else "生成完成"
        summary = (
            f"{title}：共 {report.total_records} 条，成功 {report.succeeded}，"
            f"跳过 {report.skipped}，失败 {report.failed}（输出 {len(report.output_files)} 个文件）"
        )
        self.report_summary_lbl.setText(summary)

        if report.issues:
            self.issue_table.setVisible(True)
            self.issue_table.setRowCount(len(report.issues))
            for r, item in enumerate(report.issues):
                self.issue_table.setItem(r, 0, QTableWidgetItem("错误" if item.level == "error" else "提醒"))
                self.issue_table.setItem(r, 1, QTableWidgetItem(str(item.record_index)))
                self.issue_table.setItem(r, 2, QTableWidgetItem(item.field_name))
                self.issue_table.setItem(r, 3, QTableWidgetItem(item.message))

        QMessageBox.information(self, title, summary)

    def _on_worker_error(self, err_msg: str) -> None:
        self.btn_run.setEnabled(True)
        self.btn_cancel.setEnabled(False)
        self.report_summary_lbl.setText(f"出错：{err_msg}")
        QMessageBox.critical(self, "批量生成出错", err_msg)

    # ------------------------------------------------------------------
    # 一键体验演示示例（3 秒上手）
    # ------------------------------------------------------------------
    def _load_demo_workspace(self) -> None:
        demo_dir = self.temp_mgr.make_sub_dir("demo_")
        xl_path = demo_dir / "示例_干部信息表.xlsx"
        wd_path = demo_dir / "示例_干部任免表模板.docx"

        # 生成虚构 Excel
        wb = Workbook()
        ws = wb.active
        ws.title = "干部台账"
        ws.append(["姓名", "性别", "出生年月", "单位", "职务", "入职日期"])
        ws.append(["张明（示例）", "男", "1985/03", "科技局", "副局长", dt.date(2018, 9, 1)])
        ws.append(["李华（示例）", "女", "1990/05", "财政局", "科长", dt.date(2020, 7, 15)])
        wb.save(str(xl_path))

        # 生成虚构 Word 模板（免改模板的邻格表格 + 标题占位符）
        doc = Document()
        p = doc.add_paragraph()
        r = p.add_run("干部任免审批表（示例） - {{姓名}}")
        r.bold = True
        r.font.size = Pt(15)

        tbl = doc.add_table(rows=3, cols=4)
        tbl.style = "Table Grid"
        tbl.rows[0].cells[0].text = "姓名"
        tbl.rows[0].cells[2].text = "性别"
        tbl.rows[1].cells[0].text = "出生年月"
        tbl.rows[1].cells[2].text = "单位"
        tbl.rows[2].cells[0].text = "职务"
        tbl.rows[2].cells[2].text = "参加工作时间"
        doc.save(str(wd_path))

        # 自动装载并解析、自动匹配
        self._clear_sources()
        self.mapping_rules.clear()
        self._add_source_paths([str(xl_path)])
        self._set_template_path(wd_path)
        self.out_dir_edit.setText(str(demo_dir / "演示输出结果"))
        self.filename_pattern_edit.setText("{姓名}_{单位}_任免表")
        self._inspect_documents_and_next()
        QMessageBox.information(
            self,
            "已加载演示示例",
            "已自动载入虚构的“干部信息表.xlsx”和“任免表模板.docx”，并完成了自动字段匹配。\n\n"
            "您可以直接点击右下角“下一步：预览效果”，体验样例查看与批量生成！",
        )

    # ------------------------------------------------------------------
    # 方案管理与安全清理
    # ------------------------------------------------------------------
    def _refresh_profile_combo(self) -> None:
        self.profile_combo.clear()
        self.profile_combo.addItem("选择已保存方案...", "")
        for name, path in self.profile_store.list_profiles():
            self.profile_combo.addItem(name, str(path))

    def _save_current_profile(self) -> None:
        if not self.mapping_rules:
            QMessageBox.information(self, "提示", "请先在第 2 步完成至少一项字段配对，再保存方案。")
            return
        name, ok = QInputDialog.getText(self, "保存方案", "给这套映射规则起个名字（仅存规则，不含涉密数据）：")
        if not ok or not name.strip():
            return
        saved = self.profile_store.save_profile(self._build_current_profile(name.strip()))
        self._refresh_profile_combo()
        idx = self.profile_combo.findData(str(saved))
        if idx >= 0:
            self.profile_combo.setCurrentIndex(idx)
        QMessageBox.information(self, "已保存", f"方案“{name.strip()}”已保存到本地，下次可直接加载复用。")

    def _load_selected_profile(self) -> None:
        p_str = self.profile_combo.currentData()
        if not p_str:
            return
        try:
            prof = self.profile_store.load_profile(Path(p_str))
            self.src_doc_type = prof.source_config.doc_type
            self.tgt_doc_type = prof.target_config.doc_type
            self.src_sheet_edit.setText(prof.source_config.sheet_name)
            self.src_header_edit.setText(",".join(str(x) for x in prof.source_config.header_rows))
            self.src_data_start_spin.setValue(prof.source_config.data_start_row)
            self.src_fill_merged_cb.setChecked(prof.source_config.fill_merged_down)
            self.word_tbl_spin.setValue(prof.source_config.word_table_index + 1)

            self.rb_append.setChecked(prof.target_config.mode == "append_table")
            self.rb_one_per.setChecked(prof.target_config.mode != "append_table")
            self.tgt_sheet_edit.setText(prof.target_config.sheet_name)
            self.tgt_header_spin.setValue(prof.target_config.header_row)
            self.tgt_start_spin.setValue(prof.target_config.data_start_row)
            self.filename_pattern_edit.setText(prof.target_config.filename_pattern)

            cp_idx = self.conflict_combo.findData(prof.target_config.conflict_policy)
            if cp_idx >= 0:
                self.conflict_combo.setCurrentIndex(cp_idx)
            ext_idx = self.ext_combo.findData(prof.target_config.output_extension)
            if ext_idx >= 0:
                self.ext_combo.setCurrentIndex(ext_idx)

            self.mapping_rules = list(prof.mappings)
            self._profile_loaded_flag = True
            self._auto_detected_src_mode = prof.source_config.mode
            for rule in self.mapping_rules:
                for sl in rule.source_locators:
                    if all(x.unique_id() != sl.unique_id() for x in self.source_locators):
                        self.source_locators.append(sl)
                tl = rule.target_locator
                if all(x.unique_id() != tl.unique_id() for x in self.target_locators):
                    self.target_locators.append(tl)
            self._refresh_locator_lists()
            self._refresh_mapping_table()
            self._update_detected_flow()
            QMessageBox.information(self, "方案已加载", f"已加载方案“{prof.profile_name}”（共 {len(self.mapping_rules)} 条字段规则）。")
        except Exception as exc:
            QMessageBox.critical(self, "加载失败", str(exc))

    def _clean_temp_files(self) -> None:
        self.temp_mgr.cleanup_all()
        QMessageBox.information(self, "清理完成", "所有本地临时文件已彻底清除。")

    def closeEvent(self, event) -> None:
        self.temp_mgr.cleanup_all()
        super().closeEvent(event)
