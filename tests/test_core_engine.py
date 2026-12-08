"""DocBridge 核心引擎端到端自动化测试（覆盖 4 大流向、复杂样式、非固定结构与安全脱敏）。"""

from __future__ import annotations

import datetime as dt
from pathlib import Path

import pytest
from docx import Document
from docx.shared import Pt
from openpyxl import Workbook, load_workbook

from docbridge.core.matcher import suggest_mappings
from docbridge.core.models import (
    FieldLocator,
    FlowDirection,
    LocatorKind,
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


def _create_sample_cadre_excel(path: Path) -> Path:
    """创建含多行合并表头与纵向合并单位列的虚构干部信息表。"""
    wb = Workbook()
    ws = wb.active
    ws.title = "干部台账"

    # 多行表头（第1行分组 + 第2行子列）
    ws.merge_cells("A1:C1")
    ws["A1"] = "基本信息"
    ws.merge_cells("D1:E1")
    ws["D1"] = "任职信息"
    ws["F1"] = "入职日期"

    ws["A2"] = "姓名"
    ws["B2"] = "性别"
    ws["C2"] = "出生年月"
    ws["D2"] = "单位"
    ws["E2"] = "职务"
    ws["F2"] = "入职日期"

    # 数据行（D3:D4 纵向合并，测试合并展开）
    ws.append(["张三", "男", "1985/03/12", "科技局", "副局长", dt.date(2018, 9, 1)])
    ws.append(["李四", "女", "1990.05", None, "科长", "2019-05-15"])
    ws.merge_cells("D3:D4")

    wb.save(str(path))
    return path


def _create_sample_word_template(path: Path) -> Path:
    """创建含跨 Run 占位符、页眉占位符、键值对网格表与自由坐标格的 Word 模板。"""
    doc = Document()

    # 页眉占位符
    header_p = doc.sections[0].header.paragraphs[0]
    header_p.text = "内部流转表 - 所属单位：{{单位}}"

    # 故意把占位符拆成多个 Run，测试跨 Run 保格式替换
    p = doc.add_paragraph()
    r1 = p.add_run("干部任免审批表 - {{")
    r1.bold = True
    r1.font.size = Pt(14)
    p.add_run("姓")
    p.add_run("名}}")

    # 4列键值对表格（第1行标签邻格填值，第2行用可视化点选坐标填值）
    tbl = doc.add_table(rows=3, cols=4)
    tbl.rows[0].cells[0].text = "性别"
    tbl.rows[0].cells[1].text = ""  # 邻格自动填充目标
    tbl.rows[0].cells[2].text = "出生日期"
    tbl.rows[0].cells[3].text = ""  # 邻格自动填充目标

    tbl.rows[1].cells[0].text = "现任职务"
    c_pos = tbl.rows[1].cells[1]
    run_pos = c_pos.paragraphs[0].add_run("")
    run_pos.font.size = Pt(12)
    tbl.rows[1].cells[2].text = "参加工作时间"
    tbl.rows[1].cells[3].text = ""  # 将使用指定坐标 (0, 1, 3) 写入

    tbl.rows[2].cells[0].text = "备注"
    tbl.rows[2].cells[1].text = ""

    doc.save(str(path))
    return path


def test_excel_to_word_one_per_record_and_style_preservation(tmp_path: Path):
    src_xl = _create_sample_cadre_excel(tmp_path / "cadres.xlsx")
    tpl_wd = _create_sample_word_template(tmp_path / "template.docx")
    out_dir = tmp_path / "out_e2w"

    temp_mgr = SecureTempManager(tmp_path / "tmp_work")
    audit = SanitizedAuditLogger(tmp_path / "logs")

    # 1. 验证结构探测
    xl_struct = inspect_excel(src_xl, header_rows=[1, 2])
    assert any(loc.header == "基本信息-姓名" for loc in xl_struct.suggested_locators)

    wd_struct = inspect_word(tpl_wd, temp_mgr)
    assert "姓名" in wd_struct.placeholders
    assert "单位" in wd_struct.placeholders
    assert len(wd_struct.grids) == 1

    # 2. 构建映射方案（混合：跨Run占位符 + 邻格自动填值 + 指定坐标 + 多字段拼接 + 日期格式）
    profile = MappingProfile(
        profile_name="干部表转任免表",
        direction=FlowDirection.EXCEL_TO_WORD.value,
        source_config=SourceConfig(
            doc_type="excel",
            mode="table",
            sheet_name="干部台账",
            header_rows=[1, 2],
            data_start_row=3,
            fill_merged_down=True,
        ),
        target_config=TargetConfig(
            doc_type="word",
            mode="one_per_record",
            filename_pattern="{姓名}_{单位}_任免表",
        ),
        mappings=[
            MappingRule(
                source_locators=[FieldLocator(kind=LocatorKind.EXCEL_COLUMN.value, label="基本信息-姓名", sheet="干部台账", header="基本信息-姓名")],
                target_locator=FieldLocator(kind=LocatorKind.WORD_PLACEHOLDER.value, label="姓名", key="姓名"),
                required=True,
            ),
            MappingRule(
                source_locators=[FieldLocator(kind=LocatorKind.EXCEL_COLUMN.value, label="任职信息-单位", sheet="干部台账", header="任职信息-单位")],
                target_locator=FieldLocator(kind=LocatorKind.WORD_PLACEHOLDER.value, label="单位", key="单位"),
            ),
            MappingRule(
                source_locators=[FieldLocator(kind=LocatorKind.EXCEL_COLUMN.value, label="基本信息-性别", sheet="干部台账", header="基本信息-性别")],
                target_locator=FieldLocator(kind=LocatorKind.WORD_TABLE_ADJACENT.value, label="性别", table_index=0, key="性别", direction="right"),
            ),
            MappingRule(
                source_locators=[FieldLocator(kind=LocatorKind.EXCEL_COLUMN.value, label="基本信息-出生年月", sheet="干部台账", header="基本信息-出生年月")],
                target_locator=FieldLocator(kind=LocatorKind.WORD_TABLE_ADJACENT.value, label="出生日期", table_index=0, key="出生日期", direction="right"),
                transforms=[TransformStep("date_format", {"output_format": "%Y年%-m月"})],
            ),
            MappingRule(
                source_locators=[
                    FieldLocator(kind=LocatorKind.EXCEL_COLUMN.value, label="任职信息-单位", sheet="干部台账", header="任职信息-单位"),
                    FieldLocator(kind=LocatorKind.EXCEL_COLUMN.value, label="任职信息-职务", sheet="干部台账", header="任职信息-职务"),
                ],
                target_locator=FieldLocator(kind=LocatorKind.WORD_TABLE_CELL.value, label="现任职务", table_index=0, row=1, col=1),
                concat_separator=" ",
            ),
            MappingRule(
                source_locators=[FieldLocator(kind=LocatorKind.EXCEL_COLUMN.value, label="入职日期", sheet="干部台账", header="入职日期")],
                target_locator=FieldLocator(kind=LocatorKind.WORD_TABLE_CELL.value, label="参加工作时间", table_index=0, row=1, col=3),
                transforms=[TransformStep("date_format", {"output_format": "%Y年%-m月%-d日"})],
            ),
        ],
    )

    runner = BatchRunner(temp_mgr, audit)
    preview_rows, warnings = runner.preview([src_xl], profile)
    assert len(preview_rows) == 2
    assert preview_rows[1].target_values["现任职务"] == "科技局 科长"  # 验证纵向合并单元格已自动展开

    report = runner.run_batch([src_xl], tpl_wd, out_dir, profile)
    assert report.succeeded == 2
    assert report.failed == 0
    assert len(report.output_files) == 2

    # 3. 检查生成文档内容与样式保留
    doc1 = Document(str(out_dir / "张三_科技局_任免表.docx"))
    assert "内部流转表 - 所属单位：科技局" in doc1.sections[0].header.paragraphs[0].text
    assert doc1.paragraphs[0].text == "干部任免审批表 - 张三"
    assert doc1.paragraphs[0].runs[0].bold is True
    assert doc1.paragraphs[0].runs[0].font.size == Pt(14)
    assert doc1.tables[0].rows[0].cells[1].text.strip() == "男"
    assert doc1.tables[0].rows[0].cells[3].text.strip() == "1985年3月"
    assert doc1.tables[0].rows[1].cells[1].text.strip() == "科技局 副局长"
    assert doc1.tables[0].rows[1].cells[3].text.strip() == "2018年9月1日"

    # 4. 检查脱敏日志绝不含人员敏感明文
    log_text = audit.log_file.read_text(encoding="utf-8")
    assert "张三" not in log_text
    assert "李四" not in log_text
    assert "cadres.xlsx" in log_text


def test_word_to_excel_batch_aggregation(tmp_path: Path):
    temp_mgr = SecureTempManager(tmp_path / "tmp_work")

    # 创建两份不同人员的结构化 Word 表单（含段落 + 表格）
    word_files: list[Path] = []
    for name, dept, title in [("王五", "财政局", "主任"), ("赵六", "教育局", "科员")]:
        d = Document()
        d.add_paragraph(f"所属单位：{dept}")
        t = d.add_table(rows=1, cols=4)
        t.rows[0].cells[0].text = "姓名"
        t.rows[0].cells[1].text = name
        t.rows[0].cells[2].text = "职务"
        t.rows[0].cells[3].text = title
        p = tmp_path / f"{name}_登记表.docx"
        d.save(str(p))
        word_files.append(p)

    # 创建目标 Excel 台账模板（含公式列，验证不破坏公式）
    tpl_xl = tmp_path / "summary_template.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "汇总"
    ws.append(["姓名", "部门", "职务", "标记公式"])
    ws.append(["", "", "", "=A2&B2"])
    wb.save(str(tpl_xl))

    profile = MappingProfile(
        profile_name="Word表单汇总到Excel",
        direction=FlowDirection.WORD_TO_EXCEL.value,
        source_config=SourceConfig(doc_type="word", mode="form"),
        target_config=TargetConfig(
            doc_type="excel",
            mode="append_table",
            sheet_name="汇总",
            header_row=1,
            data_start_row=2,
            filename_pattern="干部汇总结果",
        ),
        mappings=[
            MappingRule(
                source_locators=[FieldLocator(kind=LocatorKind.WORD_TABLE_ADJACENT.value, label="姓名", table_index=0, key="姓名")],
                target_locator=FieldLocator(kind=LocatorKind.EXCEL_COLUMN.value, label="姓名", sheet="汇总", header="姓名"),
            ),
            MappingRule(
                source_locators=[FieldLocator(kind=LocatorKind.WORD_PARAGRAPH.value, label="所属单位", paragraph_index=0, prefix="所属单位：")],
                target_locator=FieldLocator(kind=LocatorKind.EXCEL_COLUMN.value, label="部门", sheet="汇总", header="部门"),
            ),
            MappingRule(
                source_locators=[FieldLocator(kind=LocatorKind.WORD_TABLE_CELL.value, label="职务", table_index=0, row=0, col=3)],
                target_locator=FieldLocator(kind=LocatorKind.EXCEL_COLUMN.value, label="职务", sheet="汇总", header="职务"),
            ),
        ],
    )

    runner = BatchRunner(temp_mgr)
    report = runner.run_batch(word_files, tpl_xl, tmp_path / "out_w2e", profile)
    assert report.succeeded == 2
    out_wb = load_workbook(report.output_files[0], data_only=False)
    out_ws = out_wb["汇总"]
    assert out_ws["A2"].value == "王五"
    assert out_ws["B2"].value == "财政局"
    assert out_ws["C2"].value == "主任"
    assert out_ws["D2"].value == "=A2&B2"  # 公式列完好保留
    assert out_ws["A3"].value == "赵六"
    assert out_ws["B3"].value == "教育局"
    out_wb.close()


def test_excel_to_excel_and_word_to_word(tmp_path: Path):
    temp_mgr = SecureTempManager(tmp_path / "tmp_work")
    src_xl = _create_sample_cadre_excel(tmp_path / "src.xlsx")

    # 1. Excel -> Excel (1对多不规则单元格表单)
    tpl_xl = tmp_path / "single_card.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "卡片"
    ws["A1"] = "姓名"
    ws["A2"] = "职务"
    wb.save(str(tpl_xl))

    e2e_profile = MappingProfile(
        profile_name="E2E单人卡片",
        direction=FlowDirection.EXCEL_TO_EXCEL.value,
        source_config=SourceConfig(doc_type="excel", mode="table", sheet_name="干部台账", header_rows=[1, 2], data_start_row=3),
        target_config=TargetConfig(doc_type="excel", mode="one_per_record", sheet_name="卡片", filename_pattern="{姓名}_卡片"),
        mappings=[
            MappingRule(
                source_locators=[FieldLocator(kind=LocatorKind.EXCEL_COLUMN.value, label="基本信息-姓名", sheet="干部台账", header="基本信息-姓名")],
                target_locator=FieldLocator(kind=LocatorKind.EXCEL_CELL.value, label="姓名", sheet="卡片", coord="B1"),
            ),
            MappingRule(
                source_locators=[FieldLocator(kind=LocatorKind.EXCEL_COLUMN.value, label="任职信息-职务", sheet="干部台账", header="任职信息-职务")],
                target_locator=FieldLocator(kind=LocatorKind.EXCEL_CELL.value, label="职务", sheet="卡片", coord="B2"),
            ),
        ],
    )
    runner = BatchRunner(temp_mgr)
    rep = runner.run_batch([src_xl], tpl_xl, tmp_path / "out_e2e", e2e_profile)
    assert rep.succeeded == 2
    card1 = load_workbook(tmp_path / "out_e2e" / "张三_卡片.xlsx")
    assert card1["卡片"]["B1"].value == "张三"
    assert card1["卡片"]["B2"].value == "副局长"
    card1.close()

    # 测试防覆盖自动追加序号
    rep2 = runner.run_batch([src_xl], tpl_xl, tmp_path / "out_e2e", e2e_profile)
    assert rep2.succeeded == 2
    assert (tmp_path / "out_e2e" / "张三_卡片_1.xlsx").exists()

    # 2. Word -> Word（跨版式迁移）
    src_wd = tmp_path / "old_form.docx"
    d_old = Document()
    t_old = d_old.add_table(rows=1, cols=2)
    t_old.rows[0].cells[0].text = "干部姓名"
    t_old.rows[0].cells[1].text = "陈七"
    d_old.save(str(src_wd))

    tpl_wd = tmp_path / "new_form.docx"
    d_new = Document()
    d_new.add_paragraph("新版备案表：{{姓名}}")
    d_new.save(str(tpl_wd))

    w2w_profile = MappingProfile(
        profile_name="Word转Word",
        direction=FlowDirection.WORD_TO_WORD.value,
        source_config=SourceConfig(doc_type="word", mode="form"),
        target_config=TargetConfig(doc_type="word", mode="one_per_record", filename_pattern="{姓名}_新版"),
        mappings=[
            MappingRule(
                source_locators=[FieldLocator(kind=LocatorKind.WORD_TABLE_ADJACENT.value, label="干部姓名", table_index=0, key="干部姓名")],
                target_locator=FieldLocator(kind=LocatorKind.WORD_PLACEHOLDER.value, label="姓名", key="姓名"),
            )
        ],
    )
    rep3 = runner.run_batch([src_wd], tpl_wd, tmp_path / "out_w2w", w2w_profile)
    assert rep3.succeeded == 1
    out_doc = Document(str(tmp_path / "out_w2w" / "陈七_新版.docx"))
    assert out_doc.paragraphs[0].text == "新版备案表：陈七"


def test_matcher_and_profile_store(tmp_path: Path):
    src_locs = [
        FieldLocator(kind=LocatorKind.EXCEL_COLUMN.value, label="基本信息-干部姓名", header="基本信息-干部姓名"),
        FieldLocator(kind=LocatorKind.EXCEL_COLUMN.value, label="工作单位", header="工作单位"),
        FieldLocator(kind=LocatorKind.EXCEL_COLUMN.value, label="入职日期", header="入职日期"),
    ]
    tgt_locs = [
        FieldLocator(kind=LocatorKind.WORD_PLACEHOLDER.value, label="姓名", key="姓名"),
        FieldLocator(kind=LocatorKind.WORD_PLACEHOLDER.value, label="所在部门", key="所在部门"),
        FieldLocator(kind=LocatorKind.WORD_PLACEHOLDER.value, label="参加工作时间", key="参加工作时间"),
    ]
    matches = suggest_mappings(src_locs, tgt_locs)
    assert len(matches) == 3
    matched_map = {t.label: s.label for s, t, _ in matches}
    assert matched_map["姓名"] == "基本信息-干部姓名"
    assert matched_map["所在部门"] == "工作单位"
    assert matched_map["参加工作时间"] == "入职日期"

    # 测试方案保存与加载
    store = ProfileStore(tmp_path / "profiles")
    prof = MappingProfile(
        profile_name="测试方案",
        direction=FlowDirection.EXCEL_TO_WORD.value,
        source_config=SourceConfig(doc_type="excel"),
        target_config=TargetConfig(doc_type="word"),
        mappings=[MappingRule(source_locators=[src_locs[0]], target_locator=tgt_locs[0])],
    )
    saved = store.save_profile(prof)
    loaded = store.load_profile(saved)
    assert loaded.profile_name == "测试方案"
    assert len(loaded.mappings) == 1
    assert loaded.mappings[0].target_locator.key == "姓名"


def test_form_style_excel_to_word_student_registration(tmp_path: Path):
    """
    真实办公场景回归测试：
    源 Excel 为“单人表单型”（含全角空格、整行大标题、跨行意见正文），
    目标 Word 为“键值对网格 + 整行标题下方大段意见格 + 签字落款”，
    验证零手动配置、一键智能匹配、7 个字段全部精准填入。
    """
    temp_mgr = SecureTempManager(tmp_path / "tmp_student")

    # 1. 构建用户反馈结构的源 Excel 表单
    src_xl = tmp_path / "student_source.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "登记表"
    ws.append(["学　生　信　息　登　记　表", None, None, None])
    ws.merge_cells("A1:D1")
    ws.append(["姓　　名", "陈嘉宁", "出生日期", "2006-03-14"])
    ws.append(["在读学校", "广东技术师范大学", "入学日期", "2024-09-01"])
    ws.append(["在读高中", "广州市第七中学", "入团日期", "2021-05-04"])
    ws.append(["是否为特长生", "否", None, None])
    ws.append(["学　校　意　见", None, None, None])
    ws.merge_cells("A6:D6")
    ws.append(["该生在校期间表现良好，学习认真，作风踏实，无违纪记录，同意推荐。", None, None, None])
    ws.merge_cells("A7:D7")
    ws.append(["负责人签字（盖章）：", None, "年　　月　　日", None])
    ws.append(["班　主　任　意　见", None, None, None])
    ws.merge_cells("A9:D9")
    ws.append(["该生思想积极上进，尊敬师长，团结同学，班级工作认真负责，综合素质较好。", None, None, None])
    ws.merge_cells("A10:D10")
    ws.append(["班主任签字：", None, "年　　月　　日", None])
    ws.append(["说明：本表一人一份，基本信息由学生本人如实填写，意见栏由学校及班主任填写并盖章。", None, None, None])
    wb.save(str(src_xl))

    # 2. 构建用户反馈结构的目标 Word 模板
    tpl_wd = tmp_path / "student_template.docx"
    doc = Document()
    doc.add_paragraph("学　生　信　息　登　记　表")
    tbl = doc.add_table(rows=9, cols=4)
    tbl.rows[0].cells[0].text = "姓　　名"
    tbl.rows[0].cells[2].text = "出生日期"
    tbl.rows[1].cells[0].text = "入团日期"
    tbl.rows[1].cells[2].text = "在读高中"
    tbl.rows[2].cells[0].text = "是否为特长生"
    tbl.rows[2].cells[1].merge(tbl.rows[2].cells[3])
    tbl.rows[2].cells[1].text = "是　／　否"
    tbl.rows[3].cells[0].merge(tbl.rows[3].cells[3])
    tbl.rows[3].cells[0].text = "学　校　意　见"
    tbl.rows[4].cells[0].merge(tbl.rows[4].cells[3])
    tbl.rows[4].cells[0].text = ""
    tbl.rows[5].cells[0].merge(tbl.rows[5].cells[1])
    tbl.rows[5].cells[0].text = "负责人签字（盖章）："
    tbl.rows[5].cells[2].merge(tbl.rows[5].cells[3])
    tbl.rows[5].cells[2].text = "年　　月　　日"
    tbl.rows[6].cells[0].merge(tbl.rows[6].cells[3])
    tbl.rows[6].cells[0].text = "班　主　任　意　见"
    tbl.rows[7].cells[0].merge(tbl.rows[7].cells[3])
    tbl.rows[7].cells[0].text = ""
    tbl.rows[8].cells[0].merge(tbl.rows[8].cells[1])
    tbl.rows[8].cells[0].text = "班主任签字："
    tbl.rows[8].cells[2].merge(tbl.rows[8].cells[3])
    tbl.rows[8].cells[2].text = "年　　月　　日"
    doc.add_paragraph("说明：本表一人一份，基本信息由学生本人如实填写，“学校意见”“班主任意见”由学校及班主任填写并签章。")
    doc.save(str(tpl_wd))

    # 3. 自动探测 + 自动智能匹配（完全模拟用户不调任何高级参数的操作）
    xl_struct = inspect_excel(src_xl, force_mode="auto")
    assert "DETECTED_EXCEL_FORM" in xl_struct.warnings

    wd_struct = inspect_word(tpl_wd, temp_mgr, include_table_columns=False)
    wd_labels = [loc.label for loc in wd_struct.suggested_locators]
    assert wd_labels == ["姓名", "出生日期", "入团日期", "在读高中", "是否为特长生", "学校意见", "班主任意见"]

    suggestions = suggest_mappings(xl_struct.suggested_locators, wd_struct.suggested_locators, threshold=0.65)
    assert len(suggestions) == 7

    rules = [
        MappingRule(source_locators=[s], target_locator=t, transforms=[TransformStep("strip", {})])
        for s, t, _score in suggestions
    ]
    profile = MappingProfile(
        profile_name="学生登记表",
        direction=FlowDirection.EXCEL_TO_WORD.value,
        source_config=SourceConfig(doc_type="excel", mode="form"),
        target_config=TargetConfig(doc_type="word", mode="one_per_record", filename_pattern="{姓名}_登记表"),
        mappings=rules,
    )

    runner = BatchRunner(temp_mgr)
    out_dir = tmp_path / "out_student"
    report = runner.run_batch([src_xl], tpl_wd, out_dir, profile)
    assert report.succeeded == 1
    assert report.failed == 0

    out_doc = Document(str(out_dir / "陈嘉宁_登记表.docx"))
    out_tbl = out_doc.tables[0]
    assert out_tbl.rows[0].cells[1].text.strip() == "陈嘉宁"
    assert out_tbl.rows[0].cells[3].text.strip() == "2006-03-14"
    assert out_tbl.rows[1].cells[1].text.strip() == "2021-05-04"
    assert out_tbl.rows[1].cells[3].text.strip() == "广州市第七中学"
    assert out_tbl.rows[2].cells[1].text.strip() == "否"
    assert out_tbl.rows[4].cells[0].text.strip() == "该生在校期间表现良好，学习认真，作风踏实，无违纪记录，同意推荐。"
    assert out_tbl.rows[7].cells[0].text.strip() == "该生思想积极上进，尊敬师长，团结同学，班级工作认真负责，综合素质较好。"
    # 签字栏完好未破坏
    assert "负责人签字" in out_tbl.rows[5].cells[0].text
    assert "班主任签字" in out_tbl.rows[8].cells[0].text

