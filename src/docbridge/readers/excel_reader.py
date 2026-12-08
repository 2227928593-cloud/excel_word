"""Excel 通用结构探测器与读取器（支持 .xlsx/.xls，自动识别“多行台账表”与“单人表单型 Excel”）。"""

from __future__ import annotations

import datetime as dt
import re
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter, coordinate_to_tuple

from docbridge.core.models import (
    DocumentStructure,
    FieldLocator,
    LocatorKind,
    Record,
    RecordSet,
    SourceConfig,
    TableGridPreview,
)
from docbridge.core.transforms import stringify_raw


def _norm_label(text: str) -> str:
    """清理半角/全角空格与末尾冒号，用于表单标签识别。"""
    return re.sub(r"[\s\u3000]+", "", text).rstrip(":：")


def _is_plausible_label(text: str) -> bool:
    """判断某个单元格文字是否像表单字段标签（简短、非长句、非纯数字/日期/落款）。"""
    clean = _norm_label(text)
    if not (1 <= len(clean) <= 14):
        return False
    if any(ch in clean for ch in ("。", "，", "；", "！", "“", "”", "{", "}")):
        return False
    if clean in ("年月日", "是否", "是/否", "是／否"):
        return False
    if clean.startswith(("说明", "备注说明", "填表说明")):
        return False
    # 纯数字或日期不像标签
    if re.fullmatch(r"[\d\-/.年月日]+", clean):
        return False
    return True


def _load_xls_sheets(path: Path) -> dict[str, tuple[list[list[Any]], list[tuple[int, int, int, int]]]]:
    """使用 xlrd 纯 Python 读取旧版 .xls 的所有 Sheet 原始值矩阵与合并区域（0-based）。"""
    import xlrd  # type: ignore

    book = xlrd.open_workbook(str(path), formatting_info=False)
    try:
        book = xlrd.open_workbook(str(path), formatting_info=True)
    except Exception:
        pass

    sheets: dict[str, tuple[list[list[Any]], list[tuple[int, int, int, int]]]] = {}
    for sheet in book.sheets():
        matrix: list[list[Any]] = []
        for r in range(sheet.nrows):
            row_vals: list[Any] = []
            for c in range(sheet.ncols):
                cell = sheet.cell(r, c)
                val: Any = cell.value
                if cell.ctype == xlrd.XL_CELL_DATE:
                    try:
                        tup = xlrd.xldate_as_tuple(val, book.datemode)
                        val = dt.datetime(*tup)
                    except Exception:
                        pass
                row_vals.append(val)
            matrix.append(row_vals)

        merged: list[tuple[int, int, int, int]] = []
        for rlo, rhi, clo, chi in getattr(sheet, "merged_cells", []):
            merged.append((rlo, clo, rhi - 1, chi - 1))
        sheets[sheet.name] = (matrix, merged)
    return sheets


def _load_xlsx_sheets(path: Path) -> dict[str, tuple[list[list[Any]], list[tuple[int, int, int, int]]]]:
    """使用 openpyxl 读取 .xlsx 所有 Sheet 的原始值矩阵与合并区域（0-based）。"""
    wb = load_workbook(str(path), data_only=True)
    try:
        sheets: dict[str, tuple[list[list[Any]], list[tuple[int, int, int, int]]]] = {}
        for name in wb.sheetnames:
            ws = wb[name]
            max_r = ws.max_row or 0
            max_c = ws.max_column or 0
            matrix: list[list[Any]] = []
            for r in range(1, max_r + 1):
                row_vals = [ws.cell(r, c).value for c in range(1, max_c + 1)]
                matrix.append(row_vals)
            merged: list[tuple[int, int, int, int]] = []
            for rng in ws.merged_cells.ranges:
                merged.append((rng.min_row - 1, rng.min_col - 1, rng.max_row - 1, rng.max_col - 1))
            sheets[name] = (matrix, merged)
        return sheets
    finally:
        wb.close()


def load_excel_raw(path: Path) -> dict[str, tuple[list[list[Any]], list[tuple[int, int, int, int]]]]:
    p = Path(path)
    if p.suffix.lower() == ".xls":
        return _load_xls_sheets(p)
    return _load_xlsx_sheets(p)


def _expand_merged(
    matrix: list[list[Any]],
    merged_ranges: list[tuple[int, int, int, int]],
    *,
    fill_horizontal: bool = True,
    fill_vertical: bool = True,
) -> list[list[Any]]:
    """展开合并单元格的值到对应区域。"""
    out = [list(row) for row in matrix]
    nrows = len(out)
    for r1, c1, r2, c2 in merged_ranges:
        if r1 >= nrows or c1 >= len(out[r1]):
            continue
        val = out[r1][c1]
        for r in range(r1, min(r2 + 1, nrows)):
            for c in range(c1, min(c2 + 1, len(out[r]))):
                if r == r1 and c == c1:
                    continue
                if r == r1 and not fill_horizontal:
                    continue
                if r > r1 and not fill_vertical:
                    continue
                if out[r][c] is None or out[r][c] == "":
                    out[r][c] = val
    return out


def _get_merged_span(
    r: int,
    c: int,
    merged_ranges: list[tuple[int, int, int, int]],
) -> tuple[int, int, int, int]:
    """返回 (r, c) 所在合并区域的 (r1, c1, r2, c2)；未合并则返回 (r, c, r, c)。"""
    for r1, c1, r2, c2 in merged_ranges:
        if r1 <= r <= r2 and c1 <= c <= c2:
            return (r1, c1, r2, c2)
    return (r, c, r, c)


def is_form_style_excel(
    matrix: list[list[Any]],
    merged_ranges: list[tuple[int, int, int, int]],
) -> bool:
    """
    自动判断该 Excel 工作表是“单人表单型（键值对卡片表）”还是“多行台账列表型”。
    典型表单型特征：
    - 第 1 行只有一个非空标题格（或整行合并标题如“XX信息登记表”），后面紧跟 `标签 | 值 | 标签 | 值` 行；
    - 或者前几行里大量出现 `标签 | 值` 交替排列，而不是第一行全是列名、下面每列同类型数据。
    """
    if not matrix or len(matrix) < 2:
        return False

    non_empty_rows = [
        [stringify_raw(v).strip() for v in row]
        for row in matrix
        if any(stringify_raw(v).strip() != "" for v in row)
    ]
    if len(non_empty_rows) < 2:
        return False

    first_row = non_empty_rows[0]
    first_non_empty = [x for x in first_row if x]

    # 情况 A：第 1 行只有一个非空文本（大标题），且后续存在明显键值对交替行
    kv_row_hits = 0
    for r_idx in range(min(len(matrix), 15)):
        row = [stringify_raw(v).strip() for v in matrix[r_idx]]
        non_empty_cols = [(c, v) for c, v in enumerate(row) if v]
        # 典型 4 列表单行：col0=标签, col1=值, col2=标签, col3=值
        if len(non_empty_cols) >= 4:
            if _is_plausible_label(row[0]) and row[1] and _is_plausible_label(row[2]) and row[3]:
                # 排除第一行全是表头列名的情况（例如 姓名 | 性别 | 出生年月 | 单位）
                if not (_is_plausible_label(row[1]) and _is_plausible_label(row[3]) and r_idx <= 1):
                    kv_row_hits += 1
        elif len(non_empty_cols) == 2 and non_empty_cols[0][0] == 0 and non_empty_cols[1][0] == 1:
            if _is_plausible_label(row[0]) and row[1]:
                kv_row_hits += 1

    if len(first_non_empty) == 1 and kv_row_hits >= 2:
        return True
    if kv_row_hits >= 3:
        return True
    return False


def detect_excel_form_locators(
    sheet_name: str,
    matrix: list[list[Any]],
    merged_ranges: list[tuple[int, int, int, int]],
) -> list[FieldLocator]:
    """
    从“单人表单型 Excel”中自动探测所有字段及其值单元格坐标：
    1. 横向键值对：`标签格 -> 右侧值格`（如 `姓名 | 陈嘉宁 | 出生日期 | 2006-03-14`）
    2. 整行标题 + 下方内容格：如 `学校意见` 独占一行 -> 下方 `A7` 为意见正文。
    """
    locators: list[FieldLocator] = []
    seen_labels: set[str] = set()
    nrows = len(matrix)
    ncols = max((len(r) for r in matrix), default=0)

    for r in range(nrows):
        row = matrix[r]
        non_empty = [(c, stringify_raw(row[c]).strip()) for c in range(len(row)) if stringify_raw(row[c]).strip()]
        if not non_empty:
            continue

        # 跳过第一行整表大标题（如“学生信息登记表”）
        if r == 0 and len(non_empty) == 1:
            continue

        # 模式 1：独占一行的分节标题（如“学校意见”、“班主任意见”） -> 取正下方格
        if len(non_empty) == 1:
            c0, txt0 = non_empty[0]
            if _is_plausible_label(txt0) and r + 1 < nrows:
                next_row = matrix[r + 1]
                next_non_empty = [
                    (cc, stringify_raw(next_row[cc]).strip())
                    for cc in range(len(next_row))
                    if stringify_raw(next_row[cc]).strip()
                ]
                # 下一行只有 1 个内容格（通常是大段意见正文），或者下一行全空（空白模板）
                if len(next_non_empty) <= 1:
                    val_col = next_non_empty[0][0] if next_non_empty else c0
                    val_text = next_non_empty[0][1] if next_non_empty else ""
                    # 确保下一行不是另一个签字栏/标题栏
                    if not val_text.endswith(("：", ":")) and "签字" not in val_text:
                        clean = _norm_label(txt0)
                        if clean not in seen_labels:
                            seen_labels.add(clean)
                            coord = f"{get_column_letter(val_col + 1)}{r + 2}"
                            locators.append(
                                FieldLocator(
                                    kind=LocatorKind.EXCEL_CELL.value,
                                    label=clean,
                                    sheet=sheet_name,
                                    coord=coord,
                                )
                            )
                        continue

        # 模式 2：同行横向键值对（标签格 -> 右侧第一个非同一合并块的值格）
        c = 0
        while c < len(row):
            raw_txt = stringify_raw(row[c]).strip()
            _r1, _c1, _r2, c2 = _get_merged_span(r, c, merged_ranges)
            if raw_txt and _is_plausible_label(raw_txt) and "签字" not in raw_txt:
                next_c = c2 + 1
                if next_c < ncols:
                    clean = _norm_label(raw_txt)
                    if clean not in seen_labels:
                        seen_labels.add(clean)
                        coord = f"{get_column_letter(next_c + 1)}{r + 1}"
                        locators.append(
                            FieldLocator(
                                kind=LocatorKind.EXCEL_CELL.value,
                                label=clean,
                                sheet=sheet_name,
                                coord=coord,
                            )
                        )
                    # 跳过值格及其合并范围
                    _vr1, _vc1, _vr2, vc2 = _get_merged_span(r, next_c, merged_ranges)
                    c = vc2 + 1
                    continue
            c = c2 + 1

    return locators


def build_headers(
    expanded_matrix: list[list[Any]],
    header_rows_1based: list[int],
) -> list[tuple[int, str]]:
    """根据指定的一行或多行表头，合成每列的唯一表头名，返回 [(col_idx_0based, header_name), ...]。"""
    if not expanded_matrix:
        return []
    ncols = max((len(r) for r in expanded_matrix), default=0)
    headers: list[tuple[int, str]] = []
    seen: dict[str, int] = {}

    for c in range(ncols):
        parts: list[str] = []
        for hr in header_rows_1based:
            r_idx = hr - 1
            if 0 <= r_idx < len(expanded_matrix) and c < len(expanded_matrix[r_idx]):
                text = _norm_label(stringify_raw(expanded_matrix[r_idx][c]))
                if text and (not parts or parts[-1] != text):
                    parts.append(text)
        name = "-".join(parts) if parts else f"列{get_column_letter(c + 1)}"
        if name in seen:
            seen[name] += 1
            name = f"{name}_{seen[name]}"
        else:
            seen[name] = 1
        headers.append((c, name))
    return headers


def inspect_excel(
    path: Path,
    *,
    header_rows: list[int] | None = None,
    force_mode: str = "auto",  # auto | table | form
    preview_max_rows: int = 80,
    preview_max_cols: int = 40,
) -> DocumentStructure:
    """
    探测 Excel 文件的全部 Sheet 网格结构与候选字段。
    当 force_mode="auto" 时，自动识别是“多行台账表”还是“单人表单型 Excel”。
    """
    p = Path(path)
    sheets = load_excel_raw(p)
    grids: list[TableGridPreview] = []
    suggested: list[FieldLocator] = []
    warnings: list[str] = []
    h_rows = header_rows or [1]

    for idx, (sheet_name, (matrix, merged)) in enumerate(sheets.items()):
        expanded = _expand_merged(matrix, merged, fill_horizontal=True, fill_vertical=True)
        vis_rows = min(len(matrix), preview_max_rows)
        vis_cols = min(max((len(r) for r in matrix[:vis_rows]), default=0), preview_max_cols)

        cells: list[list[str]] = []
        for r in range(vis_rows):
            row_str: list[str] = []
            for c in range(vis_cols):
                val = matrix[r][c] if c < len(matrix[r]) else None
                row_str.append(stringify_raw(val))
            cells.append(row_str)

        grids.append(
            TableGridPreview(
                name=sheet_name,
                index=idx,
                rows=vis_rows,
                cols=vis_cols,
                cells=cells,
                merged_ranges=merged,
            )
        )

        if idx == 0:
            detected_form = (
                force_mode == "form"
                or (force_mode == "auto" and is_form_style_excel(matrix, merged))
            )
            if detected_form:
                suggested = detect_excel_form_locators(sheet_name, matrix, merged)
                warnings.append("DETECTED_EXCEL_FORM")
            else:
                col_headers = build_headers(expanded, h_rows)
                for _c_idx, h_name in col_headers:
                    suggested.append(
                        FieldLocator(
                            kind=LocatorKind.EXCEL_COLUMN.value,
                            label=h_name,
                            sheet=sheet_name,
                            header=h_name,
                        )
                    )

    return DocumentStructure(
        file_path=str(p),
        doc_type="excel",
        grids=grids,
        suggested_locators=suggested,
        warnings=warnings,
    )


def read_excel_records(
    paths: list[Path],
    config: SourceConfig,
    locators: list[FieldLocator] | None = None,
) -> RecordSet:
    """
    读取一个或多个 Excel 文件，输出统一 RecordSet。
    - table 模式：按表头列逐行读取，每行是一条 Record。
    - form 模式：把每个 Excel 文件当作一份自由表单，按指定单元格坐标提取，每个文件是一条 Record。
    """
    record_set = RecordSet()
    rec_counter = 0

    for file_path in paths:
        p = Path(file_path)
        sheets = load_excel_raw(p)
        if not sheets:
            record_set.warnings.append(f"{p.name}: 未发现任何工作表")
            continue

        sheet_name = config.sheet_name if config.sheet_name in sheets else next(iter(sheets.keys()))
        matrix, merged = sheets[sheet_name]

        if config.mode == "form":
            rec_counter += 1
            rec = Record(index=rec_counter, source_file=str(p))
            for loc in (locators or []):
                if loc.kind != LocatorKind.EXCEL_CELL.value:
                    continue
                target_sheet = loc.sheet if loc.sheet in sheets else sheet_name
                t_mat, t_merged = sheets[target_sheet]
                t_exp = _expand_merged(t_mat, t_merged, fill_horizontal=True, fill_vertical=True)
                try:
                    r_1, c_1 = coordinate_to_tuple(loc.coord)
                    val = t_exp[r_1 - 1][c_1 - 1] if (r_1 - 1 < len(t_exp) and c_1 - 1 < len(t_exp[r_1 - 1])) else ""
                except Exception:
                    val = ""
                rec.values[loc.unique_id()] = val
                rec.raw_by_label[loc.label] = val
            record_set.records.append(rec)
            continue

        # table 模式：展开表头合并，并根据配置决定数据区是否纵向填充合并单元格
        header_expanded = _expand_merged(matrix, merged, fill_horizontal=True, fill_vertical=True)
        data_expanded = _expand_merged(
            matrix,
            merged,
            fill_horizontal=True,
            fill_vertical=config.fill_merged_down,
        )
        col_headers = build_headers(header_expanded, config.header_rows or [1])
        header_to_col = {h_name: c_idx for c_idx, h_name in col_headers}

        if not record_set.detected_locators:
            record_set.detected_locators = [
                FieldLocator(
                    kind=LocatorKind.EXCEL_COLUMN.value,
                    label=h_name,
                    sheet=sheet_name,
                    header=h_name,
                )
                for _c_idx, h_name in col_headers
            ]

        start_idx = max(0, (config.data_start_row or 2) - 1)
        for r_idx in range(start_idx, len(data_expanded)):
            row = data_expanded[r_idx]
            if config.skip_empty_rows and all(stringify_raw(v).strip() == "" for v in row):
                continue

            rec_counter += 1
            rec = Record(index=rec_counter, source_file=str(p))

            for c_idx, h_name in col_headers:
                val = row[c_idx] if c_idx < len(row) else ""
                col_loc = FieldLocator(
                    kind=LocatorKind.EXCEL_COLUMN.value,
                    label=h_name,
                    sheet=sheet_name,
                    header=h_name,
                )
                rec.values[col_loc.unique_id()] = val
                rec.raw_by_label[h_name] = val

            for loc in (locators or []):
                if loc.kind == LocatorKind.EXCEL_CELL.value:
                    target_sheet = loc.sheet if loc.sheet in sheets else sheet_name
                    t_mat, t_merged = sheets[target_sheet]
                    t_exp = _expand_merged(t_mat, t_merged, fill_horizontal=True, fill_vertical=True)
                    try:
                        r_1, c_1 = coordinate_to_tuple(loc.coord)
                        val = t_exp[r_1 - 1][c_1 - 1] if (r_1 - 1 < len(t_exp) and c_1 - 1 < len(t_exp[r_1 - 1])) else ""
                    except Exception:
                        val = ""
                    rec.values[loc.unique_id()] = val
                    rec.raw_by_label[loc.label] = val
                elif loc.kind == LocatorKind.EXCEL_COLUMN.value and loc.header in header_to_col:
                    c_idx = header_to_col[loc.header]
                    val = row[c_idx] if c_idx < len(row) else ""
                    rec.values[loc.unique_id()] = val

            record_set.records.append(rec)

    return record_set
