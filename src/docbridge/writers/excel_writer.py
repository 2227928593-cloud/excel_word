"""高保真 Excel 模板写入器（支持台账按列追加保留样式与公式、以及任意坐标 1对多自由表单）。"""

from __future__ import annotations

from copy import copy
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import coordinate_to_tuple

from docbridge.converters.legacy_converter import convert_excel_via_com, ensure_modern_xlsx
from docbridge.core.models import FieldLocator, LocatorKind, TargetConfig
from docbridge.core.transforms import stringify_raw
from docbridge.security.audit import SecureTempManager


def _copy_cell_style(src_cell, dst_cell) -> None:
    if src_cell.has_style:
        dst_cell.font = copy(src_cell.font)
        dst_cell.fill = copy(src_cell.fill)
        dst_cell.border = copy(src_cell.border)
        dst_cell.alignment = copy(src_cell.alignment)
        dst_cell.number_format = src_cell.number_format


def _save_excel_output(wb, output_path: Path, temp_mgr: SecureTempManager) -> Path:
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    if out.suffix.lower() == ".xls":
        sub = temp_mgr.make_sub_dir("xlsx2xls_")
        try:
            tmp_xlsx = sub / f"{out.stem}.xlsx"
            wb.save(str(tmp_xlsx))
            convert_excel_via_com(tmp_xlsx, out, to_legacy_xls=True)
        finally:
            temp_mgr.cleanup_dir(sub)
        return out
    wb.save(str(out))
    return out


def _resolve_top_left_if_merged(ws, row: int, col: int) -> tuple[int, int]:
    """若目标坐标落入合并单元格，则自动修正为其左上角主单元格，防止 openpyxl 报只读错误。"""
    for rng in ws.merged_cells.ranges:
        if rng.min_row <= row <= rng.max_row and rng.min_col <= col <= rng.max_col:
            return rng.min_row, rng.min_col
    return row, col


def fill_excel_single_form(
    template_path: Path,
    output_path: Path,
    field_values: list[tuple[FieldLocator, str]],
    config: TargetConfig,
    temp_mgr: SecureTempManager,
) -> Path:
    """1 对多模式：按指定单元格坐标或占位符填充单份 Excel 表单模板。"""
    with ensure_modern_xlsx(template_path, temp_mgr) as modern_tpl:
        wb = load_workbook(str(modern_tpl))
        try:
            default_sheet = config.sheet_name if config.sheet_name in wb.sheetnames else wb.sheetnames[0]
            for loc, val in field_values:
                s_name = loc.sheet if loc.sheet in wb.sheetnames else default_sheet
                ws = wb[s_name]
                if loc.kind == LocatorKind.EXCEL_CELL.value and loc.coord:
                    r, c = coordinate_to_tuple(loc.coord)
                    r, c = _resolve_top_left_if_merged(ws, r, c)
                    ws.cell(r, c).value = val
                elif loc.kind == LocatorKind.WORD_PLACEHOLDER.value:
                    key = loc.key or loc.label
                    for row_cells in ws.iter_rows():
                        for cell in row_cells:
                            if isinstance(cell.value, str):
                                for token in (f"{{{{{key}}}}}", f"{{{key}}}"):
                                    if token in cell.value:
                                        cell.value = cell.value.replace(token, val)
            return _save_excel_output(wb, output_path, temp_mgr)
        finally:
            wb.close()


def append_rows_to_excel_template(
    template_path: Path,
    output_path: Path,
    records_field_values: list[list[tuple[FieldLocator, str]]],
    config: TargetConfig,
    temp_mgr: SecureTempManager,
) -> Path:
    """
    多对 1 模式：将多条记录按表头列追加写入目标 Excel 模板。
    - 保留模板表头样式、列宽、数据行样式。
    - 若某列原本包含 Excel 公式（以 '=' 开头），自动保留不覆盖。
    """
    with ensure_modern_xlsx(template_path, temp_mgr) as modern_tpl:
        wb = load_workbook(str(modern_tpl))
        try:
            s_name = config.sheet_name if config.sheet_name in wb.sheetnames else wb.sheetnames[0]
            ws = wb[s_name]

            header_row = max(1, config.header_row or 1)
            start_row = max(header_row + 1, config.data_start_row or (header_row + 1))

            # 构建表头名 -> 列号映射（1-based）
            header_to_col: dict[str, int] = {}
            max_c = ws.max_column or 0
            for c in range(1, max_c + 1):
                h_text = stringify_raw(ws.cell(header_row, c).value).strip()
                if h_text:
                    header_to_col[h_text] = c

            style_ref_row = start_row

            for idx, field_values in enumerate(records_field_values):
                cur_row = start_row + idx

                # 复制参考数据行样式（保留边框/字体/对齐）
                if idx > 0 and max_c > 0:
                    for c in range(1, max_c + 1):
                        _copy_cell_style(ws.cell(style_ref_row, c), ws.cell(cur_row, c))

                for loc, val in field_values:
                    target_col: int | None = None
                    if loc.kind == LocatorKind.EXCEL_COLUMN.value:
                        target_col = header_to_col.get(loc.header) or header_to_col.get(loc.label)
                    elif loc.kind == LocatorKind.EXCEL_CELL.value and loc.coord:
                        _r, c_num = coordinate_to_tuple(loc.coord)
                        target_col = c_num
                    else:
                        target_col = header_to_col.get(loc.label)

                    if target_col is None:
                        continue

                    cell = ws.cell(cur_row, target_col)
                    # 若当前单元格已有公式，避免破坏公式
                    if isinstance(cell.value, str) and cell.value.startswith("="):
                        continue
                    cell.value = val

            return _save_excel_output(wb, output_path, temp_mgr)
        finally:
            wb.close()
