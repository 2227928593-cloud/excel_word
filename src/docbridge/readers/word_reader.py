"""Word 通用结构探测器与读取器（支持 .docx/.doc、全角空格清理、横向右侧格与整行标题下方格）。"""

from __future__ import annotations

import re
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn

from docbridge.converters.legacy_converter import ensure_modern_docx
from docbridge.core.models import (
    DocumentStructure,
    FieldLocator,
    LocatorKind,
    Record,
    RecordSet,
    SourceConfig,
    TableGridPreview,
)
from docbridge.security.audit import SecureTempManager

_PLACEHOLDER_RE = re.compile(r"\{\{\s*([^{}]+?)\s*\}\}|\{\s*([^{}\s][^{}]*?)\s*\}")
_PARA_KV_RE = re.compile(r"^([^:：\n]{1,24})\s*[:：]\s*(.*)$")


def _clean_cell_text(text: str) -> str:
    return text.replace("\r", "").strip()


def _norm_label(text: str) -> str:
    """清理半角/全角空格、换行及末尾冒号。"""
    return re.sub(r"[\s\u3000]+", "", text).rstrip(":：")


def _is_plausible_word_label(text: str) -> bool:
    clean = _norm_label(text)
    if not (1 <= len(clean) <= 16):
        return False
    if any(ch in clean for ch in ("。", "，", "；", "！", "“", "”", "{", "}")):
        return False
    if clean in ("年月日", "是否", "是/否", "是／否"):
        return False
    if "签字" in clean or "盖章" in clean or clean.startswith(("说明", "填表说明", "备注说明")):
        return False
    if re.fullmatch(r"[\d\-/.年月日]+", clean):
        return False
    return True


def _extract_table_matrix(table) -> tuple[list[list[str]], list[tuple[int, int, int, int]]]:
    """提取 Word 表格矩阵并识别合并单元格范围（0-based）。"""
    rows = len(table.rows)
    cols = len(table.columns)
    cells: list[list[str]] = []
    tc_positions: dict[int, list[tuple[int, int]]] = {}

    for r in range(rows):
        row_texts: list[str] = []
        row_cells = table.rows[r].cells
        for c in range(cols):
            cell = row_cells[c]
            tc_id = id(cell._tc)
            tc_positions.setdefault(tc_id, []).append((r, c))
            row_texts.append(_clean_cell_text(cell.text))
        cells.append(row_texts)

    merged: list[tuple[int, int, int, int]] = []
    for coords in tc_positions.values():
        if len(coords) > 1:
            rs = [x[0] for x in coords]
            cs = [x[1] for x in coords]
            merged.append((min(rs), min(cs), max(rs), max(cs)))
    return cells, merged


def _find_placeholders_in_text(text: str) -> list[str]:
    found: list[str] = []
    for m in _PLACEHOLDER_RE.finditer(text):
        key = (m.group(1) or m.group(2) or "").strip()
        if key and key not in found:
            found.append(key)
    return found


def _extract_bookmarks(doc: Document) -> list[str]:
    names: list[str] = []
    for elem in doc.element.iter(qn("w:bookmarkStart")):
        name = elem.get(qn("w:name"))
        if name and not name.startswith("_") and name not in names:
            names.append(name)
    return names


def _detect_adjacent_label_candidates(
    table_index: int,
    table,
) -> list[FieldLocator]:
    """
    智能探测 Word 表单中的待填/取值格：
    1. 整行合并的分节标题（如“学校意见”、“班主任意见”） -> 定位其正下方格（direction="down"）。
    2. 横向键值对标签（如“姓名”、“出生日期”、“是否为特长生”） -> 定位其右侧格（direction="right"）。
    """
    locators: list[FieldLocator] = []
    seen_labels: set[str] = set()
    rows = len(table.rows)
    cols = len(table.columns)

    for r in range(rows):
        row_cells = table.rows[r].cells
        # 检查该行是否由单个横向合并单元格占满整行（例如“学校意见” colspan=4）
        unique_tcs_in_row = {id(row_cells[c]._tc) for c in range(cols)}
        if len(unique_tcs_in_row) == 1 and cols >= 1:
            raw_txt = _clean_cell_text(row_cells[0].text)
            if _is_plausible_word_label(raw_txt) and r + 1 < rows:
                next_row_cells = table.rows[r + 1].cells
                # 确认下一行是不同的单元格，且不是签字/落款行
                if next_row_cells[0]._tc is not row_cells[0]._tc:
                    next_txt = _clean_cell_text(next_row_cells[0].text)
                    if "签字" not in next_txt and "年月日" not in _norm_label(next_txt):
                        clean = _norm_label(raw_txt)
                        if clean not in seen_labels:
                            seen_labels.add(clean)
                            locators.append(
                                FieldLocator(
                                    kind=LocatorKind.WORD_TABLE_ADJACENT.value,
                                    label=clean,
                                    table_index=table_index,
                                    key=clean,
                                    row=r + 1,
                                    col=0,
                                    direction="down",
                                )
                            )
            continue

        # 横向扫描标签格 -> 右侧第一个不同 _tc 的单元格
        c = 0
        while c < cols:
            cur_tc = row_cells[c]._tc
            raw_txt = _clean_cell_text(row_cells[c].text)

            # 找到当前合并单元格的右边界
            next_c = c + 1
            while next_c < cols and row_cells[next_c]._tc is cur_tc:
                next_c += 1

            if _is_plausible_word_label(raw_txt) and next_c < cols:
                clean = _norm_label(raw_txt)
                if clean not in seen_labels:
                    seen_labels.add(clean)
                    locators.append(
                        FieldLocator(
                            kind=LocatorKind.WORD_TABLE_ADJACENT.value,
                            label=clean,
                            table_index=table_index,
                            key=clean,
                            row=r,
                            col=next_c,
                            direction="right",
                        )
                    )
                # 跳过右侧值单元格及其合并列
                val_tc = row_cells[next_c]._tc
                after_val = next_c + 1
                while after_val < cols and row_cells[after_val]._tc is val_tc:
                    after_val += 1
                c = after_val
                continue

            c = next_c

    return locators


def _find_adjacent_cell_coord(
    table,
    label_key: str,
    direction: str = "right",
) -> tuple[int, int] | None:
    """在 Word 表格中根据标签文本（忽略全角/半角空格与冒号）定位其右侧或下方第一个不同 _tc 的单元格坐标。"""
    norm_key = _norm_label(label_key)
    rows = len(table.rows)
    cols = len(table.columns)

    for r in range(rows):
        row_cells = table.rows[r].cells
        for c in range(cols):
            cell_text = _norm_label(row_cells[c].text)
            if cell_text == norm_key:
                cur_tc = row_cells[c]._tc
                if direction == "down":
                    for rr in range(r + 1, rows):
                        if table.rows[rr].cells[c]._tc is not cur_tc:
                            return (rr, c)
                else:
                    for cc in range(c + 1, cols):
                        if row_cells[cc]._tc is not cur_tc:
                            return (r, cc)
    return None


def inspect_word(
    path: Path,
    temp_mgr: SecureTempManager,
    *,
    include_table_columns: bool = False,
) -> DocumentStructure:
    """
    完整探测任意 Word 文档的表格、占位符、书签、段落与候选字段。
    - include_table_columns=False（默认，适合单人表单模板）：不把键值对表首行重复当成清单列。
    - include_table_columns=True（适合多对1清单表汇总）：额外探测表格第 1 行的清单列名。
    """
    p = Path(path)
    with ensure_modern_docx(p, temp_mgr) as docx_path:
        doc = Document(str(docx_path))

        grids: list[TableGridPreview] = []
        placeholders: list[str] = []
        paragraphs: list[tuple[int, str]] = []
        suggested: list[FieldLocator] = []
        seen_uid: set[str] = set()

        def _add_suggested(loc: FieldLocator) -> None:
            uid = loc.unique_id()
            if uid not in seen_uid:
                seen_uid.add(uid)
                suggested.append(loc)

        # 1. 正文段落与占位符
        for idx, para in enumerate(doc.paragraphs):
            txt = para.text.strip()
            if txt:
                paragraphs.append((idx, txt))
                for ph in _find_placeholders_in_text(txt):
                    if ph not in placeholders:
                        placeholders.append(ph)
                        _add_suggested(
                            FieldLocator(
                                kind=LocatorKind.WORD_PLACEHOLDER.value,
                                label=ph,
                                key=ph,
                            )
                        )
                m = _PARA_KV_RE.match(txt)
                if m and "{{" not in txt and "{" not in txt:
                    k = _norm_label(m.group(1))
                    if _is_plausible_word_label(k):
                        _add_suggested(
                            FieldLocator(
                                kind=LocatorKind.WORD_PARAGRAPH.value,
                                label=k,
                                paragraph_index=idx,
                                prefix=f"{m.group(1).strip()}：",
                            )
                        )

        # 2. 页眉页脚占位符
        for section in doc.sections:
            for hf in (section.header, section.footer):
                for para in hf.paragraphs:
                    for ph in _find_placeholders_in_text(para.text):
                        if ph not in placeholders:
                            placeholders.append(ph)
                            _add_suggested(
                                FieldLocator(
                                    kind=LocatorKind.WORD_PLACEHOLDER.value,
                                    label=ph,
                                    key=ph,
                                )
                            )
                for tbl in hf.tables:
                    for row in tbl.rows:
                        for cell in row.cells:
                            for ph in _find_placeholders_in_text(cell.text):
                                if ph not in placeholders:
                                    placeholders.append(ph)
                                    _add_suggested(
                                        FieldLocator(
                                            kind=LocatorKind.WORD_PLACEHOLDER.value,
                                            label=ph,
                                            key=ph,
                                        )
                                    )

        # 3. 书签
        bookmarks = _extract_bookmarks(doc)
        for bm in bookmarks:
            _add_suggested(
                FieldLocator(
                    kind=LocatorKind.WORD_BOOKMARK.value,
                    label=bm,
                    bookmark=bm,
                )
            )

        # 4. 全部表格网格与候选字段
        for t_idx, table in enumerate(doc.tables):
            cells, merged = _extract_table_matrix(table)
            grids.append(
                TableGridPreview(
                    name=f"表格 {t_idx + 1} ({len(cells)}行×{len(cells[0]) if cells else 0}列)",
                    index=t_idx,
                    rows=len(cells),
                    cols=len(cells[0]) if cells else 0,
                    cells=cells,
                    merged_ranges=merged,
                )
            )
            # 表格内占位符
            for r in range(len(cells)):
                for c in range(len(cells[r])):
                    for ph in _find_placeholders_in_text(cells[r][c]):
                        if ph not in placeholders:
                            placeholders.append(ph)
                            _add_suggested(
                                FieldLocator(
                                    kind=LocatorKind.WORD_PLACEHOLDER.value,
                                    label=ph,
                                    key=ph,
                                )
                            )

            # 自动探测邻格标签候选（含横向右侧格 + 整行标题下方格）
            for adj_loc in _detect_adjacent_label_candidates(t_idx, table):
                _add_suggested(adj_loc)

            # 仅在清单表模式下探测第 1 行表头列
            if include_table_columns and len(cells) >= 2 and len(cells[0]) >= 2:
                for c_idx, h_text in enumerate(cells[0]):
                    h_clean = _norm_label(h_text)
                    if h_clean and 1 <= len(h_clean) <= 20 and "{" not in h_clean:
                        _add_suggested(
                            FieldLocator(
                                kind=LocatorKind.WORD_TABLE_COLUMN.value,
                                label=f"表{t_idx + 1}-{h_clean}",
                                table_index=t_idx,
                                header=h_clean,
                                col=c_idx,
                            )
                        )

        return DocumentStructure(
            file_path=str(p),
            doc_type="word",
            grids=grids,
            suggested_locators=suggested,
            paragraphs=paragraphs,
            placeholders=placeholders,
            bookmarks=bookmarks,
        )


def _extract_value_from_word_doc(doc: Document, loc: FieldLocator) -> str:
    """按任意定位器从单个 Word 文档中提取值。"""
    if loc.kind == LocatorKind.WORD_TABLE_CELL.value:
        if 0 <= loc.table_index < len(doc.tables):
            tbl = doc.tables[loc.table_index]
            if 0 <= loc.row < len(tbl.rows) and 0 <= loc.col < len(tbl.columns):
                return _clean_cell_text(tbl.rows[loc.row].cells[loc.col].text)
        return ""

    if loc.kind == LocatorKind.WORD_TABLE_ADJACENT.value:
        tables = (
            [doc.tables[loc.table_index]]
            if 0 <= loc.table_index < len(doc.tables)
            else list(doc.tables)
        )
        for tbl in tables:
            coord = _find_adjacent_cell_coord(tbl, loc.key or loc.label, loc.direction)
            if coord is not None:
                r, c = coord
                return _clean_cell_text(tbl.rows[r].cells[c].text)
        return ""

    if loc.kind == LocatorKind.WORD_PARAGRAPH.value:
        norm_prefix = _norm_label(loc.prefix or loc.label)
        for para in doc.paragraphs:
            txt = para.text.strip()
            m = _PARA_KV_RE.match(txt)
            if m and _norm_label(m.group(1)) == norm_prefix:
                return m.group(2).strip()
        if 0 <= loc.paragraph_index < len(doc.paragraphs):
            txt = doc.paragraphs[loc.paragraph_index].text.strip()
            m = _PARA_KV_RE.match(txt)
            return m.group(2).strip() if m else txt
        return ""

    if loc.kind == LocatorKind.WORD_BOOKMARK.value:
        for para in doc.paragraphs:
            for elem in para._p.iter(qn("w:bookmarkStart")):
                if elem.get(qn("w:name")) == loc.bookmark:
                    return para.text.strip()
        for tbl in doc.tables:
            for row in tbl.rows:
                for cell in row.cells:
                    for elem in cell._tc.iter(qn("w:bookmarkStart")):
                        if elem.get(qn("w:name")) == loc.bookmark:
                            return _clean_cell_text(cell.text)
        return ""

    return ""


def read_word_records(
    paths: list[Path],
    config: SourceConfig,
    locators: list[FieldLocator],
    temp_mgr: SecureTempManager,
) -> RecordSet:
    """
    批量读取一个或多个 Word 文档，输出统一 RecordSet。
    - table 模式：读取指定清单表的每一行作为一条 Record。
    - form / mixed 模式：每个 Word 文件按 locators 混合提取，每个文件是一条 Record。
    """
    record_set = RecordSet(detected_locators=list(locators))
    rec_counter = 0

    for file_path in paths:
        p = Path(file_path)
        with ensure_modern_docx(p, temp_mgr) as docx_path:
            doc = Document(str(docx_path))

            if config.mode == "table":
                t_idx = config.word_table_index
                if t_idx >= len(doc.tables):
                    record_set.warnings.append(f"{p.name}: 未找到第 {t_idx + 1} 个表格")
                    continue
                tbl = doc.tables[t_idx]
                cells, _ = _extract_table_matrix(tbl)
                if len(cells) < 2:
                    continue
                headers = [_norm_label(h) or f"列{i + 1}" for i, h in enumerate(cells[0])]
                header_map = {h: i for i, h in enumerate(headers)}
                for r_idx in range(1, len(cells)):
                    row = cells[r_idx]
                    if config.skip_empty_rows and all(v.strip() == "" for v in row):
                        continue
                    rec_counter += 1
                    rec = Record(index=rec_counter, source_file=str(p))
                    for c_idx, h_name in enumerate(headers):
                        val = row[c_idx] if c_idx < len(row) else ""
                        col_loc = FieldLocator(
                            kind=LocatorKind.WORD_TABLE_COLUMN.value,
                            label=f"表{t_idx + 1}-{h_name}",
                            table_index=t_idx,
                            header=h_name,
                            col=c_idx,
                        )
                        rec.values[col_loc.unique_id()] = val
                        rec.raw_by_label[h_name] = val
                    for loc in locators:
                        if loc.kind == LocatorKind.WORD_TABLE_COLUMN.value and _norm_label(loc.header) in header_map:
                            c_idx = header_map[_norm_label(loc.header)]
                            rec.values[loc.unique_id()] = row[c_idx] if c_idx < len(row) else ""
                    record_set.records.append(rec)
                continue

            rec_counter += 1
            rec = Record(index=rec_counter, source_file=str(p))
            for loc in locators:
                val = _extract_value_from_word_doc(doc, loc)
                rec.values[loc.unique_id()] = val
                rec.raw_by_label[loc.label] = val
            record_set.records.append(rec)

    return record_set
