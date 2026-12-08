"""高保真 Word 模板写入器（保留样式、支持占位符/邻格/指定坐标/书签/页眉页脚/清单表追加）。"""

from __future__ import annotations

from copy import deepcopy
from pathlib import Path

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from docbridge.converters.legacy_converter import convert_word_via_com, ensure_modern_docx
from docbridge.core.models import FieldLocator, LocatorKind, TargetConfig
from docbridge.readers.word_reader import _find_adjacent_cell_coord
from docbridge.security.audit import SecureTempManager


def _set_paragraph_text_preserve_style(paragraph, new_text: str) -> None:
    """修改段落文本，同时保留第一个 Run 的字体/字号/加粗/颜色等格式。"""
    if paragraph.runs:
        paragraph.runs[0].text = new_text
        for run in paragraph.runs[1:]:
            run.text = ""
    else:
        paragraph.add_run(new_text)


def _set_cell_text_preserve_style(cell, new_text: str) -> None:
    """修改单元格文本，尽量保留原单元格首段落首 Run 的全部格式与对齐方式。"""
    if not cell.paragraphs:
        cell.text = new_text
        return
    first_para = cell.paragraphs[0]
    _set_paragraph_text_preserve_style(first_para, new_text)
    # 清理多余段落内容（保留空段落会撑高单元格，移除多余 w:p）
    for extra_para in cell.paragraphs[1:]:
        p_elem = extra_para._p
        parent = p_elem.getparent()
        if parent is not None:
            parent.remove(p_elem)


def _replace_placeholders_in_paragraph(paragraph, placeholders_map: dict[str, str]) -> bool:
    """
    解决 python-docx 经典的跨 Run 占位符被拆分问题：
    合并整个段落文本进行替换，保留首 Run（或命中 Run）格式。
    """
    full_text = paragraph.text
    if not full_text or ("{" not in full_text):
        return False

    replaced = full_text
    changed = False
    for key, val in placeholders_map.items():
        for token in (f"{{{{{key}}}}}", f"{{{{ {key} }}}}", f"{{{key}}}"):
            if token in replaced:
                replaced = replaced.replace(token, val)
                changed = True

    if changed:
        _set_paragraph_text_preserve_style(paragraph, replaced)
    return changed


def _replace_placeholders_in_doc(doc: Document, placeholders_map: dict[str, str]) -> None:
    if not placeholders_map:
        return

    # 1. 正文段落
    for para in doc.paragraphs:
        _replace_placeholders_in_paragraph(para, placeholders_map)

    # 2. 正文表格（按 _tc 去重，避免合并单元格重复替换）
    seen_tcs: set[int] = set()
    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                tc_id = id(cell._tc)
                if tc_id in seen_tcs:
                    continue
                seen_tcs.add(tc_id)
                for para in cell.paragraphs:
                    _replace_placeholders_in_paragraph(para, placeholders_map)

    # 3. 页眉与页脚
    for section in doc.sections:
        for hf in (section.header, section.footer):
            for para in hf.paragraphs:
                _replace_placeholders_in_paragraph(para, placeholders_map)
            for tbl in hf.tables:
                for row in tbl.rows:
                    for cell in row.cells:
                        for para in cell.paragraphs:
                            _replace_placeholders_in_paragraph(para, placeholders_map)


def _fill_bookmark(doc: Document, bookmark_name: str, value: str) -> bool:
    """在 XML 级定位 w:bookmarkStart 并在书签后写入文本，同时保留相邻 Run 样式。"""
    for elem in doc.element.iter(qn("w:bookmarkStart")):
        if elem.get(qn("w:name")) != bookmark_name:
            continue
        bm_id = elem.get(qn("w:id"))
        parent = elem.getparent()
        if parent is None:
            continue

        # 尝试保留书签内已有 Run 的 rPr 样式，并清理旧节点直到 bookmarkEnd
        rpr_copy = None
        sibling = elem.getnext()
        to_remove = []
        while sibling is not None:
            if sibling.tag == qn("w:bookmarkEnd") and sibling.get(qn("w:id")) == bm_id:
                break
            if sibling.tag == qn("w:r") and rpr_copy is None:
                rpr = sibling.find(qn("w:rPr"))
                if rpr is not None:
                    rpr_copy = deepcopy(rpr)
            to_remove.append(sibling)
            sibling = sibling.getnext()

        for node in to_remove:
            parent.remove(node)

        new_r = OxmlElement("w:r")
        if rpr_copy is not None:
            new_r.append(rpr_copy)
        new_t = OxmlElement("w:t")
        new_t.set(qn("xml:space"), "preserve")
        new_t.text = value
        new_r.append(new_t)
        elem.addnext(new_r)
        return True
    return False


def _save_word_output(
    doc: Document,
    output_path: Path,
    temp_mgr: SecureTempManager,
) -> Path:
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    if out.suffix.lower() == ".doc":
        sub = temp_mgr.make_sub_dir("docx2doc_")
        try:
            tmp_docx = sub / f"{out.stem}.docx"
            doc.save(str(tmp_docx))
            convert_word_via_com(tmp_docx, out, to_legacy_doc=True)
        finally:
            temp_mgr.cleanup_dir(sub)
        return out
    doc.save(str(out))
    return out


def fill_word_single_document(
    template_path: Path,
    output_path: Path,
    field_values: list[tuple[FieldLocator, str]],
    temp_mgr: SecureTempManager,
) -> Path:
    """将单条记录的映射值写入 Word 模板并保存为目标文档。"""
    with ensure_modern_docx(template_path, temp_mgr) as modern_tpl:
        doc = Document(str(modern_tpl))

        placeholder_map: dict[str, str] = {}
        for loc, val in field_values:
            if loc.kind == LocatorKind.WORD_PLACEHOLDER.value:
                placeholder_map[loc.key or loc.label] = val

            elif loc.kind == LocatorKind.WORD_TABLE_CELL.value:
                if 0 <= loc.table_index < len(doc.tables):
                    tbl = doc.tables[loc.table_index]
                    if 0 <= loc.row < len(tbl.rows) and 0 <= loc.col < len(tbl.columns):
                        _set_cell_text_preserve_style(tbl.rows[loc.row].cells[loc.col], val)

            elif loc.kind == LocatorKind.WORD_TABLE_ADJACENT.value:
                tables = (
                    [doc.tables[loc.table_index]]
                    if 0 <= loc.table_index < len(doc.tables)
                    else list(doc.tables)
                )
                for tbl in tables:
                    coord = _find_adjacent_cell_coord(tbl, loc.key or loc.label, loc.direction)
                    if coord is not None:
                        r, c = coord
                        _set_cell_text_preserve_style(tbl.rows[r].cells[c], val)
                        break

            elif loc.kind == LocatorKind.WORD_BOOKMARK.value:
                _fill_bookmark(doc, loc.bookmark or loc.label, val)

            elif loc.kind == LocatorKind.WORD_PARAGRAPH.value:
                prefix = loc.prefix or f"{loc.label}："
                replaced = False
                norm_prefix = prefix.rstrip(":：").strip()
                for para in doc.paragraphs:
                    txt = para.text.strip()
                    if txt.startswith(f"{norm_prefix}：") or txt.startswith(f"{norm_prefix}:"):
                        sep = "：" if "：" in txt[: len(norm_prefix) + 2] else ":"
                        _set_paragraph_text_preserve_style(para, f"{norm_prefix}{sep}{val}")
                        replaced = True
                        break
                if not replaced and 0 <= loc.paragraph_index < len(doc.paragraphs):
                    _set_paragraph_text_preserve_style(doc.paragraphs[loc.paragraph_index], f"{prefix}{val}")

        if placeholder_map:
            _replace_placeholders_in_doc(doc, placeholder_map)

        return _save_word_output(doc, output_path, temp_mgr)


def append_rows_to_word_table(
    template_path: Path,
    output_path: Path,
    records_field_values: list[list[tuple[FieldLocator, str]]],
    config: TargetConfig,
    temp_mgr: SecureTempManager,
) -> Path:
    """多对 1 模式：将多条记录批量追加写入 Word 模板中的清单表格，并克隆模板行样式。"""
    with ensure_modern_docx(template_path, temp_mgr) as modern_tpl:
        doc = Document(str(modern_tpl))
        t_idx = config.word_table_index
        if t_idx >= len(doc.tables):
            raise ValueError(f"Word 模板中不存在第 {t_idx + 1} 个表格")

        tbl = doc.tables[t_idx]
        if not tbl.rows:
            raise ValueError("目标 Word 表格为空，无法追加行")

        # 读取第一行表头映射列号
        header_row = tbl.rows[0]
        header_to_col: dict[str, int] = {}
        for c_idx, cell in enumerate(header_row.cells):
            h = cell.text.strip()
            if h:
                header_to_col[h] = c_idx

        # 判断模板是否预留了一个空样式行（第 2 行全空时直接复用作为样式模板）
        template_tr = None
        reuse_second_row = False
        if len(tbl.rows) >= 2:
            second_empty = all(c.text.strip() == "" for c in tbl.rows[1].cells)
            if second_empty:
                reuse_second_row = True
                template_tr = deepcopy(tbl.rows[1]._tr)
            else:
                template_tr = deepcopy(tbl.rows[-1]._tr)
        else:
            template_tr = deepcopy(tbl.rows[0]._tr)

        for idx, field_values in enumerate(records_field_values):
            if idx == 0 and reuse_second_row:
                row = tbl.rows[1]
            else:
                new_tr = deepcopy(template_tr)
                tbl._tbl.append(new_tr)
                row = tbl.rows[-1]
                for c in row.cells:
                    _set_cell_text_preserve_style(c, "")

            for loc, val in field_values:
                col_idx: int | None = None
                if loc.kind == LocatorKind.WORD_TABLE_COLUMN.value:
                    if loc.header in header_to_col:
                        col_idx = header_to_col[loc.header]
                    elif 0 <= loc.col < len(row.cells):
                        col_idx = loc.col
                elif loc.kind == LocatorKind.WORD_TABLE_CELL.value:
                    if 0 <= loc.col < len(row.cells):
                        col_idx = loc.col
                elif loc.label in header_to_col:
                    col_idx = header_to_col[loc.label]

                if col_idx is not None and 0 <= col_idx < len(row.cells):
                    _set_cell_text_preserve_style(row.cells[col_idx], val)

        return _save_word_output(doc, output_path, temp_mgr)
