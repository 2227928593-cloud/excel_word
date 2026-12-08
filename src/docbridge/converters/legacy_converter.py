"""新旧版文档格式兼容桥接层（.xls / .doc 自动适配本地 Office/WPS COM 或纯 Python）。"""

from __future__ import annotations

from pathlib import Path
from typing import ContextManager
from contextlib import contextmanager

from docbridge.security.audit import SecureTempManager


WORD_PROG_IDS = ("Word.Application", "KWPS.Application", "wps.Application")
EXCEL_PROG_IDS = ("Excel.Application", "KET.Application", "et.Application")

# Word SaveAs FileFormat 常量
WD_FORMAT_XML_DOCUMENT = 12  # .docx
WD_FORMAT_DOCUMENT = 0       # .doc

# Excel SaveAs FileFormat 常量
XL_OPEN_XML_WORKBOOK = 51    # .xlsx
XL_EXCEL8 = 56               # .xls


class LegacyFormatError(RuntimeError):
    """处理旧版 .doc / .xls 失败时抛出的可读异常。"""


def _create_com_app(prog_ids: tuple[str, ...]):
    try:
        import pythoncom  # type: ignore
        import win32com.client  # type: ignore
    except ImportError as exc:
        raise LegacyFormatError("未安装 pywin32，无法调用本地 Office/WPS 处理旧版文档。") from exc

    pythoncom.CoInitialize()
    last_err: Exception | None = None
    for prog_id in prog_ids:
        try:
            app = win32com.client.DispatchEx(prog_id)
            try:
                app.Visible = False
            except Exception:
                pass
            try:
                app.DisplayAlerts = 0
            except Exception:
                pass
            return app, pythoncom
        except Exception as exc:
            last_err = exc
            continue
    pythoncom.CoUninitialize()
    raise LegacyFormatError(
        "当前电脑未检测到可用的 Microsoft Office 或 WPS Office，无法转换旧版 .doc/.xls 文档。"
        "（提示：.xlsx/.docx 读写与 .xls 读取不依赖 Office/WPS）"
    ) from last_err


def convert_word_via_com(src_path: Path, dst_path: Path, to_legacy_doc: bool = False) -> Path:
    """使用本地 Office/WPS COM 在 .doc 与 .docx 之间静默转换。"""
    src_abs = str(Path(src_path).resolve())
    dst_abs = str(Path(dst_path).resolve())
    Path(dst_abs).parent.mkdir(parents=True, exist_ok=True)

    app, pythoncom = _create_com_app(WORD_PROG_IDS)
    doc = None
    try:
        doc = app.Documents.Open(src_abs, ReadOnly=True, ConfirmConversions=False, AddToRecentFiles=False)
        fmt = WD_FORMAT_DOCUMENT if to_legacy_doc else WD_FORMAT_XML_DOCUMENT
        doc.SaveAs2(dst_abs, FileFormat=fmt)
        return Path(dst_abs)
    except Exception as exc:
        raise LegacyFormatError(f"旧版 Word 文档转换失败（{Path(src_path).name}）：{exc}") from exc
    finally:
        if doc is not None:
            try:
                doc.Close(SaveChanges=False)
            except Exception:
                pass
        try:
            app.Quit()
        except Exception:
            pass
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass


def convert_excel_via_com(src_path: Path, dst_path: Path, to_legacy_xls: bool = False) -> Path:
    """使用本地 Office/WPS COM 在 .xls 与 .xlsx 之间静默转换。"""
    src_abs = str(Path(src_path).resolve())
    dst_abs = str(Path(dst_path).resolve())
    Path(dst_abs).parent.mkdir(parents=True, exist_ok=True)

    app, pythoncom = _create_com_app(EXCEL_PROG_IDS)
    wb = None
    try:
        wb = app.Workbooks.Open(src_abs, ReadOnly=True, UpdateLinks=0)
        fmt = XL_EXCEL8 if to_legacy_xls else XL_OPEN_XML_WORKBOOK
        wb.SaveAs(dst_abs, FileFormat=fmt)
        return Path(dst_abs)
    except Exception as exc:
        raise LegacyFormatError(f"旧版 Excel 文档转换失败（{Path(src_path).name}）：{exc}") from exc
    finally:
        if wb is not None:
            try:
                wb.Close(SaveChanges=False)
            except Exception:
                pass
        try:
            app.Quit()
        except Exception:
            pass
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass


@contextmanager
def ensure_modern_docx(path: Path, temp_mgr: SecureTempManager) -> ContextManager[Path]:
    """确保获得可读写的 .docx 路径：若是 .doc 则在受控临时目录自动转换，退出时清理。"""
    src = Path(path)
    if src.suffix.lower() != ".doc":
        yield src
        return
    sub = temp_mgr.make_sub_dir("doc2docx_")
    try:
        dst = sub / f"{src.stem}.docx"
        convert_word_via_com(src, dst, to_legacy_doc=False)
        yield dst
    finally:
        temp_mgr.cleanup_dir(sub)


@contextmanager
def ensure_modern_xlsx(path: Path, temp_mgr: SecureTempManager) -> ContextManager[Path]:
    """确保获得可用于模板写入的 .xlsx 路径：若是 .xls 则在受控临时目录自动转换，退出时清理。"""
    src = Path(path)
    if src.suffix.lower() != ".xls":
        yield src
        return
    sub = temp_mgr.make_sub_dir("xls2xlsx_")
    try:
        dst = sub / f"{src.stem}.xlsx"
        convert_excel_via_com(src, dst, to_legacy_xls=False)
        yield dst
    finally:
        temp_mgr.cleanup_dir(sub)
