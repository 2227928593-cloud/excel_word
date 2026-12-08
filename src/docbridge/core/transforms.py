"""纯本地数据清洗与格式转换引擎。"""

from __future__ import annotations

import datetime as dt
import re
from typing import Any

from docbridge.core.models import TransformStep


_DATE_PATTERNS = [
    "%Y-%m-%d",
    "%Y/%m/%d",
    "%Y.%m.%d",
    "%Y年%m月%d日",
    "%Y-%m-%d %H:%M:%S",
    "%Y/%m/%d %H:%M:%S",
    "%Y-%m",
    "%Y/%m",
    "%Y.%m",
    "%Y年%m月",
    "%Y%m%d",
    "%Y%m",
]


def parse_date_flexible(value: Any) -> dt.datetime | None:
    """尽量解析常见中文/Excel/斜杠/点号日期。"""
    if value is None or value == "":
        return None
    if isinstance(value, dt.datetime):
        return value
    if isinstance(value, dt.date):
        return dt.datetime(value.year, value.month, value.day)
    if isinstance(value, (int, float)):
        # Excel 1900 日期序列号范围粗判（1900 ~ 2150）
        if 1 <= value <= 95000:
            base = dt.datetime(1899, 12, 30)
            return base + dt.timedelta(days=float(value))
        return None

    text = str(value).strip()
    if not text:
        return None

    # 兼容中文单数字月日，如 2023年5月1日
    m = re.fullmatch(r"(\d{4})年(\d{1,2})月(\d{1,2})日?", text)
    if m:
        return dt.datetime(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    m = re.fullmatch(r"(\d{4})年(\d{1,2})月?", text)
    if m:
        return dt.datetime(int(m.group(1)), int(m.group(2)), 1)
    m = re.fullmatch(r"(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})", text)
    if m:
        return dt.datetime(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    m = re.fullmatch(r"(\d{4})[-/.](\d{1,2})", text)
    if m:
        return dt.datetime(int(m.group(1)), int(m.group(2)), 1)

    for fmt in _DATE_PATTERNS:
        try:
            return dt.datetime.strptime(text, fmt)
        except ValueError:
            continue
    return None


def format_datetime_chinese_friendly(parsed: dt.datetime, fmt: str) -> str:
    """支持无前导零的中文习惯格式，如 %Y年%-m月%-d日 在 Windows 下兼容。"""
    # Windows strftime 不支持 %-m / %-d，手动替换
    out = fmt
    if "%-m" in out:
        out = out.replace("%-m", str(parsed.month))
    if "%-d" in out:
        out = out.replace("%-d", str(parsed.day))
    return parsed.strftime(out)


def stringify_raw(value: Any) -> str:
    """将原始 Excel/Word 单元格值转为干净字符串（避免整数变成 123.0）。"""
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    if isinstance(value, dt.datetime):
        if value.hour == 0 and value.minute == 0 and value.second == 0:
            return value.strftime("%Y-%m-%d")
        return value.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(value, dt.date):
        return value.strftime("%Y-%m-%d")
    return str(value)


def apply_transforms(
    raw_values: list[Any],
    transforms: list[TransformStep],
    *,
    concat_separator: str = "",
    default_value: str = "",
) -> tuple[str, str | None]:
    """
    执行完整转换链，返回 (结果字符串, 可选警告信息)。
    若多个源字段，先按 concat_separator 拼接非空值。
    """
    warning: str | None = None

    if len(raw_values) == 0:
        current: Any = ""
    elif len(raw_values) == 1:
        current = raw_values[0]
    else:
        parts = [stringify_raw(v).strip() for v in raw_values if stringify_raw(v).strip() != ""]
        current = concat_separator.join(parts)

    for step in transforms:
        t = step.type
        params = step.params

        if t == "strip":
            text = stringify_raw(current)
            if params.get("collapse_spaces", False):
                text = re.sub(r"\s+", " ", text)
            current = text.strip()

        elif t == "date_format":
            out_fmt = params.get("output_format", "%Y年%m月%d日")
            if current is None or str(current).strip() == "":
                current = ""
            else:
                parsed = parse_date_flexible(current)
                if parsed is None:
                    warning = "日期格式无法解析，已保留原值"
                    current = stringify_raw(current)
                else:
                    current = format_datetime_chinese_friendly(parsed, out_fmt)

        elif t == "split_pick":
            sep = params.get("separator", " ")
            idx = int(params.get("index", 0))
            parts = stringify_raw(current).split(sep)
            if -len(parts) <= idx < len(parts):
                current = parts[idx].strip()
            else:
                current = ""

        elif t == "regex_extract":
            pattern = params.get("pattern", "")
            group = int(params.get("group", 0))
            if pattern:
                m = re.search(pattern, stringify_raw(current))
                if m:
                    try:
                        current = m.group(group)
                    except IndexError:
                        current = m.group(0)
                else:
                    current = ""

        elif t == "value_map":
            mapping: dict[str, str] = params.get("mapping", {})
            key = stringify_raw(current).strip()
            if key in mapping:
                current = mapping[key]

        elif t == "prefix_suffix":
            text = stringify_raw(current)
            if text:
                current = f"{params.get('prefix', '')}{text}{params.get('suffix', '')}"

        elif t == "default_if_empty":
            text = stringify_raw(current).strip()
            if not text:
                current = str(params.get("value", ""))

    result = stringify_raw(current)
    if result.strip() == "" and default_value != "":
        result = default_value
    return result, warning
