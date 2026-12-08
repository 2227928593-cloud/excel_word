"""纯本地字段智能匹配引擎（内置政务/人事别名表 + 模糊相似度）。"""

from __future__ import annotations

import difflib
import re

from docbridge.core.models import FieldLocator

# 常见政务/人事/办公同义词组（纯本地，可扩展）
DEFAULT_ALIAS_GROUPS: list[set[str]] = [
    {"姓名", "名字", "干部姓名", "人员姓名", "员工姓名", "name"},
    {"性别", "gender", "sex"},
    {"民族", "族别", "nation"},
    {"出生年月", "出生日期", "生日", "birth", "birthday"},
    {"籍贯", "出生地", "户籍地"},
    {"政治面貌", "党派", "面貌"},
    {"入党时间", "入党日期"},
    {"参加工作时间", "工作时间", "入职日期", "入职时间"},
    {"身份证号", "身份证号码", "公民身份号码", "证件号码", "idcard"},
    {"单位", "工作单位", "所在单位", "部门", "所在部门", "调入单位", "dept", "unit"},
    {"职务", "现任职务", "岗位", "职位", "职级", "position", "title"},
    {"学历", "全日制教育", "最高学历", "文化程度", "教育程度"},
    {"毕业院校", "毕业学校", "毕业院校及专业"},
    {"专业", "所学专业"},
    {"联系电话", "手机号", "手机号码", "电话", "联系方式", "phone"},
    {"备注", "说明", "remark", "note"},
    {"序号", "编号", "工号", "id", "no"},
    {"日期", "填表日期", "统计日期", "date"},
]


def _normalize(text: str) -> str:
    """去除标点、半角/全角空白、括号与前缀，便于比较。"""
    cleaned = text.strip().lower()
    # 如果是多行表头拼接（如 基本信息-姓名），取最后一段作主比对词
    if "-" in cleaned:
        cleaned = cleaned.split("-")[-1]
    cleaned = re.sub(r"[\s\u3000:：()（）\[\]【】_、,.，。{}]", "", cleaned)
    return cleaned


def _same_alias_group(a: str, b: str, extra_groups: list[set[str]] | None = None) -> bool:
    groups = DEFAULT_ALIAS_GROUPS + (extra_groups or [])
    for group in groups:
        norm_group = {_normalize(x) for x in group}
        if a in norm_group and b in norm_group:
            return True
    return False


def match_score(source_label: str, target_label: str, extra_groups: list[set[str]] | None = None) -> float:
    """计算两个字段名的匹配置信度 [0.0, 1.0]。"""
    na = _normalize(source_label)
    nb = _normalize(target_label)
    if not na or not nb:
        return 0.0
    if na == nb:
        return 1.0
    if _same_alias_group(na, nb, extra_groups):
        return 0.92
    if na in nb or nb in na:
        shorter = min(len(na), len(nb))
        longer = max(len(na), len(nb))
        return 0.72 + 0.15 * (shorter / longer)
    return difflib.SequenceMatcher(None, na, nb).ratio()


def suggest_mappings(
    source_locators: list[FieldLocator],
    target_locators: list[FieldLocator],
    threshold: float = 0.65,
    extra_groups: list[set[str]] | None = None,
) -> list[tuple[FieldLocator, FieldLocator, float]]:
    """
    为每个目标字段推荐最佳源字段。
    返回 [(source_locator, target_locator, score), ...]，按匹配度从高到低排序。
    """
    results: list[tuple[FieldLocator, FieldLocator, float]] = []
    for target in target_locators:
        best_src: FieldLocator | None = None
        best_score = 0.0
        for src in source_locators:
            s = match_score(src.label, target.label, extra_groups)
            if s > best_score:
                best_score = s
                best_src = src
        if best_src is not None and best_score >= threshold:
            results.append((best_src, target, round(best_score, 3)))
    return results
