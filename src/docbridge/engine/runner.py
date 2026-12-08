"""统一批量执行与单条预览引擎。"""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Callable

from docbridge.core.models import (
    ExecutionReport,
    FieldLocator,
    IssueItem,
    MappingProfile,
    Record,
    RecordSet,
)
from docbridge.core.profile_store import sanitize_filename
from docbridge.core.transforms import apply_transforms, stringify_raw
from docbridge.readers.excel_reader import read_excel_records
from docbridge.readers.word_reader import read_word_records
from docbridge.security.audit import SanitizedAuditLogger, SecureTempManager
from docbridge.writers.excel_writer import append_rows_to_excel_template, fill_excel_single_form
from docbridge.writers.word_writer import append_rows_to_word_table, fill_word_single_document


@dataclass
class PreviewRow:
    record_index: int
    source_file: str
    target_values: dict[str, str]
    issues: list[IssueItem]


def _extract_raw_for_rule(record: Record, loc: FieldLocator):
    uid = loc.unique_id()
    if uid in record.values:
        return record.values[uid]
    if loc.label in record.raw_by_label:
        return record.raw_by_label[loc.label]
    if loc.header and loc.header in record.raw_by_label:
        return record.raw_by_label[loc.header]
    return ""


def evaluate_record(
    record: Record,
    profile: MappingProfile,
) -> tuple[list[tuple[FieldLocator, str]], list[IssueItem]]:
    """计算单条记录经所有映射规则清洗后的目标值列表与校验问题列表。"""
    results: list[tuple[FieldLocator, str]] = []
    issues: list[IssueItem] = []

    for rule in profile.mappings:
        raw_vals = [_extract_raw_for_rule(record, s_loc) for s_loc in rule.source_locators]
        val, warn = apply_transforms(
            raw_vals,
            rule.transforms,
            concat_separator=rule.concat_separator,
            default_value=rule.default_value,
        )
        if warn:
            issues.append(
                IssueItem(
                    level="warning",
                    record_index=record.index,
                    source_file=Path(record.source_file).name,
                    field_name=rule.target_locator.label,
                    message=warn,
                )
            )
        if rule.required and val.strip() == "":
            issues.append(
                IssueItem(
                    level="error",
                    record_index=record.index,
                    source_file=Path(record.source_file).name,
                    field_name=rule.target_locator.label,
                    message="必填字段为空",
                )
            )
        results.append((rule.target_locator, val))

    return results, issues


def _resolve_output_filename(
    pattern: str,
    record: Record,
    field_values: list[tuple[FieldLocator, str]],
    default_ext: str,
) -> str:
    """根据命名模板生成安全文件名（如 {姓名}_{单位}_任免表.docx）。"""
    context: dict[str, str] = {
        "序号": str(record.index),
        "源文件名": Path(record.source_file).stem,
    }
    first_val = ""
    for loc, val in field_values:
        context[loc.label] = val
        if not first_val and val.strip():
            first_val = val.strip()
    for k, v in record.raw_by_label.items():
        if k not in context:
            context[k] = stringify_raw(v).strip()
    context["主字段"] = first_val or f"记录{record.index}"

    name = pattern or "{序号}_{主字段}"
    for k, v in context.items():
        token = f"{{{k}}}"
        if token in name:
            name = name.replace(token, v or "空")

    # 去除未替换的花括号
    name = name.replace("{", "").replace("}", "")
    stem = sanitize_filename(Path(name).stem if Path(name).suffix.lower() in (".docx", ".doc", ".xlsx", ".xls") else name)
    ext = default_ext if default_ext.startswith(".") else f".{default_ext}"
    return f"{stem}{ext}"


def _resolve_conflict_path(target_path: Path, policy: str) -> Path | None:
    """按防覆盖策略决定最终输出路径。返回 None 表示跳过。"""
    if not target_path.exists():
        return target_path
    if policy == "overwrite":
        return target_path
    if policy == "skip":
        return None
    # auto_suffix（默认）
    stem = target_path.stem
    suffix = target_path.suffix
    parent = target_path.parent
    counter = 1
    while True:
        candidate = parent / f"{stem}_{counter}{suffix}"
        if not candidate.exists():
            return candidate
        counter += 1


class BatchRunner:
    """DocBridge 统一预览与批量执行器。"""

    def __init__(
        self,
        temp_mgr: SecureTempManager,
        audit_logger: SanitizedAuditLogger | None = None,
    ) -> None:
        self.temp_mgr = temp_mgr
        self.audit_logger = audit_logger

    def load_records(
        self,
        source_files: list[Path],
        profile: MappingProfile,
    ) -> RecordSet:
        all_source_locators: list[FieldLocator] = []
        seen: set[str] = set()
        for rule in profile.mappings:
            for loc in rule.source_locators:
                uid = loc.unique_id()
                if uid not in seen:
                    seen.add(uid)
                    all_source_locators.append(loc)

        if profile.source_config.doc_type == "excel":
            return read_excel_records(source_files, profile.source_config, all_source_locators)
        return read_word_records(source_files, profile.source_config, all_source_locators, self.temp_mgr)

    def preview(
        self,
        source_files: list[Path],
        profile: MappingProfile,
        limit: int = 10,
    ) -> tuple[list[PreviewRow], list[str]]:
        record_set = self.load_records(source_files, profile)
        rows: list[PreviewRow] = []
        for rec in record_set.records[:limit]:
            field_vals, issues = evaluate_record(rec, profile)
            rows.append(
                PreviewRow(
                    record_index=rec.index,
                    source_file=Path(rec.source_file).name,
                    target_values={loc.label: val for loc, val in field_vals},
                    issues=issues,
                )
            )
        return rows, record_set.warnings

    def run_batch(
        self,
        source_files: list[Path],
        template_file: Path,
        output_dir: Path,
        profile: MappingProfile,
        *,
        progress_cb: Callable[[int, int, str], None] | None = None,
        cancel_check: Callable[[], bool] | None = None,
        single_record_index: int | None = None,
    ) -> ExecutionReport:
        report = ExecutionReport()
        record_set = self.load_records(source_files, profile)
        records = record_set.records

        if single_record_index is not None:
            records = [r for r in records if r.index == single_record_index]

        report.total_records = len(records)
        if not records:
            return report

        tpl_path = Path(template_file)
        out_dir = Path(output_dir)
        out_dir.mkdir(parents=True, exist_ok=True)
        t_cfg = profile.target_config
        out_ext = t_cfg.output_extension.strip() or tpl_path.suffix.lower()

        if t_cfg.mode == "append_table":
            # 多对 1 汇总模式
            evaluated_list: list[list[tuple[FieldLocator, str]]] = []
            for idx, rec in enumerate(records, start=1):
                if cancel_check and cancel_check():
                    report.cancelled = True
                    break
                field_vals, issues = evaluate_record(rec, profile)
                report.issues.extend(issues)
                evaluated_list.append(field_vals)
                if progress_cb:
                    progress_cb(idx, len(records), f"正在整理第 {idx}/{len(records)} 条记录...")

            if not report.cancelled and evaluated_list:
                base_name = sanitize_filename(
                    t_cfg.filename_pattern.replace("{序号}", "汇总").replace("{主字段}", tpl_path.stem)
                    if t_cfg.filename_pattern
                    else f"{tpl_path.stem}_汇总"
                )
                ext = out_ext if out_ext.startswith(".") else f".{out_ext}"
                desired = out_dir / f"{base_name}{ext}"
                final_path = _resolve_conflict_path(desired, t_cfg.conflict_policy)
                if final_path is None:
                    report.skipped = len(evaluated_list)
                else:
                    try:
                        if t_cfg.doc_type == "word":
                            append_rows_to_word_table(tpl_path, final_path, evaluated_list, t_cfg, self.temp_mgr)
                        else:
                            append_rows_to_excel_template(tpl_path, final_path, evaluated_list, t_cfg, self.temp_mgr)
                        report.succeeded = len(evaluated_list)
                        report.output_files.append(str(final_path))
                    except Exception as exc:
                        report.failed = len(evaluated_list)
                        report.issues.append(
                            IssueItem(
                                level="error",
                                record_index=0,
                                source_file=tpl_path.name,
                                field_name="汇总输出",
                                message=str(exc),
                            )
                        )
        else:
            # 1 对多批量生成独立文件模式
            for idx, rec in enumerate(records, start=1):
                if cancel_check and cancel_check():
                    report.cancelled = True
                    break

                field_vals, issues = evaluate_record(rec, profile)
                report.issues.extend(issues)

                file_name = _resolve_output_filename(t_cfg.filename_pattern, rec, field_vals, out_ext)
                desired = out_dir / file_name
                final_path = _resolve_conflict_path(desired, t_cfg.conflict_policy)

                if final_path is None:
                    report.skipped += 1
                    if progress_cb:
                        progress_cb(idx, len(records), f"已跳过重名文件 ({idx}/{len(records)})")
                    continue

                try:
                    if t_cfg.doc_type == "word":
                        fill_word_single_document(tpl_path, final_path, field_vals, self.temp_mgr)
                    else:
                        fill_excel_single_form(tpl_path, final_path, field_vals, t_cfg, self.temp_mgr)
                    report.succeeded += 1
                    report.output_files.append(str(final_path))
                except Exception as exc:
                    report.failed += 1
                    report.issues.append(
                        IssueItem(
                            level="error",
                            record_index=rec.index,
                            source_file=Path(rec.source_file).name,
                            field_name="文件生成",
                            message=str(exc),
                        )
                    )

                if progress_cb:
                    progress_cb(idx, len(records), f"已完成 {idx}/{len(records)}")

        if self.audit_logger is not None:
            self.audit_logger.log_event(
                action="single_sample" if single_record_index is not None else "batch_run",
                direction=profile.direction,
                source_files=[str(p) for p in source_files],
                template_file=str(tpl_path),
                total=report.total_records,
                succeeded=report.succeeded,
                skipped=report.skipped,
                failed=report.failed,
                issue_count=len(report.issues),
            )

        return report
