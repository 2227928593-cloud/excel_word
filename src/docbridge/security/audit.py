"""涉密场景安全模块：脱敏操作日志与受控临时目录管理。"""

from __future__ import annotations

import atexit
import datetime as dt
import json
import shutil
import tempfile
from pathlib import Path
from typing import Any


class SecureTempManager:
    """管理程序私有的受控临时目录，确保格式转换和预览产生的临时文件在退出或清理时彻底删除。"""

    def __init__(self, root_dir: Path | None = None) -> None:
        if root_dir is None:
            self._base = Path(tempfile.mkdtemp(prefix="docbridge_tmp_"))
        else:
            self._base = Path(root_dir)
            self._base.mkdir(parents=True, exist_ok=True)
        atexit.register(self.cleanup_all)

    @property
    def base_dir(self) -> Path:
        self._base.mkdir(parents=True, exist_ok=True)
        return self._base

    def make_sub_dir(self, prefix: str = "task_") -> Path:
        return Path(tempfile.mkdtemp(prefix=prefix, dir=str(self.base_dir)))

    def cleanup_dir(self, path: Path) -> None:
        try:
            if path.exists():
                shutil.rmtree(path, ignore_errors=True)
        except Exception:
            pass

    def cleanup_all(self) -> None:
        try:
            if self._base.exists():
                shutil.rmtree(self._base, ignore_errors=True)
        except Exception:
            pass


class SanitizedAuditLogger:
    """
    脱敏操作日志记录器：
    仅记录时间戳、操作类型、文件名（不含完整敏感内容）、记录总数、成功/失败数与错误字段名。
    严禁写入人员姓名、身份证号、职务等具体业务字段明文。
    """

    def __init__(self, log_dir: Path) -> None:
        self.log_dir = Path(log_dir)
        self.log_dir.mkdir(parents=True, exist_ok=True)

    @property
    def log_file(self) -> Path:
        today = dt.date.today().strftime("%Y-%m-%d")
        return self.log_dir / f"audit_{today}.jsonl"

    def log_event(
        self,
        action: str,
        *,
        direction: str = "",
        source_files: list[str] | None = None,
        template_file: str = "",
        total: int = 0,
        succeeded: int = 0,
        skipped: int = 0,
        failed: int = 0,
        issue_count: int = 0,
        extra: dict[str, Any] | None = None,
    ) -> None:
        entry = {
            "timestamp": dt.datetime.now().isoformat(timespec="seconds"),
            "action": action,
            "direction": direction,
            "source_file_names": [Path(p).name for p in (source_files or [])],
            "template_file_name": Path(template_file).name if template_file else "",
            "total": total,
            "succeeded": succeeded,
            "skipped": skipped,
            "failed": failed,
            "issue_count": issue_count,
        }
        if extra:
            entry["meta"] = extra
        with self.log_file.open("a", encoding="utf-8") as fh:
            fh.write(json.dumps(entry, ensure_ascii=False) + "\n")

    def clear_logs(self) -> int:
        removed = 0
        for p in self.log_dir.glob("audit_*.jsonl"):
            try:
                p.unlink()
                removed += 1
            except Exception:
                pass
        return removed
