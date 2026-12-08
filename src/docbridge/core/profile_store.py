"""本地映射方案（.json）存储与管理模块。"""

from __future__ import annotations

import json
import re
from pathlib import Path

from docbridge.core.models import MappingProfile


def sanitize_filename(name: str, fallback: str = "未命名") -> str:
    """清理 Windows 非法文件名字符。"""
    cleaned = re.sub(r'[\\/:*?"<>|\r\n\t]+', "_", name).strip(" .")
    return cleaned or fallback


class ProfileStore:
    """管理本地 JSON 映射方案文件（绝不保存实际业务数据）。"""

    def __init__(self, base_dir: Path) -> None:
        self.base_dir = Path(base_dir)
        self.base_dir.mkdir(parents=True, exist_ok=True)

    def list_profiles(self) -> list[tuple[str, Path]]:
        items: list[tuple[str, Path]] = []
        for path in sorted(self.base_dir.glob("*.json")):
            try:
                data = json.loads(path.read_text(encoding="utf-8"))
                name = data.get("profile_name") or path.stem
            except Exception:
                name = path.stem
            items.append((name, path))
        return items

    def save_profile(self, profile: MappingProfile, file_path: Path | None = None) -> Path:
        if file_path is None:
            safe_name = sanitize_filename(profile.profile_name, "profile")
            file_path = self.base_dir / f"{safe_name}.json"
        file_path = Path(file_path)
        file_path.parent.mkdir(parents=True, exist_ok=True)
        payload = json.dumps(profile.to_dict(), ensure_ascii=False, indent=2)
        file_path.write_text(payload, encoding="utf-8")
        return file_path

    def load_profile(self, file_path: Path) -> MappingProfile:
        data = json.loads(Path(file_path).read_text(encoding="utf-8"))
        return MappingProfile.from_dict(data)

    def delete_profile(self, file_path: Path) -> None:
        path = Path(file_path)
        if path.exists():
            path.unlink()
