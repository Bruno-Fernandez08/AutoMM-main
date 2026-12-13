"""共享的路径、配置、哈希和原子文件操作。"""

from __future__ import annotations

import json
import os
import tempfile
import time
from pathlib import Path
from typing import Any

import yaml

ROOT = Path(os.environ.get("AUTOMM_ROOT", Path(__file__).resolve().parents[2])).resolve()
CONFIG_DIR = ROOT / "config"


def read_yaml(path: Path, default: Any = None) -> Any:
    if not path.exists():
        return {} if default is None else default
    with path.open(encoding="utf-8") as handle:
        value = yaml.safe_load(handle)
    return ({} if default is None else default) if value is None else value


def read_json(path: Path, default: Any = None) -> Any:
    if not path.exists():
        return {} if default is None else default
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as exc:
        raise ValueError(f"JSON 无法解析: {path.relative_to(ROOT)}: {exc}") from exc


def _atomic_write(path: Path, content: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile(mode="w", encoding="utf-8", newline="\n", dir=path.parent, delete=False) as handle:
        handle.write(content)
        temp_path = Path(handle.name)
    try:
        for attempt in range(5):
            try:
                os.replace(temp_path, path)
                return
            except PermissionError:
                if attempt == 4:
                    raise
                time.sleep(0.05 * (attempt + 1))
    finally:
        if temp_path.exists():
            temp_path.unlink()


def write_json(path: Path, value: Any) -> None:
    _atomic_write(path, json.dumps(value, ensure_ascii=False, indent=2) + "\n")


def resolve_project_path(path: str | Path, *, must_exist: bool = False) -> Path:
    candidate = Path(path)
    if candidate.is_absolute():
        resolved = candidate.resolve()
    else:
        resolved = (ROOT / candidate).resolve()
    if resolved != ROOT and ROOT not in resolved.parents:
        raise ValueError(f"路径必须位于项目内: {path}")
    if must_exist and not resolved.exists():
        raise FileNotFoundError(f"路径不存在: {resolved.relative_to(ROOT)}")
    return resolved
