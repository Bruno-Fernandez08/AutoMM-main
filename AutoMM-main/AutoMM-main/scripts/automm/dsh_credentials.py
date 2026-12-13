"""从 DSH 凭据库解析 ``DEEPSEEK_API_KEY``，注入 headless 子 Agent 的启动环境。

为什么要这一步
--------------
0.2.1 版 dsh 的 ``--profile headless`` 走 ``deepseek-official`` 路由，配置里写的是
``apiKeyEnv: DEEPSEEK_API_KEY``：它只认**进程启动环境**里的这个变量，不会自己把
``$DSH_HOME\\.credentials.yaml`` 里 ``refs`` 段保存的密钥读回环境（桌面版 GUI 用自己的
账号登录通道，所以界面上一切正常，问题只在命令行/子 Agent 暴露）。

于是升级后每个子 Agent 都在这里失败，用户看到的是「全自动建模识别不到模型」：

    dsh: MISSING_CREDENTIAL: llm-deepseek: no API key for provider route
    "deepseek-official"; store DEEPSEEK_API_KEY through the credentials service
    (the web Models page writes it), or export DEEPSEEK_API_KEY in the launching
    environment

密钥本来就在本机（DSH Desktop 的 Models 页把它写进了凭据库），只是没人把它放回环境变量。
本模块负责这件事：**环境变量优先，其次按 DSH_HOME 顺序读凭据库的 refs 段**。
不写死任何密钥，也不打印密钥值。
"""

from __future__ import annotations

import os
from pathlib import Path

API_KEY_ENV = "DEEPSEEK_API_KEY"

# 候选凭据库（按可信度排序）：显式 DSH_HOME → 新版默认 ~/.dsh → 旧版桌面 harness 目录。
def credential_store_candidates(home: str | Path | None = None) -> list[Path]:
    candidates: list[Path] = []
    explicit_home = str(home or "").strip() or os.environ.get("DSH_HOME", "").strip()
    if explicit_home:
        candidates.append(Path(explicit_home) / ".credentials.yaml")
    user_home = os.environ.get("USERPROFILE", "") or str(Path.home())
    candidates.append(Path(user_home) / ".dsh" / ".credentials.yaml")
    appdata = os.environ.get("APPDATA", "")
    if appdata:
        candidates.append(Path(appdata) / "dsh-desktop" / "harness" / ".credentials.yaml")

    seen: set[str] = set()
    unique: list[Path] = []
    for candidate in candidates:
        key = str(candidate).lower()
        if key in seen:
            continue
        seen.add(key)
        unique.append(candidate)
    return unique


def read_api_key_from_store(path: Path | str, name: str = API_KEY_ENV) -> str:
    """读取凭据库 ``refs`` 段里的密钥；读不到/格式不认识都返回空串（不抛异常）。"""
    target = Path(path)
    if not target.is_file():
        return ""
    try:
        import yaml  # noqa: PLC0415 - 延迟导入，保持本模块可在极简环境里被 import
    except ImportError:  # pragma: no cover - 正常安装都带 pyyaml
        return ""
    try:
        data = yaml.safe_load(target.read_text(encoding="utf-8", errors="replace"))
    except Exception:  # noqa: BLE001 - 凭据文件损坏不应让 Agent 启动直接崩
        return ""
    if not isinstance(data, dict):
        return ""
    refs = data.get("refs")
    if not isinstance(refs, dict):
        return ""
    value = refs.get(name)
    if not isinstance(value, str):
        return ""
    value = value.strip()
    # 过滤明显的占位符/空值，避免把坏值当成可用密钥传下去
    if len(value) < 12 or value.lower() in {"changeme", "your-api-key"}:
        return ""
    return value


def resolve_api_key(home: str | Path | None = None) -> tuple[str, str]:
    """返回 ``(key, source)``；环境变量优先，其次凭据库。都没有时返回 ``("", "")``。"""
    injected = os.environ.get(API_KEY_ENV, "").strip()
    if injected:
        return injected, "env"
    for candidate in credential_store_candidates(home):
        key = read_api_key_from_store(candidate)
        if key:
            return key, str(candidate)
    return "", ""


def ensure_api_key_env(env: dict[str, str], home: str | Path | None = None) -> str:
    """``env`` 里没有密钥时从凭据库补上；返回来源（``""`` 表示没找到）。"""
    if env.get(API_KEY_ENV, "").strip():
        return "env"
    key, source = resolve_api_key(home)
    if key:
        env[API_KEY_ENV] = key
    return source
