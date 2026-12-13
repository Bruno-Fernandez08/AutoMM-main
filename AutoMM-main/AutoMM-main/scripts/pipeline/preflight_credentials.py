r"""启动前自检：确认嵌套 dsh headless 既能找到 CLI，也能真正调用到模型。

为什么需要它
------------
双击桌面快捷方式启动的进程继承的是 **explorer 的用户环境**，其中通常没有 ``DSH_HOME``。
而嵌套的 ``dsh --profile headless`` 靠 ``$DSH_HOME`` 找凭据、找 profile、找默认模型；
home 指错（例如指向换装前的旧 harness 目录）时会**立刻**失败，daemon 的每个 agent 调用
都跟着失败并反复重试，整题空转。

2026-10-02 实机事故正是这一条：DSH Desktop 换装后，旧 home
``%APPDATA%\dsh-desktop\harness`` 里的 ``settings.yaml`` 模型目录被新版 CLI 直接拒绝：

    dsh: UNKNOWN: llm-deepseek: text-only catalog model "deepseek-v4-flash-vision-exp"
    cannot declare image request limits

而 DSH Desktop 实际在用的 ``~/.dsh`` 一切正常（默认模型 ``deepseek-flash``）。所以本探针
不只检查「文件在不在」，而是**实测一次真实调用**，并把解析到的默认模型打印出来 ——
「接的是哪个模型」要有机器证据，不能靠猜。

用法::

    .\.venv\Scripts\python.exe scripts\pipeline\preflight_credentials.py
    .\.venv\Scripts\python.exe scripts\pipeline\preflight_credentials.py --home "$env:USERPROFILE\.dsh" --json

退出码：0 = 可用；2 = 不可用（stderr 给出原因）。
"""

from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "scripts"))

PROMPT = '只输出 JSON 对象 {"preflight":"ok"}，不要任何解释'
PROBE_TIMEOUT_SECONDS = 240
DUMP_TIMEOUT_SECONDS = 120


def resolve_dsh(explicit: str = "") -> str:
    """定位 dsh CLI：显式 → 现场发现（含 DSH Desktop 自带 CLI）→ PATH。"""
    if explicit:
        return explicit
    injected = os.environ.get("DSH_CLI_PATH", "").strip()
    if injected and Path(injected).is_file():
        return injected
    try:
        from automm.dsh_cli import find_dsh_cli  # noqa: PLC0415 - 延迟导入，保持本脚本可独立运行
    except ImportError:
        find_dsh_cli = None  # type: ignore[assignment]
    if find_dsh_cli is not None:
        found = find_dsh_cli()
        if found is not None:
            return found.path
    return shutil.which("dsh") or ""


def default_home_candidates() -> list[Path]:
    """候选 DSH_HOME：当前环境变量 → 新版默认 ``~/.dsh`` → 旧版 harness 目录。"""
    candidates: list[Path] = []
    if os.environ.get("DSH_HOME", "").strip():
        candidates.append(Path(os.environ["DSH_HOME"].strip()))
    home = os.environ.get("USERPROFILE", "") or str(Path.home())
    candidates.append(Path(home) / ".dsh")
    appdata = os.environ.get("APPDATA", "")
    if appdata:
        candidates.append(Path(appdata) / "dsh-desktop" / "harness")
    return candidates


def resolve_home(explicit: str = "") -> Path | None:
    if explicit:
        return Path(explicit)
    candidates = default_home_candidates()
    for candidate in candidates:
        if (candidate / "profiles").is_dir():
            return candidate
    return candidates[0] if candidates else None


def probe_model_default(dsh: str, home: Path) -> tuple[str, str]:
    """跑一次 ``--dump-config`` 解析默认模型（不发模型请求）；返回 ``(model, provider)``。"""
    env = dict(os.environ)
    env["DSH_HOME"] = str(home)
    try:
        result = subprocess.run(
            [dsh, "--profile", "headless", "--dump-config"],
            cwd=ROOT,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            shell=False,
            env=env,
            timeout=DUMP_TIMEOUT_SECONDS,
        )
    except (OSError, subprocess.TimeoutExpired):
        return "", ""
    if result.returncode != 0:
        return "", ""
    text = result.stdout or ""
    block = re.search(
        r"-\s*id:\s*agent-default-model\b(.*?)(?=\n\s*-\s*id:|\Z)",
        text,
        flags=re.DOTALL,
    )
    if not block:
        return "", ""
    segment = block.group(1)
    model = re.search(r"^\s*model:\s*(\S+)\s*$", segment, flags=re.MULTILINE)
    provider = re.search(r"^\s*provider:\s*(\S+)\s*$", segment, flags=re.MULTILINE)
    return (model.group(1) if model else "", provider.group(1) if provider else "")


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="启动前自检：嵌套 dsh headless 能否真正调用到模型")
    parser.add_argument("--home", default="", help="要实测的 DSH_HOME（默认按候选顺序取第一个）")
    parser.add_argument("--dsh", default="", help="要实测的 dsh CLI 路径（默认自动发现）")
    parser.add_argument("--json", action="store_true", help="只输出一行 JSON（供启动器解析）")
    parser.add_argument("--timeout", type=float, default=PROBE_TIMEOUT_SECONDS, help="真实调用超时（秒）")
    args = parser.parse_args(argv)

    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")

    payload: dict[str, object] = {"ok": False, "home": "", "dsh": "", "version": "", "model": "", "error": ""}

    def finish(code: int) -> int:
        if args.json:
            print(json.dumps(payload, ensure_ascii=False))
        return code

    def fail(message: str) -> int:
        """人类模式把原因写 stdout（启动器直接展示）；JSON 模式写 stderr 留证据。"""
        payload["error"] = message
        if args.json:
            print(f"[失败] {message}", file=sys.stderr)
        else:
            print(f"[失败] {message}")
        return finish(2)

    executable = resolve_dsh(args.dsh)
    if not executable:
        return fail(
            "找不到 dsh CLI。请运行 scripts\\automm\\dsh_cli.py 查看逐条候选诊断"
            "（DSH Desktop 换装/搬家后 %APPDATA%\\npm\\dsh.cmd 可能是悬空壳）。"
        )
    payload["dsh"] = executable

    try:
        from automm.dsh_cli import probe_cli  # noqa: PLC0415 - 延迟导入
    except ImportError:
        probe_cli = None  # type: ignore[assignment]
    if probe_cli is not None:
        ok, version, error = probe_cli(executable)
        if not ok:
            return fail(f"dsh CLI 不可用（{executable}）：{error}")
        payload["version"] = version

    home = resolve_home(args.home)
    if home is None:
        return fail("无法确定 DSH_HOME 候选目录。")
    payload["home"] = str(home)

    if not args.json:
        print("=" * 74)
        print("凭据连通性自检（嵌套 dsh headless）")
        print("=" * 74)
        print(f"dsh CLI   : {executable}")
        if payload["version"]:
            print(f"版本      : {payload['version']}")
        print(f"DSH_HOME  : {home}")
        cred = home / ".credentials.yaml"
        print(f"凭据文件  : {cred}  存在={cred.is_file()}")

    if not (home / "profiles").is_dir():
        return fail(f"{home} 下没有 profiles\\ 目录，不是有效的 DSH_HOME。")
    cred = home / ".credentials.yaml"
    if not cred.is_file() or "DEEPSEEK_API_KEY" not in cred.read_text(encoding="utf-8", errors="replace"):
        payload["error"] = f"{cred} 里没有 DEEPSEEK_API_KEY"
        print(f"[警告] {payload['error']}", file=sys.stderr)

    env = dict(os.environ)
    env["DSH_HOME"] = str(home)
    env.setdefault("DSH_TOOLS_MODE", "native")
    env.setdefault("DSH_PERMISSION_MODE", "danger-full-access")

    # 0.2.1 起 headless 的 deepseek-official 路由只认启动环境里的 DEEPSEEK_API_KEY。
    # 密钥通常就在下面这个凭据库的 refs 段里（桌面版 Models 页写入），必须放回环境变量。
    api_key_source = ""
    try:
        from automm.dsh_credentials import ensure_api_key_env  # noqa: PLC0415 - 延迟导入

        api_key_source = ensure_api_key_env(env, home=home)
    except ImportError:  # pragma: no cover - 极简环境
        api_key_source = "env" if env.get("DEEPSEEK_API_KEY") else ""
    payload["api_key_source"] = api_key_source or "missing"
    if not api_key_source:
        warning = "启动环境与凭据库里都没有 DEEPSEEK_API_KEY，headless 调用很可能会 MISSING_CREDENTIAL"
        payload.setdefault("warnings", []).append(warning)
        print(f"[警告] {warning}", file=sys.stderr)

    try:
        result = subprocess.run(
            [executable, "--profile", "headless", PROMPT],
            cwd=ROOT,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            shell=False,
            env=env,
            timeout=args.timeout,
        )
    except subprocess.TimeoutExpired:
        return fail(f"探测超时（{args.timeout:.0f}s）")
    except OSError as exc:
        return fail(f"无法执行 dsh：{exc}")

    if result.returncode != 0:
        tail = (result.stderr or result.stdout or "").strip()[-800:]
        print(f"[失败] dsh headless 退出码 {result.returncode}", file=sys.stderr)
        print(f"        {tail}", file=sys.stderr)
        if "MISSING_CREDENTIAL" in tail:
            print("", file=sys.stderr)
            print("原因：嵌套 dsh 找不到 API 凭据。修复方式任选其一：", file=sys.stderr)
            print(f"  1) 让启动器把 DSH_HOME 指向真正有凭据的目录（当前实测：{home}）", file=sys.stderr)
            print("  2) 或在启动环境里导出 DEEPSEEK_API_KEY", file=sys.stderr)
            print("  3) 或运行一次 `dsh web` 并在 Models 页面写入密钥", file=sys.stderr)
        payload["error"] = tail
        return finish(2)

    text = (result.stdout or "").strip().replace("\n", " ")
    model, provider = probe_model_default(executable, home)
    payload["ok"] = True
    payload["model"] = model
    payload["provider"] = provider
    payload["response"] = text[:200]

    if args.json:
        return finish(0)
    if model:
        print(f"默认模型  : {model}" + (f"（provider={provider}）" if provider else ""))
    print(f"[OK] 模型可用；返回：{text[:120]}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
