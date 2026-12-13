"""定位（必要时修复）dsh CLI —— DSH Desktop 换装/搬家后的断链自愈。

为什么需要这个模块
------------------
AutoMM 的每个 Agent 都是一次 ``dsh --profile headless "<task>"``。这个 CLI 由 DSH Desktop
提供，而它的位置在换装过程中变过形态：

* 旧装法（2026-09，本仓库首版据此实现）：``<install>\\resources\\app\\node_modules\\@deepseek-ai\\dsh\\lib\\bin.js``
  —— 普通 ``node`` 就能跑；启动器据此在 ``%APPDATA%\\npm\\dsh.cmd`` 写转发壳，
  ``$DSH_HOME\\profiles\\node_modules\\@deepseek-ai\\*`` 也是指向它的 junction。
* 新装法：应用代码打进 ``resources\\app.asar``，**只有 Electron 能读 asar**（普通 node 读不了），
  唯一可用入口是 ``<install>\\resources\\runtime\\cli\\bin\\dsh.cmd``：

  .. code-block:: bat

     set "ELECTRON_RUN_AS_NODE=1"
     "<install>\\DeepSeek Harness.exe" --expose-internals
       "...\\app.asar\\dsh\\node_modules\\@deepseek-ai\\dsh-desktop-host\\lib\\cli.js" %*

实机事故（2026-10-02）：安装目录被改名成「新建文件夹」后，旧的转发壳与全部 junction 一起悬空，
``dsh --version`` 报 ``MODULE_NOT_FOUND``，AutoMM 于是停在「模型凭据不可用」——
用户看到的现象就是**桌面版全自动建模接不到模型**。

结论：**绝不写死安装路径**。每次需要时重新发现一个「真的能跑起来」的 dsh
（用 ``dsh --version`` 实测，而不是只看文件存在），并把 ``%APPDATA%\\npm\\dsh.cmd``
刷新成指向它；发现失败时给出逐条候选的诊断，而不是一句「找不到 CLI」。

写转发壳这一步有两条路：:func:`sync_shim` 直接写；若调用方的 python 被限制在工作区内
（DSH 沙箱的 pwsh 工具下就是如此），则用 ``--emit-shim`` 打印内容，由启动器在
PowerShell 侧落盘 —— 内容模板始终只有 :func:`shim_content` 一份。
"""

from __future__ import annotations

import argparse
import json
import os
import shutil
import subprocess
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Iterable, Sequence

# 探测单项超时。首次启动 Electron 形态的 CLI 可能要几秒；给足余量但不至于卡死启动器。
VERSION_TIMEOUT_SECONDS = 90.0

# app 自带 CLI 与新形态（asar）相对安装根的路径。
APP_CLI_RELATIVE = Path("resources/runtime/cli/bin/dsh.cmd")
# 旧形态：解包目录里的 CLI 入口（普通 node 可跑）。
LEGACY_CLI_RELATIVE = Path("resources/app/node_modules/@deepseek-ai/dsh/lib/bin.js")
# 全局 npm 安装形态的入口（`npm i -g @deepseek-ai/dsh`）。
NPM_GLOBAL_CLI_RELATIVE = Path("node_modules/@deepseek-ai/dsh/lib/bin.js")

# 相对每个安装根，最多向下找几层（"", "*/", "*/*/", "*/*/*/"）。
MAX_SEARCH_DEPTH = 3

_CACHED: "DshCli | None" = None
_CACHE_VALID = False
_LAST_RESULTS: list["ProbeResult"] = []


@dataclass(frozen=True)
class DshCli:
    """一个实测可用的 dsh CLI。"""

    path: str
    version: str
    source: str

    def as_dict(self) -> dict[str, Any]:
        return {"path": self.path, "version": self.version, "source": self.source}


@dataclass(frozen=True)
class ProbeResult:
    """一次 CLI 探测的结果（成功或失败都留证据）。"""

    path: str
    source: str
    ok: bool
    version: str = ""
    error: str = ""

    def as_dict(self) -> dict[str, Any]:
        data: dict[str, Any] = {"path": self.path, "source": self.source, "ok": self.ok}
        if self.version:
            data["version"] = self.version
        if self.error:
            data["error"] = self.error
        return data


@dataclass(frozen=True)
class ShimSync:
    """转发壳刷新结果。``error`` 非空表示这次没能写盘（例如被文件权限挡住）。"""

    path: str
    changed: bool
    error: str = ""

    def as_dict(self) -> dict[str, Any]:
        data: dict[str, Any] = {"path": self.path, "changed": self.changed}
        if self.error:
            data["error"] = self.error
        return data


# --------------------------------------------------------------------------- 探测 / 缓存
def probe_cli(path: Path | str, *, timeout: float = VERSION_TIMEOUT_SECONDS) -> tuple[bool, str, str]:
    """跑一次 ``<path> --version``：返回 ``(ok, version, error)``。

    只看文件存在是不够的 —— 悬空的转发壳、指向已删除 junction 的 shim 都存在且不可用。
    """
    target = str(path)
    if not target:
        return False, "", "路径为空"
    if not Path(target).exists():
        return False, "", "文件不存在"
    try:
        result = subprocess.run(
            [target, "--version"],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            shell=False,
            check=False,
            timeout=timeout,
        )
    except subprocess.TimeoutExpired:
        return False, "", f"探测超时（{timeout:.0f}s）"
    except OSError as exc:
        return False, "", f"无法执行：{exc}"
    text = "\n".join(part for part in ((result.stdout or "").strip(), (result.stderr or "").strip()) if part)
    lines = [line.strip() for line in text.splitlines() if line.strip()]
    if result.returncode != 0:
        return False, "", (lines[0] if lines else f"退出码 {result.returncode}")
    if not lines:
        # 退出码 0 但没有任何输出：同样是坏壳（旧启动器正是被这种情况骗过）
        return False, "", "退出码 0 但没有版本输出（转发壳可能指向失效目标）"
    return True, lines[0][:200], ""


def clear_cache() -> None:
    """清掉进程内缓存（测试与「换装后立刻重发现」用）。"""
    global _CACHED, _CACHE_VALID
    _CACHED = None
    _CACHE_VALID = False


def last_results() -> list[ProbeResult]:
    """最近一次发现过程逐条候选的结果（供诊断打印）。"""
    return list(_LAST_RESULTS)


# --------------------------------------------------------------------------- 候选枚举
def appdata_npm_shim() -> Path:
    """AutoMM 维护的转发壳路径（在用户 PATH 中）。"""
    appdata = os.environ.get("APPDATA", "")
    if appdata:
        return Path(appdata) / "npm" / "dsh.cmd"
    return Path.home() / "AppData" / "Roaming" / "npm" / "dsh.cmd"


def registry_cli_dir() -> Path | None:
    """DSH Desktop 自己登记的 CLI 目录（HKCU\\Software\\DeepSeekHarness\\Command）。

    应用在「把命令装进 PATH」时会写这个键；有它就不必搜索文件系统。
    """
    if sys.platform != "win32":
        return None
    try:
        import winreg  # noqa: PLC0415 - 仅 Windows 需要
    except ImportError:  # pragma: no cover - 非 Windows
        return None
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\DeepSeekHarness\Command") as key:
            value, _ = winreg.QueryValueEx(key, "Directory")
    except OSError:
        return None
    text = str(value or "").strip()
    return Path(text) if text else None


def install_roots() -> list[Path]:
    """可能藏着 DSH Desktop 安装根目录的地方（只做浅层枚举）。

    实机教训：DSH Desktop 的便携版会落在**桌面**（安装包解压到桌面后可能被改名，
    例如 ``桌面\\新建文件夹``、``桌面\\DeepSeek``），而 OneDrive 会把桌面重定向到
    ``<用户>\\OneDrive\\Desktop``。所以桌面两处都要搜；再把用户主目录与
    ``%LOCALAPPDATA%`` 本身算上，覆盖 ``C:\\Users\\<user>\\<任意名>`` 这种手动位置。
    """
    roots: list[Path] = []
    local = os.environ.get("LOCALAPPDATA", "")
    if local:
        roots.append(Path(local) / "Programs")
        roots.append(Path(local))
    for name in ("PROGRAMFILES", "PROGRAMFILES(X86)"):
        value = os.environ.get(name, "")
        if value:
            roots.append(Path(value))
    home = os.environ.get("USERPROFILE", "") or str(Path.home())
    roots.append(Path(home) / "Desktop")
    roots.append(Path(home) / "Downloads")
    roots.append(Path(home))
    onedrive = os.environ.get("OneDrive", "")
    if onedrive:
        roots.append(Path(onedrive) / "Desktop")
    roots.append(Path(home) / "OneDrive" / "Desktop")
    appdata = os.environ.get("APPDATA", "")
    if appdata:
        roots.append(Path(appdata) / "dsh-desktop")
    seen: set[str] = set()
    unique: list[Path] = []
    for root in roots:
        key = str(root).lower()
        if key in seen:
            continue
        seen.add(key)
        if root.is_dir():
            unique.append(root)
    return unique


def _depth_prefixes() -> list[str]:
    return [""] + [("*/" * (level + 1)) for level in range(MAX_SEARCH_DEPTH)]


def find_installed_clis(roots: Iterable[Path] | None = None) -> list[tuple[str, Path]]:
    """在安装根里浅层搜索 app 自带 CLI 与旧形态入口。

    返回 ``(source, path)``，source 形如 ``app-cli`` / ``legacy``。
    命中「路径里带 dsh/deepseek」的候选优先，以便尽量少探测就成功。
    """
    search_roots = list(roots) if roots is not None else install_roots()
    found: list[tuple[str, Path]] = []
    seen: set[str] = set()

    def add(source: str, path: Path) -> None:
        key = str(path).lower()
        if key in seen or not path.is_file():
            return
        seen.add(key)
        found.append((source, path))

    patterns: list[tuple[str, Path]] = [("app-cli", APP_CLI_RELATIVE), ("legacy", LEGACY_CLI_RELATIVE)]
    for root in search_roots:
        for prefix in _depth_prefixes():
            for source, relative in patterns:
                pattern = prefix + relative.as_posix()
                try:
                    matches = list(root.glob(pattern))
                except OSError:
                    continue
                for match in matches:
                    add(source, match)

    def rank(item: tuple[str, Path]) -> tuple[int, int, str]:
        source, path = item
        text = str(path).lower()
        # app-cli 优先（新形态唯一可用入口）；路径含产品名的优先；其余按字典序稳定排序
        source_rank = 0 if source == "app-cli" else 1
        name_rank = 0 if ("dsh" in text or "deepseek" in text) else 1
        return (source_rank, name_rank, text)

    found.sort(key=rank)
    return found


def path_cli_candidates(*, shim_path: Path | None = None) -> list[tuple[str, Path]]:
    """PATH 里的 dsh（排除 AutoMM 自己的转发壳，避免自我递归）。"""
    shim = (shim_path or appdata_npm_shim())
    shim_key = str(shim).lower()
    candidates: list[tuple[str, Path]] = []
    found = shutil.which("dsh")
    if found and str(Path(found)).lower() != shim_key:
        candidates.append(("path", Path(found)))
    npm_bin = shim.parent
    for suffix in (".cmd", ".bat", ".exe", ".ps1"):
        candidate = npm_bin / ("dsh" + suffix)
        if str(candidate).lower() == shim_key:
            continue
        if candidate.is_file():
            candidates.append(("npm-global", candidate))
    for relative in (NPM_GLOBAL_CLI_RELATIVE,):
        candidate = npm_bin / relative
        if candidate.is_file():
            candidates.append(("npm-global-legacy", candidate))
    return candidates


def iter_candidates(
    *,
    extra_candidates: Iterable[Path] = (),
    search_roots: Iterable[Path] | None = None,
    shim_path: Path | None = None,
) -> list[tuple[str, Path]]:
    """按「最可能可用」顺序给出全部候选。"""
    ordered: list[tuple[str, Path]] = []
    seen: set[str] = set()

    def add(source: str, path: Path) -> None:
        key = str(path).lower()
        if key in seen:
            return
        seen.add(key)
        ordered.append((source, path))

    for extra in extra_candidates:
        add("explicit", Path(extra))
    owned = registry_cli_dir()
    if owned:
        add("registry", owned / "dsh.cmd")
    for source, path in find_installed_clis(search_roots):
        add(source, path)
    for source, path in path_cli_candidates(shim_path=shim_path):
        add(source, path)
    return ordered


# --------------------------------------------------------------------------- 发现 / 修复
def find_dsh_cli(
    *,
    extra_candidates: Iterable[Path] = (),
    search_roots: Iterable[Path] | None = None,
    shim_path: Path | None = None,
    timeout: float = VERSION_TIMEOUT_SECONDS,
    use_cache: bool = True,
) -> DshCli | None:
    """返回第一个实测可用的 dsh CLI；都不可用返回 ``None``（诊断见 :func:`last_results`）。"""
    global _CACHED, _CACHE_VALID, _LAST_RESULTS
    if use_cache and _CACHE_VALID:
        return _CACHED

    results: list[ProbeResult] = []
    winner: DshCli | None = None
    for source, path in iter_candidates(
        extra_candidates=extra_candidates, search_roots=search_roots, shim_path=shim_path
    ):
        ok, version, error = probe_cli(path, timeout=timeout)
        results.append(ProbeResult(path=str(path), source=source, ok=ok, version=version, error=error))
        if ok:
            winner = DshCli(path=str(path), version=version, source=source)
            break

    _LAST_RESULTS = results
    if use_cache:
        _CACHED = winner
        _CACHE_VALID = True
    return winner


def shim_content(cli_path: Path | str) -> str:
    """生成转发壳内容（CRLF；非 ASCII 路径靠首行的 ``chcp 65001`` 兜住）。

    编码契约（踩过坑，别改）：DSH Desktop 的安装目录名可能是中文（本机是「新建文件夹」），
    而 ``cmd.exe`` 逐行按**当前代码页**解析 ``.cmd``。所以壳必须
    1) 写成 **UTF-8 无 BOM**（BOM 会让第一行解析失败，PS 的 ``-Encoding UTF8`` 会加 BOM）；
    2) 第一行之后立刻 ``chcp 65001``，让后续含中文路径的行按 UTF-8 解码
       —— 与 ``launch_harness.ps1`` 生成 ``daemon_window.cmd`` 用的是同一招。
    """
    header = (
        "@echo off\r\n"
        "chcp 65001 >nul 2>&1\r\n"
        "rem Generated by AutoMM scripts\\automm\\dsh_cli.py; do not edit by hand.\r\n"
    )
    target = Path(cli_path)
    if target.suffix.lower() == ".js":
        node = shutil.which("node") or "node"
        return header + f'"{node}" "{target}" %*\r\n'
    return header + f'"{target}" %*\r\n'


def sync_shim(cli: DshCli | Path | str, shim_path: Path | None = None) -> ShimSync:
    """把 ``%APPDATA%\\npm\\dsh.cmd`` 刷新成指向 ``cli``。

    写盘失败（例如宿主把 python 限制在工作区内）不抛异常，而是把原因放进 ``error``：
    调用方可以退回到「用 PowerShell 写」这条路 —— `launch_harness.ps1` 就是这么做的，
    内容模板仍由本模块的 :func:`shim_content` 提供，避免两处各写一份。
    """
    cli_path = Path(cli.path) if isinstance(cli, DshCli) else Path(cli)
    shim = Path(shim_path) if shim_path else appdata_npm_shim()
    if str(cli_path).lower() == str(shim).lower():
        return ShimSync(path=str(shim), changed=False, error="拒绝把转发壳指向它自己（会造成无限递归）")
    content = shim_content(cli_path)
    existing = ""
    if shim.is_file():
        try:
            existing = shim.read_text(encoding="utf-8", errors="replace")
        except OSError:
            existing = ""

    def normalize(text: str) -> str:
        return text.replace("\r\n", "\n").strip().lower()

    if normalize(existing) == normalize(content):
        return ShimSync(path=str(shim), changed=False)
    try:
        shim.parent.mkdir(parents=True, exist_ok=True)
        shim.write_text(content, encoding="utf-8", newline="")
    except OSError as exc:
        return ShimSync(path=str(shim), changed=False, error=f"写入失败：{exc}")
    return ShimSync(path=str(shim), changed=True)


# --------------------------------------------------------------------------- CLI 入口
def _payload(
    cli: DshCli | None,
    *,
    shim: ShimSync | None = None,
    shim_path: Path | None = None,
) -> dict[str, Any]:
    data: dict[str, Any] = {
        "ok": cli is not None,
        "candidates": [item.as_dict() for item in last_results()],
    }
    if cli is not None:
        data["cli"] = cli.as_dict()
    if shim is not None:
        data["shim"] = shim.as_dict()
    elif shim_path is not None:
        data["shim"] = {"path": str(shim_path), "changed": False}
    return data


def _print_human(payload: dict[str, Any]) -> None:
    cli = payload.get("cli")
    if cli:
        print(f"dsh CLI   : {cli['path']}")
        print(f"版本      : {cli['version']}")
        print(f"来源      : {cli['source']}")
    shim = payload.get("shim")
    if shim:
        if shim.get("error"):
            print(f"转发壳    : {shim['path']}（未更新：{shim['error']}）")
        else:
            state = "已更新" if shim.get("changed") else "已是最新"
            print(f"转发壳    : {shim['path']}（{state}）")
    if payload.get("ok"):
        return
    print("[失败] 没有找到可用的 dsh CLI。逐条候选：")
    for item in payload.get("candidates", []):
        print(f"  - [{item['source']}] {item['path']}  -> {item.get('error') or '不可用'}")
    print()
    print("修复方式：")
    print("  1) 确认 DSH Desktop（DeepSeek Harness）仍在本机；本模块会自动搜索")
    print("     %LOCALAPPDATA%\\Programs、Program Files、桌面、下载目录下的")
    print("     resources\\runtime\\cli\\bin\\dsh.cmd。")
    print("  2) 若应用被改名/搬家到别处，可直接指定：")
    print("     .\\.venv\\Scripts\\python.exe scripts\\automm\\dsh_cli.py --repair \\")
    print("         --extra \"<安装根>\\resources\\runtime\\cli\\bin\\dsh.cmd\"")
    print("  3) 或运行一次 `dsh web`，在应用里执行「把 dsh 命令装进 PATH」。")


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        prog="python scripts/automm/dsh_cli.py",
        description="定位一个实测可用的 dsh CLI（并可选修复 %APPDATA%\\npm\\dsh.cmd 转发壳）。",
    )
    parser.add_argument("--repair", action="store_true", help="把转发壳刷新为指向发现的 CLI")
    parser.add_argument("--json", action="store_true", help="只输出一行 JSON（供启动器解析）")
    parser.add_argument("--shim", default="", help="自定义转发壳路径（默认 %%APPDATA%%\\npm\\dsh.cmd）")
    parser.add_argument("--extra", action="append", default=[], help="额外候选 CLI 路径（可重复）")
    parser.add_argument("--timeout", type=float, default=VERSION_TIMEOUT_SECONDS, help="单项探测超时（秒）")
    parser.add_argument(
        "--emit-shim",
        default="",
        help="输出指向该 CLI 的转发壳内容（供 PowerShell 侧写盘，避开 python 的工作区写限制）",
    )
    parser.add_argument("--out", default="", help="配合 --emit-shim：把内容写到该文件（UTF-8 无 BOM）")
    args = parser.parse_args(argv)

    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")

    if args.emit_shim:
        target = Path(args.emit_shim)
        if not target.is_file():
            print(f"[失败] 指定的 CLI 不存在：{target}", file=sys.stderr)
            return 2
        content = shim_content(target)
        if args.out:
            out = Path(args.out)
            out.parent.mkdir(parents=True, exist_ok=True)
            out.write_text(content, encoding="utf-8", newline="")
            print(str(out))
            return 0
        # 用 \n 输出，交给调用方按 CRLF 落盘
        sys.stdout.write(content.replace("\r\n", "\n"))
        return 0

    shim_path = Path(args.shim) if args.shim else appdata_npm_shim()
    cli = find_dsh_cli(
        extra_candidates=[Path(item) for item in args.extra],
        shim_path=shim_path,
        timeout=args.timeout,
        use_cache=False,
    )
    shim_result: ShimSync | None = None
    if cli is not None and args.repair:
        shim_result = sync_shim(cli, shim_path)

    payload = _payload(cli, shim=shim_result, shim_path=None if shim_result else shim_path)
    if args.json:
        print(json.dumps(payload, ensure_ascii=False))
    else:
        _print_human(payload)
    if cli is None:
        return 2
    if shim_result is not None and shim_result.error:
        return 3
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
