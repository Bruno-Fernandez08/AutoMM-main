"""dsh CLI 发现/探测/转发壳的单测（不联网、不调用真实 CLI）。"""

from __future__ import annotations

import json
import os
import stat
from pathlib import Path

import pytest
from automm import dsh_cli

pytestmark = pytest.mark.unit


def _fake_cli(directory: Path, version: str = "9.9.9-test", *, silent: bool = False, failing: bool = False) -> Path:
    """造一个假的 dsh CLI：能应答 --version（或按需要「静默」「失败」）。"""
    directory.mkdir(parents=True, exist_ok=True)
    if os.name == "nt":
        path = directory / "dsh.cmd"
        body = "@echo off\r\n"
        if failing:
            body += "exit /b 1\r\n"
        elif silent:
            body += "exit /b 0\r\n"
        else:
            body += f"echo {version}\r\n"
        path.write_text(body, encoding="ascii", newline="")
    else:
        path = directory / ("dsh" + (".failing" if failing else ".silent" if silent else ""))
        body = "#!/bin/sh\n"
        if failing:
            body += "exit 1\n"
        elif silent:
            body += "exit 0\n"
        else:
            body += f"echo {version}\n"
        path.write_text(body, encoding="ascii")
        path.chmod(path.stat().st_mode | stat.S_IEXEC | stat.S_IXGRP | stat.S_IXOTH)
    return path


@pytest.fixture(autouse=True)
def _clean_cache():
    dsh_cli.clear_cache()
    yield
    dsh_cli.clear_cache()


def test_probe_cli_rejects_missing_silent_and_failing(tmp_path: Path) -> None:
    ok, version, error = dsh_cli.probe_cli(tmp_path / "nope.cmd")
    assert not ok and not version and "不存在" in error

    silent = _fake_cli(tmp_path / "silent", silent=True)
    ok, version, error = dsh_cli.probe_cli(silent)
    assert not ok and "没有版本输出" in error, "退出码 0 但无输出必须判为坏壳（旧探测正是被它骗过）"

    failing = _fake_cli(tmp_path / "failing", failing=True)
    ok, version, error = dsh_cli.probe_cli(failing)
    assert not ok and error


def test_probe_cli_reads_version(tmp_path: Path) -> None:
    cli = _fake_cli(tmp_path / "good", version="0.2.0-rc.2")
    ok, version, error = dsh_cli.probe_cli(cli)
    assert ok and version == "0.2.0-rc.2" and not error


def test_find_dsh_cli_skips_broken_candidate(tmp_path: Path) -> None:
    """悬空的旧壳排在前面时，必须继续往后找，并留下逐条证据。"""
    broken = _fake_cli(tmp_path / "broken", failing=True)
    good = _fake_cli(tmp_path / "good", version="1.2.3")

    found = dsh_cli.find_dsh_cli(extra_candidates=[broken, good], search_roots=[], use_cache=False)
    assert found is not None and found.path == str(good) and found.version == "1.2.3"

    results = dsh_cli.last_results()
    assert [item.path for item in results] == [str(broken), str(good)]
    assert results[0].ok is False and results[1].ok is True


def test_find_dsh_cli_returns_none_when_nothing_works(tmp_path: Path) -> None:
    broken = _fake_cli(tmp_path / "broken", failing=True)
    assert dsh_cli.find_dsh_cli(extra_candidates=[broken], search_roots=[], use_cache=False) is None


def test_find_dsh_cli_cache_and_clear(tmp_path: Path) -> None:
    good = _fake_cli(tmp_path / "good")
    first = dsh_cli.find_dsh_cli(extra_candidates=[good], search_roots=[])
    assert first is not None
    good.unlink()
    assert dsh_cli.find_dsh_cli(extra_candidates=[good], search_roots=[]) is not None, "应命中进程内缓存"
    dsh_cli.clear_cache()
    assert dsh_cli.find_dsh_cli(extra_candidates=[good], search_roots=[]) is None


def test_find_installed_clis_finds_app_layout(tmp_path: Path) -> None:
    """新装法：<安装根>\\resources\\runtime\\cli\\bin\\dsh.cmd（可能隔着被改名的目录）。"""
    install = tmp_path / "Desktop" / "DSH Desktop" / "新建文件夹"
    app_cli = _fake_cli(install / "resources" / "runtime" / "cli" / "bin")

    found = dsh_cli.find_installed_clis([tmp_path / "Desktop"])
    assert found, "应能在安装根下浅层搜索到 app 自带 CLI"
    assert found[0][0] == "app-cli"
    assert Path(found[0][1]) == app_cli


def test_shim_content_handles_non_ascii_path(tmp_path: Path) -> None:
    """中文安装路径要靠首行 chcp 65001 + UTF-8(无 BOM) 才能被 cmd.exe 正确解析。"""
    cli = tmp_path / "新建文件夹" / "dsh.cmd"
    content = dsh_cli.shim_content(cli)
    assert content.startswith("@echo off\r\n")
    assert "chcp 65001" in content.splitlines()[1]
    assert content.endswith('%*\r\n')
    assert str(cli) in content


def test_shim_content_uses_node_for_legacy_js(tmp_path: Path) -> None:
    content = dsh_cli.shim_content(tmp_path / "legacy" / "lib" / "bin.js")
    assert "bin.js" in content and "%*" in content
    assert '"' in content


def test_sync_shim_writes_then_is_idempotent(tmp_path: Path) -> None:
    cli = _fake_cli(tmp_path / "good")
    shim = tmp_path / "npm" / "dsh.cmd"

    first = dsh_cli.sync_shim(cli, shim)
    assert first.changed and not first.error and shim.is_file()
    assert str(cli) in shim.read_text(encoding="utf-8")

    second = dsh_cli.sync_shim(cli, shim)
    assert not second.changed and not second.error, "内容不变时不该反复改写"


def test_sync_shim_refuses_self_reference(tmp_path: Path) -> None:
    cli = _fake_cli(tmp_path / "good")
    result = dsh_cli.sync_shim(cli, cli)
    assert result.error and "自己" in result.error


def test_sync_shim_reports_write_failure(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    """写盘被拒（沙箱把 python 限制在工作区内）时不抛异常，而是把原因带回给启动器。"""
    cli = _fake_cli(tmp_path / "good")
    shim = tmp_path / "npm" / "dsh.cmd"

    def boom(*args, **kwargs):
        raise PermissionError(13, "Permission denied")

    monkeypatch.setattr(Path, "write_text", boom)
    result = dsh_cli.sync_shim(cli, shim)
    assert not result.changed and "写入失败" in result.error


def test_emit_shim_out_writes_exact_content(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    cli = _fake_cli(tmp_path / "good")
    out = tmp_path / "runtime" / "prep" / "dsh_shim.cmd"

    assert dsh_cli.main(["--emit-shim", str(cli), "--out", str(out)]) == 0
    # 按字节比较：.cmd 必须是 CRLF，而 read_text 会把 CRLF 规整成 LF
    assert out.read_bytes() == dsh_cli.shim_content(cli).encode("utf-8")


def test_main_json_reports_failure_with_diagnostics(
    tmp_path: Path, capsys: pytest.CaptureFixture[str], monkeypatch: pytest.MonkeyPatch
) -> None:
    """全候选都不可用时：退出码 2 + JSON 里逐条列出候选与原因。"""
    monkeypatch.setattr(dsh_cli, "install_roots", lambda: [])
    monkeypatch.setattr(dsh_cli, "path_cli_candidates", lambda **kwargs: [])
    monkeypatch.setattr(dsh_cli, "registry_cli_dir", lambda: None)

    missing = tmp_path / "nope.cmd"
    code = dsh_cli.main(["--json", "--extra", str(missing)])
    captured = capsys.readouterr().out.strip().splitlines()
    assert code == 2
    payload = json.loads(captured[-1])
    assert payload["ok"] is False
    assert "cli" not in payload
    assert any(item["path"] == str(missing) for item in payload["candidates"])


def test_install_roots_searches_desktop_home_and_onedrive(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """便携版会被解压到桌面并改名（新建文件夹 / DeepSeek），OneDrive 还会重定向桌面。"""
    home = tmp_path / "home"
    (home / "Desktop").mkdir(parents=True)
    (home / "OneDrive" / "Desktop").mkdir(parents=True)
    monkeypatch.setenv("USERPROFILE", str(home))
    monkeypatch.setenv("OneDrive", str(home / "OneDrive"))
    monkeypatch.setenv("LOCALAPPDATA", str(tmp_path / "local"))
    monkeypatch.setenv("PROGRAMFILES", str(tmp_path / "programfiles"))
    monkeypatch.delenv("PROGRAMFILES(X86)", raising=False)
    monkeypatch.delenv("APPDATA", raising=False)

    roots = {str(path).lower() for path in dsh_cli.install_roots()}
    assert str(home / "Desktop").lower() in roots
    assert str(home / "OneDrive" / "Desktop").lower() in roots
    assert str(home).lower() in roots, "安装目录也可能直接放在用户主目录下"


# --------------------------------------------------------------------------- Provider 侧解析
@pytest.fixture()
def _provider(monkeypatch: pytest.MonkeyPatch):
    from automm.llm import dsh as provider_module

    provider_module.reset_executable_cache()
    monkeypatch.delenv("DSH_CLI_PATH", raising=False)
    monkeypatch.setattr(dsh_cli, "path_cli_candidates", lambda **kwargs: [])
    monkeypatch.setattr(dsh_cli, "registry_cli_dir", lambda: None)
    yield provider_module
    provider_module.reset_executable_cache()


def test_provider_skips_dangling_shim_from_path(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, _provider
) -> None:
    """PATH 上的转发壳指向已删除的旧安装时，必须继续找，而不是把它当 CLI。

    这正是 2026-10 那次「更新 DSH 后全自动建模接不到模型」的形态：
    ``shutil.which("dsh")`` 返回悬空壳，旧实现直接采信，probe 才报文件不存在。
    """
    shim = tmp_path / "npm" / "dsh.cmd"
    shim.parent.mkdir(parents=True)
    shim.write_text('@echo off\r\n"C:\\Users\\me\\Desktop\\old-install\\dsh.cmd" %*\r\n', encoding="ascii", newline="")

    install = tmp_path / "Desktop" / "DeepSeek"
    good = _fake_cli(install / "resources" / "runtime" / "cli" / "bin", version="0.3.0")

    monkeypatch.setattr(_provider.shutil, "which", lambda name: str(shim))
    monkeypatch.setattr(dsh_cli, "install_roots", lambda: [tmp_path / "Desktop"])

    provider = _provider.DshHeadlessProvider({"executable": "dsh", "profile": "headless"})
    assert provider._executable() == str(good)


def test_provider_caches_resolution_between_calls(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, _provider
) -> None:
    """每次 invoke_agent 都会新建 provider；解析结果必须跨实例复用（探测有秒级开销）。"""
    good = _fake_cli(tmp_path / "Desktop" / "DeepSeek" / "resources" / "runtime" / "cli" / "bin")
    monkeypatch.setattr(_provider.shutil, "which", lambda name: None)
    monkeypatch.setattr(dsh_cli, "install_roots", lambda: [tmp_path / "Desktop"])

    calls: list[int] = []
    real = _provider.find_dsh_cli

    def counting(*args, **kwargs):
        calls.append(1)
        return real(*args, **kwargs)

    monkeypatch.setattr(_provider, "find_dsh_cli", counting)

    first = _provider.DshHeadlessProvider({"executable": "dsh"})
    second = _provider.DshHeadlessProvider({"executable": "dsh"})
    assert first._executable() == str(good)
    assert second._executable() == str(good)
    assert len(calls) == 1, "第二次应命中进程内缓存，不再现场发现"


def test_provider_error_lists_candidates(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, _provider
) -> None:
    """一个都不通时，报错要带逐条候选，而不是一句「找不到 CLI」。"""
    monkeypatch.setattr(_provider.shutil, "which", lambda name: None)
    monkeypatch.setattr(dsh_cli, "install_roots", lambda: [])

    provider = _provider.DshHeadlessProvider({"executable": "dsh"})
    with pytest.raises(_provider.ProviderError) as excinfo:
        provider._executable()
    assert "逐条候选" in str(excinfo.value)
