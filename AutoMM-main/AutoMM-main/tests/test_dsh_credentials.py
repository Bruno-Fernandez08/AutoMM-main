"""DEEPSEEK_API_KEY 解析的单测（只读临时凭据文件，不联网、不碰真实密钥）。"""

from __future__ import annotations

from pathlib import Path

import pytest

from automm import dsh_credentials

pytestmark = pytest.mark.unit

_KEY = "sk-test-0123456789abcdef"


def _store(path: Path, key: str | None = _KEY, *, text: str | None = None) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    if text is not None:
        path.write_text(text, encoding="utf-8")
        return path
    body = "version: 1\nrecords: {}\n"
    if key is not None:
        body += f"refs:\n  DEEPSEEK_API_KEY: {key}\n"
    path.write_text(body, encoding="utf-8")
    return path


@pytest.fixture(autouse=True)
def _clean_env(monkeypatch: pytest.MonkeyPatch):
    monkeypatch.delenv("DEEPSEEK_API_KEY", raising=False)
    monkeypatch.delenv("DSH_HOME", raising=False)
    yield


def test_env_wins_over_store(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    store = _store(tmp_path / "home" / ".dsh" / ".credentials.yaml")
    monkeypatch.setenv("DEEPSEEK_API_KEY", "sk-env-0123456789")
    key, source = dsh_credentials.resolve_api_key(home=store.parent)
    assert key == "sk-env-0123456789" and source == "env"


def test_reads_key_from_dsh_home_store(tmp_path: Path) -> None:
    """桌面版 Models 页把密钥写在 $DSH_HOME\\.credentials.yaml 的 refs 段。"""
    store = _store(tmp_path / "home" / ".dsh" / ".credentials.yaml")
    key, source = dsh_credentials.resolve_api_key(home=store.parent)
    assert key == _KEY
    assert source == str(store)


def test_store_without_refs_or_broken_yaml_is_ignored(tmp_path: Path) -> None:
    no_refs = _store(tmp_path / "a" / ".credentials.yaml", key=None)
    assert dsh_credentials.read_api_key_from_store(no_refs) == ""

    broken = _store(tmp_path / "b" / ".credentials.yaml", text="refs: [unclosed\n")
    assert dsh_credentials.read_api_key_from_store(broken) == "", "损坏的凭据文件不该让调用方崩"


def test_placeholder_key_rejected(tmp_path: Path) -> None:
    store = _store(tmp_path / "home" / ".dsh" / ".credentials.yaml", key="changeme")
    assert dsh_credentials.read_api_key_from_store(store) == ""


def test_ensure_api_key_env_fills_missing_key(tmp_path: Path) -> None:
    store = _store(tmp_path / "home" / ".dsh" / ".credentials.yaml")
    env: dict[str, str] = {}
    source = dsh_credentials.ensure_api_key_env(env, home=store.parent)
    assert env["DEEPSEEK_API_KEY"] == _KEY
    assert source == str(store)


def test_ensure_api_key_env_keeps_existing_value(tmp_path: Path) -> None:
    store = _store(tmp_path / "home" / ".dsh" / ".credentials.yaml")
    env = {"DEEPSEEK_API_KEY": "sk-already-0123456789"}
    assert dsh_credentials.ensure_api_key_env(env, home=store.parent) == "env"
    assert env["DEEPSEEK_API_KEY"] == "sk-already-0123456789"


def test_missing_everywhere_returns_empty(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setenv("USERPROFILE", str(tmp_path / "nohome"))
    monkeypatch.setenv("APPDATA", str(tmp_path / "noappdata"))
    key, source = dsh_credentials.resolve_api_key(home=tmp_path / "nowhere")
    assert key == "" and source == ""
