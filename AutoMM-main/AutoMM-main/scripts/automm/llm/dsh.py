from __future__ import annotations

import json
import os
import re
import shutil
from pathlib import Path
from typing import Any

from ..dsh_cli import DshCli, find_dsh_cli, last_results, probe_cli
from ..dsh_credentials import ensure_api_key_env
from .base import Invocation, LLMProvider, ProviderError

# configured 值 -> 实测可用的 CLI。
# provider 每次 invoke_agent 都会重新构造，只有模块级缓存才能让探测只付一次代价
# （Electron 形态的 CLI 起一次要 1-2 秒）；缓存项在文件消失时自动失效，
# 换装/搬家后下一次调用会自动重新发现。
_RESOLVED: dict[str, DshCli] = {}


def reset_executable_cache() -> None:
    """清空 CLI 解析缓存（测试与「换装后立刻重发现」用）。"""
    _RESOLVED.clear()


class DshHeadlessProvider(LLMProvider):
    backend = "dsh_headless"

    def _configured(self) -> str:
        return str(self.config.get("executable", "dsh") or "dsh").strip() or "dsh"

    def _resolve_cli(self) -> DshCli:
        """按 显式配置 → $DSH_CLI_PATH → PATH → 现场发现 的顺序给出**实测可用**的 CLI。

        每一步都必须真的跑通 ``--version`` 才算数：只看 ``Path.is_file()`` 或
        ``shutil.which`` 会放过悬空转发壳（历史事故见模块 docstring）。
        """
        configured = self._configured()

        cached = _RESOLVED.get(configured)
        if cached is not None:
            if Path(cached.path).is_file():
                return cached
            _RESOLVED.pop(configured, None)

        extras: list[Path] = []
        absolute = Path(configured)
        if absolute.is_absolute():
            extras.append(absolute)
        injected = os.environ.get("DSH_CLI_PATH", "").strip()
        if injected:
            extras.append(Path(injected))
        on_path = shutil.which(configured)
        if on_path:
            extras.append(Path(on_path))

        discovered = find_dsh_cli(extra_candidates=extras, use_cache=False)
        if discovered is not None:
            _RESOLVED[configured] = discovered
            return discovered

        raise ProviderError(self._no_cli_message(configured))

    @staticmethod
    def _no_cli_message(configured: str) -> str:
        """全候选失败时给出逐条证据，而不是一句「找不到 CLI」。"""
        lines = [f"找不到可用的 dsh CLI（配置的 executable={configured!r}）。逐条候选："]
        results = last_results()
        if not results:
            lines.append("  - （候选为空：DSH Desktop 可能已被卸载，或搬家到搜索范围之外）")
        for item in results:
            lines.append(f"  - [{item.source}] {item.path} -> {item.error or '不可用'}")
        lines.extend(
            [
                "修复：",
                "  1) .venv\\Scripts\\python.exe scripts\\automm\\dsh_cli.py --repair",
                '  2) 若 DSH Desktop 被改名/搬家：加上 --extra "<安装根>\\resources\\runtime\\cli\\bin\\dsh.cmd"',
            ]
        )
        return "\n".join(lines)

    def _executable(self) -> str:
        """返回实测可用的 CLI 路径（测试里可直接替换成假的 ``dsh``）。"""
        return self._resolve_cli().path

    def probe(self) -> dict[str, Any]:
        executable = self._executable()
        ok, version, error = probe_cli(executable)
        if not ok:
            # 缓存里那条可能刚被换装弄坏：丢掉，下一次调用重新发现
            _RESOLVED.pop(self._configured(), None)
            raise ProviderError(f"dsh 探测失败（{executable}）：{error}")
        return {"executable": executable, "version": version}

    def prepare(self, prompt: str, output_path: Path) -> Invocation:
        profile = str(self.config.get("profile", "headless"))
        command = [self._executable(), "--profile", profile, prompt]
        env = dict(os.environ)
        env.setdefault("DSH_TOOLS_MODE", str(self.config.get("tools_mode", "native")))
        # 0.2.1 起 headless 的 deepseek-official 路由只认启动环境里的 DEEPSEEK_API_KEY；
        # 桌面版把密钥存在 $DSH_HOME\.credentials.yaml 的 refs 段，不读回环境会 MISSING_CREDENTIAL。
        ensure_api_key_env(env)
        return Invocation(command=command, stdin=None, env=env, output_path=output_path)

    def extract_response(
        self,
        invocation: Invocation,
        stdout: str,
        stderr: str,
        returncode: int,
    ) -> dict[str, Any]:
        if returncode != 0:
            detail = (stderr or stdout).strip()[-2000:]
            raise ProviderError(f"dsh headless 退出码 {returncode}：{detail}")
        text = (stdout or "").strip()
        if not text:
            raise ProviderError("dsh headless 未产生最终响应文本")
        return _parse_json_text(text)


def _parse_json_text(text: str) -> dict[str, Any]:
    """从 LLM 最终文本中稳健提取 JSON 对象。"""
    fenced = re.search(r"```(?:json)?\s*(\{.*\})\s*```", text, flags=re.DOTALL)
    if fenced:
        text = fenced.group(1)
    start, end = text.find("{"), text.rfind("}")
    if start != -1 and end != -1 and end > start:
        text = text[start:end + 1]
    try:
        value = json.loads(text)
    except json.JSONDecodeError as exc:
        raise ProviderError(f"无法解析 Agent JSON 响应：{exc}") from exc
    if not isinstance(value, dict):
        raise ProviderError("Agent 响应不是 JSON 对象")
    return value
