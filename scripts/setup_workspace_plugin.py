"""Deploy word_craft MCP + Skill into a target workspace for Antigravity, Codex, or DeepSeek Harness."""

from __future__ import annotations

import argparse
import json
import re
import shutil
import sys
from pathlib import Path


def _find_venv_python(repo_root: Path) -> Path:
    for rel in (".venv/Scripts/python.exe", ".venv/bin/python"):
        cand = repo_root / rel
        if cand.exists():
            return cand
    raise FileNotFoundError(
        f"Could not find virtualenv python under {repo_root / '.venv'}.\n"
        "Create it first with: py -3.12 -m venv .venv && .\\.venv\\Scripts\\python.exe -m pip install -e .[dev]"
    )


def _deploy_antigravity(repo_root: Path, target_ws: Path, venv_python: Path) -> None:
    plugin_dir = target_ws / ".agents" / "plugins" / "word-craft"
    skill_dst = plugin_dir / "skills" / "word-craft" / "SKILL.md"
    skill_dst.parent.mkdir(parents=True, exist_ok=True)

    plugin_meta = {
        "name": "word-craft",
        "author": "BYcoding",
        "repository": "https://github.com/BYCompute/word_craft",
    }
    (plugin_dir / "plugin.json").write_text(
        json.dumps(plugin_meta, indent=2, ensure_ascii=False) + "\n", encoding="utf-8"
    )
    cfg = {
        "mcpServers": {
            "word-craft": {
                "command": venv_python.as_posix(),
                "args": ["-m", "word_craft.server"],
                "env": {
                    "PYTHONIOENCODING": "utf-8",
                    "PYTHONUTF8": "1",
                },
            }
        }
    }
    (plugin_dir / "mcp_config.json").write_text(
        json.dumps(cfg, indent=2, ensure_ascii=False) + "\n", encoding="utf-8"
    )
    skill_src = repo_root / "skills" / "word-craft" / "SKILL.md"
    if skill_src.resolve() != skill_dst.resolve():
        shutil.copy2(skill_src, skill_dst)
    print(f"[antigravity] Deployed plugin to {plugin_dir}")


def _deploy_codex(repo_root: Path, target_ws: Path, venv_python: Path) -> None:
    codex_dir = target_ws / ".codex"
    skill_dst = codex_dir / "skills" / "word-craft" / "SKILL.md"
    skill_dst.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(repo_root / "skills" / "word-craft" / "SKILL.md", skill_dst)

    toml_path = codex_dir / "config.toml"
    existing = toml_path.read_text(encoding="utf-8") if toml_path.exists() else ""

    parts: list[str] = []
    if existing.strip():
        parts.append(existing.rstrip())

    if not re.search(r"(?m)^\[features\]\s*$", existing):
        parts.append("[features]\nskills = true")
    elif not re.search(r"(?m)^skills\s*=\s*true\s*$", existing):
        parts.append("# Ensure skills = true is enabled under [features]")

    server_block = (
        "[mcp_servers.word-craft]\n"
        f'command = "{venv_python.as_posix()}"\n'
        'args = ["-m", "word_craft.server"]\n'
        "startup_timeout_sec = 60\n"
        "tool_timeout_sec = 120\n\n"
        "[mcp_servers.word-craft.env]\n"
        'PYTHONIOENCODING = "utf-8"\n'
        'PYTHONUTF8 = "1"'
    )
    if re.search(r"(?m)^\[mcp_servers\.word-craft\]\s*$", existing):
        print(f"[codex] [mcp_servers.word-craft] already exists in {toml_path} (kept existing)")
    else:
        parts.append(server_block)
        toml_path.write_text("\n\n".join(parts) + "\n", encoding="utf-8")
        print(f"[codex] Updated {toml_path}")

    print(f"[codex] Copied skill to {skill_dst}")


def _deploy_deepseek_harness(repo_root: Path, target_ws: Path, venv_python: Path) -> None:
    target_ws.mkdir(parents=True, exist_ok=True)
    yml_path = target_ws / "cordis.patch.word-craft.yml"
    content = (
        "- insert:\n"
        "    - id: word-craft-mcp\n"
        "      name: '@deepseek-ai/dsh-mcp-client'\n"
        "      config:\n"
        "        serverName: word_craft\n"
        "        transport: stdio\n"
        f"        command: {venv_python.as_posix()}\n"
        "        args:\n"
        "          - -m\n"
        "          - word_craft.server\n"
        f"        cwd: {repo_root.resolve().as_posix()}\n"
        "        env:\n"
        "          PYTHONIOENCODING: utf-8\n"
        "          PYTHONUTF8: '1'\n"
        "        toolCallTimeoutMs: 120000\n"
        "        startupTimeoutMs: 60000\n"
        "        failOnStartupError: true\n"
    )
    yml_path.write_text(content, encoding="utf-8")
    print(f"[deepseek-harness] Wrote patch snippet to {yml_path}")
    print(
        "[deepseek-harness] Merge into $DSH_HOME/cordis.patch.yml "
        "(or $DSH_HOME/profiles/web/cordis.patch.yml) or add via Settings -> Plugins -> MCP."
    )


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Deploy word_craft MCP server & Skill into a workspace."
    )
    parser.add_argument(
        "--client",
        choices=("antigravity", "codex", "deepseek-harness", "all"),
        default="antigravity",
        help="Target AI client (default: antigravity).",
    )
    parser.add_argument(
        "--target-workspace",
        default=None,
        help="Target workspace directory (default: current word_craft repo root).",
    )
    args = parser.parse_args(argv)

    repo_root = Path(__file__).resolve().parent.parent
    target_ws = Path(args.target_workspace).resolve() if args.target_workspace else repo_root

    try:
        venv_python = _find_venv_python(repo_root)
    except FileNotFoundError as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1

    clients = (
        ("antigravity", "codex", "deepseek-harness") if args.client == "all" else (args.client,)
    )
    for client in clients:
        if client == "antigravity":
            _deploy_antigravity(repo_root, target_ws, venv_python)
        elif client == "codex":
            _deploy_codex(repo_root, target_ws, venv_python)
        elif client == "deepseek-harness":
            _deploy_deepseek_harness(repo_root, target_ws, venv_python)

    print(f"Verified venv python: {venv_python.as_posix()} -m word_craft.server")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
