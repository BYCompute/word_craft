"""Generate the local workspace plugin mcp_config.json pointing to this repo's .venv."""

from __future__ import annotations

import json
import sys
from pathlib import Path


def main() -> int:
    repo_root = Path(__file__).resolve().parent.parent
    venv_python = repo_root / ".venv" / "Scripts" / "python.exe"
    if not venv_python.exists():
        # Fallback for POSIX-style venv path
        alt = repo_root / ".venv" / "bin" / "python"
        if alt.exists():
            venv_python = alt
        else:
            print(
                f"ERROR: Could not find virtualenv python under {repo_root / '.venv'}.\n"
                "Create it first with: python -m venv .venv && .venv/Scripts/python.exe -m pip install -e .[dev]",
                file=sys.stderr,
            )
            return 1

    plugin_dir = repo_root / ".agents" / "plugins" / "word-craft"
    plugin_dir.mkdir(parents=True, exist_ok=True)
    cfg_path = plugin_dir / "mcp_config.json"

    config = {
        "mcpServers": {
            "word-craft": {
                "command": venv_python.as_posix(),
                "args": ["-m", "word_craft.server"],
            }
        }
    }
    cfg_path.write_text(json.dumps(config, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    print(f"Wrote {cfg_path}")
    print(f"Command: {venv_python.as_posix()} -m word_craft.server")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
