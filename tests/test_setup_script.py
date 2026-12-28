import json
import subprocess
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
SCRIPT = REPO_ROOT / "scripts" / "setup_workspace_plugin.py"


def _run_setup(*args: str) -> subprocess.CompletedProcess[str]:
    return subprocess.run(
        [sys.executable, str(SCRIPT), *args],
        capture_output=True,
        text=True,
        check=False,
    )


def test_setup_antigravity_target_workspace(tmp_path):
    res = _run_setup("--client", "antigravity", "--target-workspace", str(tmp_path))
    assert res.returncode == 0, res.stderr

    plugin_dir = tmp_path / ".agents" / "plugins" / "word-craft"
    assert (plugin_dir / "plugin.json").exists()
    assert (plugin_dir / "skills" / "word-craft" / "SKILL.md").exists()
    cfg = json.loads((plugin_dir / "mcp_config.json").read_text(encoding="utf-8"))
    srv = cfg["mcpServers"]["word-craft"]
    assert srv["args"] == ["-m", "word_craft.server"]
    assert Path(srv["command"]).exists()


def test_setup_codex_target_workspace_preserves_existing_toml(tmp_path):
    codex_dir = tmp_path / ".codex"
    codex_dir.mkdir(parents=True)
    toml_path = codex_dir / "config.toml"
    toml_path.write_text('[mcp_servers.other]\ncommand = "echo"\n', encoding="utf-8")

    res = _run_setup("--client", "codex", "--target-workspace", str(tmp_path))
    assert res.returncode == 0, res.stderr

    text = toml_path.read_text(encoding="utf-8")
    assert "[mcp_servers.other]" in text
    assert "[mcp_servers.word-craft]" in text
    assert "skills = true" in text
    assert (codex_dir / "skills" / "word-craft" / "SKILL.md").exists()


def test_setup_deepseek_harness_target_workspace(tmp_path):
    res = _run_setup("--client", "deepseek-harness", "--target-workspace", str(tmp_path))
    assert res.returncode == 0, res.stderr

    yml_path = tmp_path / "cordis.patch.word-craft.yml"
    assert yml_path.exists()
    content = yml_path.read_text(encoding="utf-8")
    assert "@deepseek-ai/dsh-mcp-client" in content
    assert "transport: stdio" in content
    assert "serverName: word_craft" in content
    assert "command:" in content
    assert "args:" in content
    assert "cwd:" in content


def test_setup_all_clients(tmp_path):
    res = _run_setup("--client", "all", "--target-workspace", str(tmp_path))
    assert res.returncode == 0, res.stderr
    assert (tmp_path / ".agents" / "plugins" / "word-craft" / "mcp_config.json").exists()
    assert (tmp_path / ".codex" / "config.toml").exists()
    assert (tmp_path / "cordis.patch.word-craft.yml").exists()
