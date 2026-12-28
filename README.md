# `word_craft`

专为**中文学术报告、实验报告、课程设计报告**打造的本地双引擎 **Microsoft Word MCP Server + Skill**，结合 **OOXML 精密控制与继承链硬审计** + **本机 Microsoft Office LTSC 2024 COM 真实渲染引擎** + **PyMuPDF 逐页视觉预览与空白页检测**。

适配 **Antigravity**、**OpenAI Codex (CLI / App)**、**DeepSeek Harness (`dsh`)**、**Claude Desktop**、**Cursor** 等所有标准 `stdio` MCP 客户端，并通过原生 MCP `ImageContent` (`word_get_preview_image`) 支持跨客户端视觉看图审查。

## 一键部署到当前工作区（AI 提示词）

打开任意支持终端和文件操作且运行在 **Windows 本机** 的 AI 客户端（Antigravity / Codex / DeepSeek Harness 等），直接粘贴下面这段提示词，将 `<客户端>` 替换为 `antigravity`、`codex`、`deepseek-harness` 或 `all` 即可自动完成部署：

```text
请将 GitHub 仓库 https://github.com/BYCompute/word_craft 中的 word_craft 工具部署到当前工作区，要求：
1. 如果本机尚未克隆该仓库，请克隆到当前目录外的工具目录（如 D:\AI\tools\word_craft，或用户指定的目录）；若已存在则直接复用。
2. 确认本机已安装 Windows 桌面版 Microsoft Word（含 MML2OMML.XSL），并用 64 位 Python 3.12 创建独立 .venv，运行 .\.venv\Scripts\python.exe -m pip install -e ".[dev]" 安装依赖。
3. 运行：
   <word_craft仓库路径>\.venv\Scripts\python.exe <word_craft仓库路径>\scripts\setup_workspace_plugin.py --client <客户端> --target-workspace <当前工作区绝对路径>
   （<客户端> 可选：antigravity / codex / deepseek-harness / all）
4. 验证 <word_craft仓库路径>\.venv\Scripts\python.exe -c "import word_craft.server as s; print(len(s.mcp._tool_manager._tools))" 输出 21。
5. 完成后告诉我生成的配置文件路径，以及是否需要合并 cordis.patch.word-craft.yml（DeepSeek Harness）或重载/重启客户端以启用 MCP 工具。
```

## 核心特性

- **双模式工作流**：
  - **后台文件闭环**：自动备份/工作副本 → 无损填充或从零生成 → Office 2024 刷新全部域与目录 → 导 PDF 并转逐页高清 PNG → 零偏差硬审计与自动修复。
  - **实时接管 Word 2024 窗口**：附着当前打开的文档，每次 AI 修改自动包进 Word 原生 `UndoRecord`，按 `Ctrl+Z` 一键撤销。
- **跨客户端视觉质检**：`word_render_preview` 导出每页高清 PNG 并检测空白页，`word_get_preview_image` 通过标准 MCP `ImageContent` 返回图片字节，不依赖特定客户端的读图工具。
- **零偏差中英文混排**：强制锁定 `w:eastAsia`、`w:ascii`、`w:hAnsi`、`w:cs` 四槽位并剥离 `*Theme` 覆盖；支持中国字号名（`小四=12pt`、`三号=16pt`、`四号=14pt`、`五号=10.5pt`）与按字符首行缩进（`firstLineChars=200`）。
- **内置真实高校课程报告预设 (`cn_course_report_default`)**：正文中文宋体小四 + 英文 Times New Roman 小四 + 1.5 倍行距 + 首行缩进 2 字符；一级标题黑体三号居中；二级标题黑体四号；三级标题宋体小四（全部标题锁定纯黑 `#000000`）。
- **五大原生学术元素**：
  1. **原生可编辑 Word 公式（OMML）**：LaTeX → `latex2mathml` → 本机 Office 自带 `MML2OMML.XSL`（免装 Pandoc），支持行内、独立居中、右编号三栏表。
  2. **标准三线表 / 网格表**：1.5pt 顶底线 + 0.75pt 栏目线 + 无竖线 + 跨页表头重复 + 行防断开 + 上方居中表题。
  3. **实验截图 + 图注**：按厘米或可打印页宽比例缩放，支持 90° 旋转大图，下方居中图题，`KeepWithNext` 防图题分离。
  4. **分节页眉页脚与页码重编**：封面无页码、目录罗马数字、正文第 1 页起阿拉伯数字并带下边框页眉（独立 header/footer 部件，互不覆盖）。
  5. **真 Word 自动目录 (`TOC`)**：经 Office 2024 真实分页刷新页码。
- **模板提示智能清理**：自动移除黄底高亮与蓝色提示文字，**严格保留红色必留文字与表格 `<w:tc>` 至少一个 `<w:p>`**，并扫描 `???`/`？？？` 未填占位符与意外空白页。

## 环境要求

- Windows 64-bit（原生环境，不支持 WSL 直接调用 Windows Word COM）
- Microsoft Office LTSC 专业增强版 2024（或其他包含 `Word.Application` COM 与 `MML2OMML.XSL` 的桌面版 Microsoft Word）
- Python 3.11+（推荐 64 位 CPython 3.12）

## 手动安装与多客户端接入

```powershell
git clone https://github.com/BYCompute/word_craft.git
cd word_craft

# 创建虚拟环境并安装依赖
py -3.12 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -e ".[dev]"
```

### 1. Antigravity（工作区插件）

```powershell
.\.venv\Scripts\python.exe scripts/setup_workspace_plugin.py --client antigravity --target-workspace "<你的工作区路径>"
```

会生成 `.agents/plugins/word-craft/`（含 `plugin.json`、`mcp_config.json`、`skills/word-craft/SKILL.md`）。本机 `mcp_config.json` 已被 `.gitignore` 忽略，避免提交绝对路径。

### 2. OpenAI Codex（CLI / App）

```powershell
.\.venv\Scripts\python.exe scripts/setup_workspace_plugin.py --client codex --target-workspace "<你的工作区路径>"
```

会在目标工作区生成/增量更新 `.codex/config.toml`（写入 `[features] skills = true` 与 `[mcp_servers.word-craft]`，保留已有其他 MCP 配置）并复制 `.codex/skills/word-craft/SKILL.md`。也可全局注册：

```powershell
codex mcp add word-craft -- "<REPO_ROOT>/.venv/Scripts/python.exe" -m word_craft.server
```

### 3. DeepSeek Harness (`dsh`)

```powershell
.\.venv\Scripts\python.exe scripts/setup_workspace_plugin.py --client deepseek-harness --target-workspace "<你的工作区路径>"
```

会生成 `cordis.patch.word-craft.yml`，将其内容合入 `$DSH_HOME/cordis.patch.yml`（或 `$DSH_HOME/profiles/web/cordis.patch.yml`），或在 Web UI **Settings → Plugins → MCP** 中添加即可（工具将以 `mcp__word_craft__word_*` 注册）：

```yaml
- insert:
    - id: word-craft-mcp
      name: '@deepseek-ai/dsh-mcp-client'
      config:
        serverName: word_craft
        transport: stdio
        command: <REPO_ROOT>/.venv/Scripts/python.exe
        args:
          - -m
          - word_craft.server
        cwd: <REPO_ROOT>
        env: {}
```

> 说明：若 DeepSeek Harness 当前挂载纯文本模型，第一道防线（`word_audit_format` 硬审计 + Office 2024 目录更新 + 空白页检测）全部正常工作；第二道 `word_get_preview_image` 视觉看图审查需挂载支持多模态图像的模型。

### 4. Claude Desktop / Cursor

```json
{
  "mcpServers": {
    "word-craft": {
      "command": "<REPO_ROOT>/.venv/Scripts/python.exe",
      "args": ["-m", "word_craft.server"]
    }
  }
}
```

### 一次性部署全部客户端

```powershell
.\.venv\Scripts\python.exe scripts/setup_workspace_plugin.py --client all --target-workspace "<你的工作区路径>"
```

## MCP 工具列表（21 个）

- **会话与实时控制**：`word_list_open_docs`、`word_open_or_attach`、`word_save_and_snapshot`、`word_restore_snapshot`
- **模板测绘**：`word_inspect_document`、`word_extract_format_spec`
- **格式宪法与微调**：`word_apply_format_spec`、`word_format_range`
- **创建与无损编辑**：`word_create_document`、`word_insert_blocks`、`word_fill_template`、`word_clean_template_prompts`
- **学术元素**：`word_insert_equation`、`word_insert_table`、`word_insert_figure`、`word_configure_sections_and_headers`、`word_insert_or_update_toc`
- **两道质检与预览**：`word_audit_format`、`word_fix_audit_issues`、`word_render_preview`、`word_get_preview_image`

## 本地测试

```powershell
.\.venv\Scripts\pytest.exe -v
```
