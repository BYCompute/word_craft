# `word_craft`

专为**中文学术报告、实验报告、课程设计报告**打造的本地双引擎 **Microsoft Word MCP Server + Skill**，结合 **OOXML 精密控制与继承链硬审计** + **本机 Microsoft Office LTSC 2024 COM 真实渲染引擎** + **PyMuPDF 逐页视觉预览与空白页检测**。

## 核心特性

- **双模式工作流**：
  - **后台文件闭环**：自动备份/工作副本 → 无损填充或从零生成 → Office 2024 刷新全部域与目录 → 导 PDF 并转逐页高清 PNG → 零偏差硬审计与自动修复。
  - **实时接管 Word 2024 窗口**：附着当前打开的文档，每次 AI 修改自动包进 Word 原生 `UndoRecord`，按 `Ctrl+Z` 一键撤销。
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

- Windows 64-bit
- Microsoft Office LTSC 专业增强版 2024（或其他包含 `Word.Application` COM 与 `MML2OMML.XSL` 的桌面版 Microsoft Word）
- Python 3.11+（推荐 64 位 CPython 3.12）

## 快速安装与部署到工作区

```powershell
git clone https://github.com/liwei3699/word_craft.git
cd word_craft

# 1. 创建虚拟环境并安装依赖
py -3.12 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -e ".[dev]"

# 2. 一键生成当前工作区的 Antigravity 插件配置 (.agents/plugins/word-craft/mcp_config.json)
.\.venv\Scripts\python.exe scripts/setup_workspace_plugin.py
```

脚本会在本地生成 `.agents/plugins/word-craft/mcp_config.json`（已被 `.gitignore` 忽略，避免提交本机绝对路径）；仓库中同时提供了便携模板 [`.agents/plugins/word-craft/mcp_config.example.json`](.agents/plugins/word-craft/mcp_config.example.json)。

### Antigravity 工作区插件结构

```text
.agents/plugins/word-craft/
├── plugin.json
├── mcp_config.example.json
├── mcp_config.json          # 本地生成，已 gitignore
└── skills/word-craft/SKILL.md
```

### 手动注册到其他 MCP 客户端（Claude Desktop / Cursor）

参考以下 `mcp_config.json` 片段（将 `<REPO_ROOT>` 替换为实际仓库路径）：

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

### 配套 Skill

- 工作区插件路径：`.agents/plugins/word-craft/skills/word-craft/SKILL.md`
- 通用分发路径：`skills/word-craft/SKILL.md`

## MCP 工具列表（20 个）

- **会话与实时控制**：`word_list_open_docs`、`word_open_or_attach`、`word_save_and_snapshot`、`word_restore_snapshot`
- **模板测绘**：`word_inspect_document`、`word_extract_format_spec`
- **格式宪法与微调**：`word_apply_format_spec`、`word_format_range`
- **创建与无损编辑**：`word_create_document`、`word_insert_blocks`、`word_fill_template`、`word_clean_template_prompts`
- **学术元素**：`word_insert_equation`、`word_insert_table`、`word_insert_figure`、`word_configure_sections_and_headers`、`word_insert_or_update_toc`
- **两道质检与预览**：`word_audit_format`、`word_fix_audit_issues`、`word_render_preview`

## 本地测试

```powershell
.\.venv\Scripts\pytest.exe -v
```
