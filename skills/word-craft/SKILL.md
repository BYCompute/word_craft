---
name: word-craft
description: >-
  Create, losslessly edit, audit, and visually verify strict Chinese academic/lab/course Word (.docx)
  reports using the word_craft dual-engine MCP server (OOXML precision + Microsoft Office LTSC 2024 COM
  + PyMuPDF PDF-to-PNG preview). Use whenever the user asks to write/format/edit a Word report,
  lab report, course design report, or thesis with strict font, size, spacing, equation, three-line
  table, figure caption, TOC, or section page-number requirements.
---

# `word-craft` — 中文学术/实验报告 Word 精排工作流

绝不使用裸 `python-docx` 盲写交付！所有文档创建、模板修改与格式调整必须走 **`word_craft` MCP 工具 + 两道质检防线（OOXML 硬审计 + Office 2024 渲染图视觉审查）**。

---

## 核心原则

1. **格式宪法先行 (`FormatSpec`)**：先确定 `format_spec`（内置预设 `cn_course_report_default`，或用 `word_extract_format_spec` 从老师模板反推，或看要求图生成 JSON）。
2. **中英字体分离锁死**：正文默认中文 `宋体` 小四（12pt）+ 英文/数字 `Times New Roman` 小四（12pt），1.5 倍行距，首行缩进 2 字符；所有样式与 Run 必须清掉 `*Theme` 覆盖。
3. **模板红线保护**：
   - 修改老师模板前先用 `word_open_or_attach(..., create_working_copy=True)` 自动备份；
   - 保护封面、评分表、校徽与**红色必留文字**，不要盲目覆盖；
   - 清理黄底高亮与蓝色提示文字时使用 `word_clean_template_prompts`。
4. **先质检再交付**：未经 `word_audit_format` 零违规（`passed: true`）**以及** `word_render_preview` 生成 PNG 并用 `word_get_preview_image`（或宿主客户端看图工具）亲眼检查版式无误，不得宣称完成。

---

## 流程 A：基于老师 `.docx` 模板无损修改

1. **检查与建副本**：`word_list_open_docs` → `word_open_or_attach(target, mode="auto", create_working_copy=True)`。
2. **测绘结构**：`word_inspect_document(active_path)`，记录封面/目录/正文各节索引、占位符（如 `？？？`）、黄底/蓝字提示、红字必留内容。
3. **填充封面与占位符**：`word_fill_template(active_path, replacements={...}, table_cells=[...])`（保留原 Run 字体）。
4. **清理提示文字**：`word_clean_template_prompts(active_path, remove_yellow=True, remove_blue=True, preserve_red=True)`。
5. **写入正文与学术元素**：按锚点使用 `word_insert_blocks`、`word_insert_equation`、`word_insert_table`（三线表，表题居上方）、`word_insert_figure`（单独居中，图题居下方；信息密集图 `width_ratio=1.0`，简单图 `0.35~0.5`，大图可 `rotate_90=True`）。
6. **分节页眉页脚与目录**：用 `word_configure_sections_and_headers` 确保封面无页码、目录罗马数字或无页码、正文第 1 页起阿拉伯数字并带页眉；用 `word_insert_or_update_toc(..., refresh_now=True)` 更新目录。
7. **两道质检闭环**（见下文）。

---

## 流程 B：看要求图片/文字从零生成报告

1. **建立格式宪法**：对照要求整理 `FormatSpec` JSON（或直接使用 `cn_course_report_default` 并覆写差异项，如字数/页数上限、字号与行距）。
2. **创建文档**：`word_create_document(output_path, format_spec)`。
3. **搭建分节骨架**：
   - 第 0 节：封面（无页眉、无页码）→ `add_section_break_after_paragraph`
   - 第 1 节：目录（`word_insert_or_update_toc(..., refresh_now=False)`）→ `add_section_break_after_paragraph`
   - 第 2 节：正文（设置页眉、`decimal` 页码、`restart_page_number_at=1`）
4. **写入内容与学术元素**：严格按 `heading_1` / `heading_2` / `heading_3` 层级写入，插入原生 OMML 公式（`word_insert_equation`）、三线表（`word_insert_table`）、实验截图与图注（`word_insert_figure`）。
5. **刷新目录与两道质检闭环**（见下文）。

---

## 流程 C：实时接管用户已打开的 Word 窗口

1. 先调用 `word_list_open_docs()` 确认目标文档已打开。
2. 对实时微调直接调用 `word_insert_blocks`、`word_fill_template`、`word_format_range`（`mode="auto"` 或 `"live"`）——每次操作自动包裹进 Word 原生 `UndoRecord`，用户按 `Ctrl+Z` 即可一键撤销。
3. 如需插入 OMML 公式、三线表或重建分节，提醒用户先保存关闭窗口，或在副本上完成后重新打开。

---

## 强制两道质检闭环（交付前必做）

1. **第一道 — Office 2024 真实渲染预览**：
   - 调用 `word_render_preview(active_path, dpi=150)`（会自动用 Office 2024 更新全部域与目录页码、导出 PDF、渲染每页 PNG 并检测意外空白页）。
   - 若 `blank_pages` 非空，必须排查并消除多余分页符/空段后重新渲染。
2. **第二道 — 零偏差 OOXML 硬审计**：
   - 调用 `word_audit_format(active_path, format_spec, exclude_sections=[封面/目录节], rendered_page_count=preview["page_count"])`。
   - 若存在字体/主题泄漏/字号/行距/缩进违规，先调用 `word_fix_audit_issues`，再重新审计直到 `passed == true`。
   - 若仍残留 `placeholder`、`yellow_highlight`、`blue_prompt` 或 `word_count` 不达标，修正内容后重新闭环。
3. **视觉看图审查**：
   - 优先调用 `word_get_preview_image(png_path)`（标准 MCP `ImageContent`，兼容 Antigravity / Codex / DeepSeek Harness / Claude / Cursor；也可使用宿主客户端自带看图工具）逐页核查：封面是否溢出、目录页码是否真实对应、公式是否居中不裁切、三线表线宽与表头重复、图和图注是否同页、页眉页码分节是否正确。
   - 若当前挂载的是纯文本模型，提示用户在 `.word_craft_preview/` 目录人工快速复核 PNG。
