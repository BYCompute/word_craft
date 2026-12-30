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

绝不使用裸 `python-docx` 盲写交付！所有文档创建、模板修改与格式调整必须走 **`word_craft` MCP 工具 + 一站式双层质检（`word_verify_document`：OOXML 硬审计 + Office 2024 增量/防下采样拼图审查）**。

---

## 核心原则

1. **格式宪法先行 (`FormatSpec`)**：先确定 `format_spec`（内置预设 `cn_course_report_default`，或用 `word_extract_format_spec` 从老师模板反推，或看要求图生成 JSON）。
2. **中英字体分离锁死**：正文默认中文 `宋体` 小四（12pt）+ 英文/数字 `Times New Roman` 小四（12pt），1.5 倍行距，首行缩进 2 字符；所有样式与 Run 必须清掉 `*Theme` 覆盖。
3. **模板红线保护**：
   - 修改老师模板前先用 `word_open_or_attach(..., create_working_copy=True)` 自动备份；
   - 保护封面、评分表、校徽与**红色必留文字**，不要盲目覆盖；
   - 清理黄底高亮与蓝色提示文字时使用 `word_clean_template_prompts`。
4. **删除优先用原子工具**：删除旧段落、旧图或图注时直接调用 `word_delete_paragraphs`（支持 `include_preceding_figure=True` / `include_following_caption=True`，且自动保护 `<w:sectPr>` 分节符），**不要**临时写外置 Python 脚本绕过 MCP。
5. **先质检再交付（快速分级策略）**：未经 `word_verify_document`（`audit_passed: true` 且 `blank_pages: []`）**以及**视觉检查拼图无误，不得宣称完成。

---

## 流程 A：基于老师 `.docx` 模板无损修改

1. **检查与建副本**：`word_list_open_docs` → `word_open_or_attach(target, mode="auto", create_working_copy=True)`。
2. **测绘结构**：`word_inspect_document(active_path)`，记录封面/目录/正文各节索引、占位符（如 `？？？`）、黄底/蓝字提示、红字必留内容。
3. **填充封面与占位符**：`word_fill_template(active_path, replacements={...}, table_cells=[...])`（保留原 Run 字体）。
4. **清理提示/删多余段落或旧图**：
   - 提示清理：`word_clean_template_prompts(active_path, remove_yellow=True, remove_blue=True, preserve_red=True)`；
   - 删旧章节/旧图+图注：`word_delete_paragraphs(active_path, match_text="图 3-2", include_preceding_figure=True)`。
5. **写入正文与学术元素**：按锚点使用 `word_insert_blocks`、`word_insert_equation`、`word_insert_table`（三线表，表题居上方）、`word_insert_figure`（单独居中，图题居下方；信息密集图 `width_ratio=1.0`，简单图 `0.35~0.5`，大图可 `rotate_90=True`）。
6. **分节页眉页脚与目录**：用 `word_configure_sections_and_headers` 确保封面无页码、目录罗马数字或无页码、正文第 1 页起阿拉伯数字并带页眉；如需新建目录字段，调用 `word_insert_or_update_toc(..., refresh_now=False)`（**把刷新留给紧接着的 `word_verify_document`，避免重复启动两次 Word**）。
7. **一站式分级质检闭环**（见下文）。

---

## 流程 B：看要求图片/文字从零生成报告

1. **建立格式宪法**：对照要求整理 `FormatSpec` JSON（或直接使用 `cn_course_report_default` 并覆写差异项，如字数/页数上限、字号与行距）。
2. **创建文档**：`word_create_document(output_path, format_spec)`。
3. **搭建分节骨架**：
   - 第 0 节：封面（无页眉、无页码）→ `add_section_break_after_paragraph`
   - 第 1 节：目录（`word_insert_or_update_toc(..., refresh_now=False)`）→ `add_section_break_after_paragraph`
   - 第 2 节：正文（设置页眉、`decimal` 页码、`restart_page_number_at=1`）
4. **写入内容与学术元素**：严格按 `heading_1` / `heading_2` / `heading_3` 层级写入，插入原生 OMML 公式（`word_insert_equation`）、三线表（`word_insert_table`）、实验截图与图注（`word_insert_figure`）。
5. **一站式分级质检闭环**（见下文）。

---

## 流程 C：实时接管用户已打开的 Word 窗口

1. 先调用 `word_list_open_docs()` 确认目标文档已打开。
2. 对实时微调直接调用 `word_insert_blocks`、`word_fill_template`、`word_format_range`（`mode="auto"` 或 `"live"`）——每次操作自动包裹进 Word 原生 `UndoRecord`，用户按 `Ctrl+Z` 即可一键撤销。
3. 如需插入 OMML 公式、三线表、删除段落或运行 `word_verify_document`，提醒用户先保存关闭窗口，或在副本上完成后重新打开。

---

## 强制高效双层质检闭环（交付前必做）

### 铁律（防耗时爆炸）
- **禁止重复启 Word**：**不要**在 `word_verify_document` / `word_render_preview` 之前先调 `word_insert_or_update_toc(refresh_now=True)`；直接调一次 `word_verify_document` 即可完成“刷新目录/域 + 导出 PDF + 空白页检测 + 变更页识别 + 生成拼图 + OOXML 硬审计”。
- **禁止逐页全量单调 `word_get_preview_image`**：对于超过 4 页的文档，**严禁**对每一页循环调用 `word_get_preview_image`。务必先看 `contact_sheets`（`2x1` 或 `2x2` 轻量 JPEG 拼图），**仅对发现疑似排版问题的单页**放大精查。

### 两种调用模式
1. **局部修改（快检首选）**：
   - 调用 `word_verify_document(active_path, format_spec, exclude_sections=[封面/目录节], scope="changed", sheet_layout="2x1")`。
   - 返回的 `contact_sheets` 只包含 `changed_pages` + `blank_pages` + `toc_pages`（`2x1` 并排，长边 ≤ 1560 px，零下采样清晰可读），通常只需查看 **1~2 张图**。
2. **整篇终审（首次成稿）**：
   - 调用 `word_verify_document(active_path, format_spec, exclude_sections=[封面/目录节], scope="all", sheet_layout="2x2")`。
   - 先用 `word_get_preview_image(sheet["path"])` 扫完 `2x2` 四宫格总览（20 页仅需 5 张图）；如某页疑似错位/断表/公式溢出，再对该页 `rendered_pages[i]["png_path"]` 单独调用 `word_get_preview_image`（需要原图时传 `lossless=True`）。

### 异常处理
- 若 `blank_pages` 非空，必须用 `word_delete_paragraphs` 移除多余分页符/空段后重新验证。
- 若 `audit_passed == false`：字体/主题泄漏/字号/行距/缩进违规可先调用 `word_fix_audit_issues`，再重跑 `word_verify_document` 直到 `audit_passed == true`；残留占位符、黄底/蓝字提示或字数不达标则修正内容后再闭环。
- 若当前挂载的是纯文本模型，跳过看图并提示用户在 `.word_craft_preview/` 人工复核拼图。
