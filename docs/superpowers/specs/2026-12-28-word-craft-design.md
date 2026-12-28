# `word_craft` Design Specification

**Date:** 2026-12-28  
**Workspace:** `d:\AI\tools\word_craft`  
**Target Platform:** Windows + Microsoft Office LTSC Professional Plus 2024 (64-bit, `Word.Application.16`)

---

## 1. Intent & Why

AI assistants commonly generate `.docx` files via naive `python-docx` scripts that fail strict Chinese academic/engineering report specifications:
- Chinese (`w:eastAsia`) and English/numeric (`w:ascii`, `w:hAnsi`, `w:cs`) fonts leak or get overridden by Word theme fonts (`asciiTheme`/`eastAsiaTheme`).
- `python-docx` lacks a layout engine, so it cannot update native Table of Contents (TOC) page numbers, render native Word OMML equations reliably, detect cover overflows or accidental blank pages, or visually verify layout.
- Editing teacher-provided `.docx` templates naively destroys cover pages, logos, headers/footers, mandatory red text, or leaves behind yellow-highlighted / blue instructional prompt text.

`word_craft` solves this by combining **OOXML precision (`lxml` + `python-docx`)** with **native Microsoft Word 2024 COM (`pywin32`)** and **two-layer quality assurance** (deterministic XML format auditing + Office 2024 PDF-to-PNG visual verification), packaged as a local **FastMCP server** and a paired **`word-craft` Skill**.

---

## 2. Goals, Non-Goals, and Anti-Goals

### Goals
1. **Two Document Entry Workflows:**
   - **Template-Preserving Edit:** Inspect and fill teacher/school `.docx` templates losslessly (preserving cover pages, logos, headers/footers, grading tables, mandatory red text) while cleaning yellow-highlighted and blue instructional prompts.
   - **From-Scratch Creation:** Parse formatting specs (from text or images) into a versioned `FormatSpec` JSON ("formatting constitution") and generate fully compliant `.docx` reports from scratch.
2. **Zero-Deviation Chinese/English Typography:**
   - Chinese font-size aliases (`初号`..`八号`, e.g. `小四 = 12pt`, `四号 = 14pt`, `三号 = 16pt`, `五号 = 10.5pt`).
   - Strict split of `cn_font` (`w:eastAsia`) and `en_font` (`w:ascii`, `w:hAnsi`, `w:cs`) with all `*Theme` overrides stripped.
   - Exact character-unit first-line indent (`w:firstLineChars="200"` for 2 characters), multiple/exact line spacing (e.g. `1.5x`), and paragraph before/after spacing.
3. **First-Class Academic Elements:**
   - **Native Word Equations (OMML):** LaTeX → `latex2mathml` → Office 2024 built-in `MML2OMML.XSL` → native `<m:oMath>` / `<m:oMathPara>` (inline, centered display, and right-numbered display equations), requiring zero external Pandoc binary.
   - **Three-Line & Grid Data Tables:** 1.5pt top/bottom rules, 0.75pt header divider, no vertical borders, repeating header rows across page breaks, `cantSplit` rows, centered table captions **above** tables (`表 2-1` / `附表 1`).
   - **Figures & Captions:** Standalone centered figures (no side-by-side layout), width control by cm or printable page-width ratio (full width ~14.6cm for dense screenshots, 1/3–1/2 width for simple ones), optional 90-degree rotation for large schematics, chapter-prefixed captions **below** figures (`图 2-1` / `附录图 1`), `KeepWithNext` to prevent figure/caption page splits.
   - **Sectioned Headers, Footers & Page Numbers:** Section breaks with `LinkToPrevious=False` so cover/TOC can omit headers/page numbers (or use Roman numerals) while main body starts at Arabic page `1`.
   - **Auto-Updating TOC:** True Word `TOC` field refreshed via Office 2024 COM (`TablesOfContents.Update()` + `Fields.Update()`).
4. **Dual Execution Modes:**
   - **File-Batch Mode:** Automatic backup before mutating disk `.docx`, isolated headless Office 2024 `DispatchEx` instance for field/TOC refresh and native PDF export, `PyMuPDF` page-to-PNG rendering, deterministic format audit, and auto-repair.
   - **Live-Window Mode:** Attach to the user's open Word 2024 instance (`GetActiveObject`), edit live on screen with every tool call wrapped in `Application.UndoRecord.StartCustomRecord` so `Ctrl+Z` reverts cleanly.
5. **Two-Layer QA Gate:**
   - **Layer 1 — Deterministic Hard Audit (`word_audit_format`):** Resolves effective OOXML style inheritance (`Run → RunStyle → ParagraphStyle → DocDefaults`) across non-whitelisted sections/paragraphs, checks Chinese/English font compliance, size, line spacing, indent, leftover yellow/blue prompt notes, unfilled placeholders (`???`/`？？？`), pure Chinese/English character count, and optional page-count bounds.
   - **Layer 2 — Office 2024 Visual Preview (`word_render_preview`):** Renders every page via Word 2024 PDF + `PyMuPDF` PNG, automatically flags blank pages and page counts, and provides PNG paths for AI visual inspection.

### Non-Goals
- No macOS/Linux/LibreOffice rendering backend (explicitly targets Windows + local Office 2024).
- No cloud OneDrive co-authoring API or arbitrary VBA macro execution.

### Anti-Goals
- Never deliver a document without running both deterministic format audit and Office 2024 visual preview.
- Never kill or hijack the user's existing `WINWORD.EXE` window or close unrelated open documents.
- Never silently mutate cover pages or mandatory red template text.

---

## 3. Chosen Approach & Trade-offs

We evaluated three approaches:
1. **Assemble existing `word-mcp-live` + custom Skill:** Fastest initial install, but lacks atomic Chinese/English split-font enforcement, OMML equations, three-line tables, template prompt cleanup, and OOXML hard auditing.
2. **Custom dual-engine `word_craft` MCP + Skill (Selected):** Built specifically around Office LTSC 2024 COM + `lxml`/OOXML + `PyMuPDF` in `d:\AI\tools\word_craft`. Delivers exact Chinese academic report guarantees, clean ~19-tool API surface, and built-in presets modeled on real university templates.
3. **Fork `word-mcp-live`:** Inherits 100+ English-centric tools and adds maintenance drag without solving the core Chinese academic typography or FormatSpec audit model.

---

## 4. Technical Architecture & Constraints

### Runtime & Dependencies
- **Python:** CPython 3.12.14 (64-bit) at `C:\Users\lby27\AppData\Roaming\uv\python\cpython-3.12.14-windows-x86_64-none\python.exe` → project venv at `d:\AI\tools\word_craft\.venv`.
- **Office 2024:** `C:\Program Files\Microsoft Office\Root\Office16\WINWORD.EXE` (`Word.Application.16`) and `C:\Program Files\Microsoft Office\root\Office16\MML2OMML.XSL`.
- **Python Packages:** `mcp` (FastMCP), `pywin32`, `python-docx`, `lxml`, `latex2mathml`, `PyMuPDF` (`fitz`), `Pillow` (for lossless 90-degree figure rotation), `pydantic`, `pytest`.

### `FormatSpec` Schema (Key Fields)
- `name`, `description`
- `page_setup`: `paper_size` (`"A4"`), `margin_top_cm`, `margin_bottom_cm`, `margin_left_cm`, `margin_right_cm`
- `roles`: dictionary mapping semantic role (`body`, `heading_1`, `heading_2`, `heading_3`, `heading_4`, `caption_figure`, `caption_table`, `table_header`, `table_body`, `header`, `footer`, `toc`) to:
  - `cn_font`, `en_font`, `font_size` (Chinese alias or pt float), `bold`, `italic`, `color_hex` (optional)
  - `line_spacing_type` (`"multiple"` | `"exact"`), `line_spacing_value`
  - `first_line_chars` (float, e.g. `2.0`), `space_before_pt`, `space_after_pt`, `alignment` (`"left"` | `"center"` | `"right"` | `"justify"`), `keep_with_next`
- `constraints`: `min_words`, `max_words`, `min_pages`, `max_pages`, `forbid_yellow_highlight` (`True`), `forbid_blue_prompt` (`True`), `forbid_placeholders` (`["???", "？？？"]`), `forbid_blank_pages` (`True`)
- **Built-in Preset (`cn_course_report_default`):** Modeled directly on the user's real Zhongyuan University course design template (`正文`: 宋体 + Times New Roman 小四 12pt 1.5倍行距 首行缩进2字符; `heading_1`: 黑体 三号 16pt 居中; `heading_2`: 黑体 四号 14pt 左对齐; `heading_3`: 宋体 小四 12pt 左对齐; 图注/表注 宋体 五号居中; A4).

### MCP Tool Surface (19 Tools)
1. **Session & Live Control:** `word_list_open_docs`, `word_open_or_attach`, `word_save_and_snapshot`, `word_restore_snapshot`
2. **Template Inspection:** `word_inspect_document`, `word_extract_format_spec`
3. **FormatSpec & Styling:** `word_apply_format_spec`, `word_format_range`
4. **Creation & Lossless Editing:** `word_create_document`, `word_insert_blocks`, `word_fill_template`, `word_clean_template_prompts`
5. **Academic Elements:** `word_insert_equation`, `word_insert_table`, `word_insert_figure`, `word_configure_sections_and_headers`, `word_insert_or_update_toc`
6. **Two-Layer QA & Preview:** `word_audit_format`, `word_fix_audit_issues`, `word_render_preview`

*(Total: 20 concise, orthogonal tools returning structured JSON.)*

### Module Layout
- `src/word_craft/models.py` — Pydantic `FormatSpec` models, Chinese font-size lookup table, built-in presets.
- `src/word_craft/ooxml_style.py` — OOXML primitives (`w:rFonts` 4-slot + theme stripping, `w:firstLineChars`, spacing, borders, color/highlight classifiers).
- `src/word_craft/ooxml_inspect.py` — Template/document mapper & `FormatSpec` reverse-extractor.
- `src/word_craft/ooxml_edit.py` — Document creator, style applier, range formatter, block inserter, lossless template filler, yellow/blue prompt cleaner.
- `src/word_craft/ooxml_academic.py` — LaTeX→OMML equations, three-line/grid tables with top captions, figures with ratio/rotation & bottom captions, sectioned headers/footers/page numbers, TOC field builder.
- `src/word_craft/audit.py` — Inheritance-resolving OOXML hard auditor, word counter, prompt/placeholder scanner, and safe auto-fixer.
- `src/word_craft/com_engine.py` — Isolated `DispatchEx` Word 2024 runner + `GetActiveObject` live window controller with `UndoRecord` (`Ctrl+Z`).
- `src/word_craft/preview.py` — Word PDF export + `PyMuPDF` PNG renderer + blank-page detector.
- `src/word_craft/session.py` — Backup/snapshot manager + dual-mode (file-batch vs live-window) dispatcher.
- `src/word_craft/server.py` — FastMCP stdio server exposing all 20 tools.
- `skills/word-craft/SKILL.md` — Standard academic report workflow skill (also mirrored to `.agents/skills/word-craft/SKILL.md` and installable globally).

---

## 5. Decisions Made & Left to Implementation

- **Locked decisions:** Python 3.12 `.venv`; Office 2024 built-in `MML2OMML.XSL` for zero-Pandoc equations; `DispatchEx` background isolation vs `GetActiveObject` live attach; yellow-highlight & blue-prompt cleaning/auditing while preserving red mandatory text; pure Chinese/English word count & blank-page detection.
- **Left to builder:** Exact FastMCP argument docstrings, snapshot retention count (default keep last 10), and helper CLI flags for installing into `~/.gemini/config/mcp_config.json`.
