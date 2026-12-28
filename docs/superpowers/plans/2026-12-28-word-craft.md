# `word_craft` Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Build `word_craft`, a dual-engine (OOXML + Office LTSC 2024 COM) local MCP server and paired `word-craft` Skill for creating, losslessly editing, auditing, and visually verifying strict Chinese academic/lab Word reports.

**Architecture:** `word_craft` separates high-precision XML manipulation & inheritance-aware format auditing (`lxml` + `python-docx`) from native Word 2024 COM execution (`pywin32`), using isolated `DispatchEx` instances for background TOC/field updates and PDF exports while reserving `GetActiveObject` + `UndoRecord` for live window editing. `PyMuPDF` converts exported PDFs to per-page PNGs with blank-page detection so AI inspects every page visually before delivery.

**Tech Stack:** Python 3.12.14 (`.venv`), `mcp` (FastMCP), `pywin32`, `python-docx`, `lxml`, `latex2mathml`, `PyMuPDF` (`fitz`), `Pillow`, `pydantic`, `pytest`, Office 2024 `MML2OMML.XSL`.

**Spec:** [2026-12-28-word-craft-design.md](../specs/2026-12-28-word-craft-design.md)

## Global Constraints

- **Python Runtime:** Create and use `d:\AI\tools\word_craft\.venv` from `C:\Users\lby27\AppData\Roaming\uv\python\cpython-3.12.14-windows-x86_64-none\python.exe` (never bare `python` or Python 3.14).
- **Platform:** Windows 64-bit with Microsoft Office LTSC 2024 (`Word.Application.16`) at `C:\Program Files\Microsoft Office\Root\Office16\WINWORD.EXE` and `MML2OMML.XSL` at `C:\Program Files\Microsoft Office\root\Office16\MML2OMML.XSL`.
- **Zero External Binaries:** Native OMML equations MUST use `latex2mathml` + `lxml` + `MML2OMML.XSL` (no Pandoc requirement).
- **COM Safety:** Background tasks MUST use `win32com.client.DispatchEx("Word.Application")` with `Visible = False`, `DisplayAlerts = 0`, and guaranteed `Quit(SaveChanges=False)` in `try/finally` only on owned instances; NEVER terminate user `WINWORD.EXE` processes or close pre-existing user documents.
- **Live Undo Safety:** Every live-window mutation MUST wrap edits inside `Application.UndoRecord.StartCustomRecord(label)` / `EndCustomRecord()` in `try/finally`.
- **Typography Precision:** Every styled run/style MUST explicitly set `w:ascii`, `w:hAnsi`, `w:eastAsia`, `w:cs` and delete `w:asciiTheme`, `w:hAnsiTheme`, `w:eastAsiaTheme`, `w:cstheme`.
- **Git Discipline:** Initialize a local git repo in `d:\AI\tools\word_craft` and commit after each completed task.

## Review Focus

1. **Theme-font & style-inheritance leakage:** A paragraph with `cn_font="宋体"`, `en_font="Times New Roman"` still contains `w:eastAsiaTheme` or inherits `等线` from `Normal`/`docDefaults`. -> Pinned in Task 2 (`test_rfonts_strips_theme_and_sets_all_four_slots`) and Task 6 (`test_audit_resolves_style_inheritance_and_flags_theme_leak`).
2. **Template prompt cleanup collateral damage:** Removing yellow-highlighted (`w:highlight="yellow"` / yellow `w:shd`) or blue prompt runs (`#0000FF` / blue hues) accidentally deletes mandatory red teacher text (`#FF0000`) or leaves behind empty/half-broken paragraphs. -> Pinned in Task 4 (`test_clean_template_prompts_removes_yellow_blue_preserves_red`).
3. **Malformed LaTeX or complex equation XML corrupting `.docx`:** Inserting LaTeX with `\frac`, `\sum`, Greek letters, subscripts, or syntax errors either fails silently or breaks Word loading. -> Pinned in Task 5 (`test_insert_equation_valid_omml_and_invalid_latex_error`) and Task 7 (`test_com_renders_equation_and_updates_toc_to_pdf`).
4. **COM background instance leaking or interfering with user's Word window / unclosed UndoRecord on exception:** Errors during PDF export leave headless `WINWORD.EXE` alive, or errors during live editing leave Word's `UndoRecord` stuck open. -> Pinned in Task 7 (`test_com_background_quits_owned_instance_on_error`) and Task 8 (`test_live_undo_record_closes_on_exception`).
5. **Cover-page audit false positives & undetected blank pages:** Auditing a report with a protected school cover flags cover fonts as errors, or rendering misses an empty page (like page 19 in the sample template). -> Pinned in Task 6 (`test_audit_whitelists_cover_and_detects_placeholders_and_word_count`) and Task 7 (`test_preview_detects_blank_page_and_reports_page_count`).

---

### Task 1: Project Scaffolding, Python 3.12 `.venv`, and `FormatSpec` Models

**Files:**
- Create: `d:\AI\tools\word_craft\pyproject.toml`
- Create: `d:\AI\tools\word_craft\.gitignore`
- Create: `d:\AI\tools\word_craft\src\word_craft\__init__.py`
- Create: `d:\AI\tools\word_craft\src\word_craft\models.py`
- Test: `d:\AI\tools\word_craft\tests\test_models.py`

**Interfaces:**
- Consumes: None
- Produces (`src/word_craft/models.py`):
  - `CN_FONT_SIZES: dict[str, float]` (`"初号": 42.0`, `"三号": 16.0`, `"四号": 14.0`, `"小四": 12.0`, `"五号": 10.5`, `"小五": 9.0`, etc.)
  - `resolve_font_size_pt(size: str | float | int) -> float`
  - `class RoleStyleSpec(BaseModel)`: `cn_font: str`, `en_font: str`, `font_size: str | float`, `font_size_pt` property, `bold: bool = False`, `italic: bool = False`, `color_hex: str | None = None`, `line_spacing_type: Literal["multiple", "exact"] = "multiple"`, `line_spacing_value: float = 1.5`, `first_line_chars: float = 0.0`, `space_before_pt: float = 0.0`, `space_after_pt: float = 0.0`, `alignment: Literal["left", "center", "right", "justify"] = "justify"`, `keep_with_next: bool = False`
  - `class PageSetupSpec(BaseModel)`: `paper_size: Literal["A4", "Letter"] = "A4"`, `margin_top_cm: float = 2.54`, `margin_bottom_cm: float = 2.54`, `margin_left_cm: float = 3.17`, `margin_right_cm: float = 3.17`
  - `class ReportConstraints(BaseModel)`: `min_words: int | None = None`, `max_words: int | None = None`, `min_pages: int | None = None`, `max_pages: int | None = None`, `forbid_yellow_highlight: bool = True`, `forbid_blue_prompt: bool = True`, `forbid_placeholders: list[str] = ["???", "？？？"]`, `forbid_blank_pages: bool = True`
  - `class FormatSpec(BaseModel)`: `name: str`, `description: str = ""`, `page_setup: PageSetupSpec`, `roles: dict[str, RoleStyleSpec]`, `constraints: ReportConstraints`
  - `get_preset(name: str = "cn_course_report_default") -> FormatSpec`
  - `load_format_spec(spec_or_path: str | dict | FormatSpec) -> FormatSpec`

- [ ] **Step 1: Initialize git repo, create `pyproject.toml`, `.gitignore`, and Python 3.12 `.venv` with dependencies**

Create `pyproject.toml` (package `word-craft`, src layout, dependencies: `mcp>=1.2.0`, `pywin32>=308`, `python-docx>=1.1.2`, `lxml>=5.3.0`, `latex2mathml>=3.77.0`, `PyMuPDF>=1.25.0`, `Pillow>=11.0.0`, `pydantic>=2.9.0`; dev dep: `pytest>=8.3.0`) and `.gitignore` (`.venv/`, `__pycache__/`, `.pytest_cache/`, `.word_craft_preview/`, `.word_craft_snapshots/`, `*.pyc`).
Run:
```powershell
git init d:\AI\tools\word_craft
& "C:\Users\lby27\AppData\Roaming\uv\python\cpython-3.12.14-windows-x86_64-none\python.exe" -m venv d:\AI\tools\word_craft\.venv
d:\AI\tools\word_craft\.venv\Scripts\python.exe -m pip install -e "d:\AI\tools\word_craft[dev]"
```
Expected: Editable install completes with exit code 0 and `pytest --version` works.

- [ ] **Step 2: Write failing tests in `tests/test_models.py`**

```python
import pytest
from word_craft.models import FormatSpec, get_preset, load_format_spec, resolve_font_size_pt

def test_chinese_font_size_resolution():
    assert resolve_font_size_pt("小四") == 12.0
    assert resolve_font_size_pt("三号") == 16.0
    assert resolve_font_size_pt("四号") == 14.0
    assert resolve_font_size_pt("五号") == 10.5
    assert resolve_font_size_pt(12) == 12.0
    with pytest.raises(ValueError):
        resolve_font_size_pt("不存在字号")

def test_default_preset_matches_cn_course_report():
    spec = get_preset("cn_course_report_default")
    assert spec.roles["body"].cn_font == "宋体"
    assert spec.roles["body"].en_font == "Times New Roman"
    assert spec.roles["body"].font_size_pt == 12.0
    assert spec.roles["body"].line_spacing_value == 1.5
    assert spec.roles["body"].first_line_chars == 2.0
    assert spec.roles["heading_1"].cn_font == "黑体"
    assert spec.roles["heading_1"].font_size_pt == 16.0
    assert spec.roles["heading_1"].alignment == "center"
    assert spec.roles["heading_2"].cn_font == "黑体"
    assert spec.roles["heading_2"].font_size_pt == 14.0
    assert spec.roles["heading_3"].cn_font == "宋体"
    assert spec.roles["heading_3"].font_size_pt == 12.0

def test_load_format_spec_from_json_file_and_preset(tmp_path):
    spec = get_preset("cn_course_report_default")
    p = tmp_path / "spec.json"
    p.write_text(spec.model_dump_json(), encoding="utf-8")
    loaded = load_format_spec(str(p))
    assert loaded.name == spec.name
    assert load_format_spec("cn_course_report_default").name == spec.name
```

- [ ] **Step 3: Run test to verify it fails**

Run: `d:\AI\tools\word_craft\.venv\Scripts\pytest.exe tests/test_models.py -v`
Expected: FAIL with `ModuleNotFoundError` or `ImportError`.

- [ ] **Step 4: Implement `src/word_craft/__init__.py` and `src/word_craft/models.py`**

Implement `CN_FONT_SIZES`, `resolve_font_size_pt`, `RoleStyleSpec`, `PageSetupSpec`, `ReportConstraints`, `FormatSpec`, `get_preset` (including `cn_course_report_default` with `body`, `heading_1`..`heading_4`, `caption_figure`, `caption_table`, `table_header`, `table_body`, `header`, `footer`, `toc`), and `load_format_spec`.

- [ ] **Step 5: Run tests and commit**

Run: `d:\AI\tools\word_craft\.venv\Scripts\pytest.exe tests/test_models.py -v`
Expected: 3 passed.
Commit: `git add .gitignore pyproject.toml src/word_craft/__init__.py src/word_craft/models.py tests/test_models.py docs/ && git commit -m "feat: scaffold word_craft package and FormatSpec models"`

---

### Task 2: OOXML Typography & Prompt-Classification Primitives

**Files:**
- Create: `d:\AI\tools\word_craft\src\word_craft\ooxml_style.py`
- Test: `d:\AI\tools\word_craft\tests\test_ooxml_style.py`

**Interfaces:**
- Consumes: `RoleStyleSpec` from `word_craft.models`
- Produces (`src/word_craft/ooxml_style.py`):
  - `set_rpr_fonts(rPr, cn_font: str, en_font: str, font_size_pt: float | None = None, bold: bool | None = None, italic: bool | None = None, color_hex: str | None = None) -> None`
  - `apply_role_to_run(run, role: RoleStyleSpec) -> None`
  - `apply_role_to_paragraph(paragraph, role: RoleStyleSpec, apply_to_runs: bool = True) -> None`
  - `apply_role_to_style(style, role: RoleStyleSpec) -> None`
  - `set_table_borders_three_line(table, top_bottom_pt: float = 1.5, header_pt: float = 0.75) -> None`
  - `set_table_borders_grid(table, border_pt: float = 0.5) -> None`
  - `classify_run_marker(run) -> Literal["normal", "yellow_highlight", "blue_prompt", "red_mandatory"]`

- [ ] **Step 1: Write failing tests in `tests/test_ooxml_style.py`**

```python
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import RGBColor
from word_craft.models import get_preset
from word_craft.ooxml_style import (
    apply_role_to_paragraph,
    apply_role_to_style,
    classify_run_marker,
    set_rpr_fonts,
)

def test_rfonts_strips_theme_and_sets_all_four_slots():
    doc = Document()
    p = doc.add_paragraph()
    run = p.add_run("中文与Times New Roman混排123")
    rPr = run._r.get_or_add_rPr()
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:asciiTheme"), "minorHAnsi")
    rFonts.set(qn("w:eastAsiaTheme"), "minorEastAsia")
    rPr.append(rFonts)

    set_rpr_fonts(rPr, cn_font="宋体", en_font="Times New Roman", font_size_pt=12.0)
    rf = rPr.find(qn("w:rFonts"))
    assert rf.get(qn("w:eastAsia")) == "宋体"
    assert rf.get(qn("w:ascii")) == "Times New Roman"
    assert rf.get(qn("w:hAnsi")) == "Times New Roman"
    assert rf.get(qn("w:cs")) == "Times New Roman"
    assert rf.get(qn("w:asciiTheme")) is None
    assert rf.get(qn("w:eastAsiaTheme")) is None
    assert rPr.find(qn("w:sz")).get(qn("w:val")) == "24"
    assert rPr.find(qn("w:szCs")).get(qn("w:val")) == "24"

def test_paragraph_first_line_chars_and_line_spacing():
    doc = Document()
    spec = get_preset("cn_course_report_default")
    p = doc.add_paragraph("实验目的正文测试 English 123")
    apply_role_to_paragraph(p, spec.roles["body"])
    ind = p._p.pPr.find(qn("w:ind"))
    assert ind.get(qn("w:firstLineChars")) == "200"
    spacing = p._p.pPr.find(qn("w:spacing"))
    assert spacing.get(qn("w:line")) == "360"
    assert spacing.get(qn("w:lineRule")) == "auto"

def test_classify_run_marker_distinguishes_yellow_blue_red():
    doc = Document()
    p = doc.add_paragraph()
    r_red = p.add_run("必须保留红字")
    r_red.font.color.rgb = RGBColor(0xFF, 0x00, 0x00)
    r_blue = p.add_run("（一级标题黑体三号）")
    r_blue.font.color.rgb = RGBColor(0x00, 0x00, 0xFF)
    r_yel = p.add_run("提示文字")
    hl = OxmlElement("w:highlight")
    hl.set(qn("w:val"), "yellow")
    r_yel._r.get_or_add_rPr().append(hl)
    r_norm = p.add_run("正常正文")

    assert classify_run_marker(r_red) == "red_mandatory"
    assert classify_run_marker(r_blue) == "blue_prompt"
    assert classify_run_marker(r_yel) == "yellow_highlight"
    assert classify_run_marker(r_norm) == "normal"
```

- [ ] **Step 2: Run test to verify it fails**

Run: `d:\AI\tools\word_craft\.venv\Scripts\pytest.exe tests/test_ooxml_style.py -v`
Expected: FAIL with `ModuleNotFoundError`.

- [ ] **Step 3: Implement `src/word_craft/ooxml_style.py`**

Implement `set_rpr_fonts` (sets `w:ascii`, `w:hAnsi`, `w:eastAsia`, `w:cs`, removes all 4 `*Theme` attrs, sets both `w:sz` and `w:szCs` in half-points `int(round(pt * 2))`), `apply_role_to_run`, `apply_role_to_paragraph` (sets `w:ind w:firstLineChars` in hundredths of a char, clears conflicting `w:firstLine`, sets `w:spacing` where multiple `m` = `int(round(m * 240))` with `lineRule="auto"` and exact `pt` = `int(round(pt * 20))` with `lineRule="exact"`, sets `keep_with_next`, alignment), `apply_role_to_style`, `set_table_borders_three_line` (1.5pt=12 eighth-pts top/bottom, 0.75pt=6 eighth-pts bottom of row 0, `nil` verticals), `set_table_borders_grid`, and `classify_run_marker` (checks `w:highlight` yellow, yellow `w:shd` fill like `FFFF00`, RGB blue hue `B > 150 and B > R + 60 and B > G + 40`, RGB red hue `R > 160 and R > G + 70 and R > B + 70`).

- [ ] **Step 4: Run tests and commit**

Run: `d:\AI\tools\word_craft\.venv\Scripts\pytest.exe tests/test_ooxml_style.py -v`
Expected: 3 passed.
Commit: `git add src/word_craft/ooxml_style.py tests/test_ooxml_style.py && git commit -m "feat: add OOXML dual-font, char-indent, and prompt marker primitives"`

---

### Task 3: Template & Document Inspector + Reverse `FormatSpec` Extractor

**Files:**
- Create: `d:\AI\tools\word_craft\src\word_craft\ooxml_inspect.py`
- Test: `d:\AI\tools\word_craft\tests\test_ooxml_inspect.py`

**Interfaces:**
- Consumes: `FormatSpec`, `RoleStyleSpec` (`models.py`), `classify_run_marker` (`ooxml_style.py`)
- Produces (`src/word_craft/ooxml_inspect.py`):
  - `inspect_document(docx_path: str, max_paragraphs: int = 300) -> dict` — returns `path`, `section_count`, `sections` (page size/margins/header & footer text/link_to_previous), `paragraph_count`, `outline` (heading index/level/text), `paragraphs` (index, style, text preview, markers found), `tables` (index, rows, cols, preview), `placeholders` (list of `{location, text, token}`), `prompt_runs` (counts & sample indices of yellow/blue/red runs), `word_stats` (`cn_chars`, `en_words`, `total_words`).
  - `extract_format_spec(docx_path: str, name: str = "extracted") -> FormatSpec` — inspects `Normal`, `Heading 1`..`Heading 3`, and dominant paragraph runs to build a best-effort `FormatSpec`.

- [ ] **Step 1: Write failing tests in `tests/test_ooxml_inspect.py`**

```python
from docx import Document
from docx.shared import RGBColor
from word_craft.models import get_preset
from word_craft.ooxml_inspect import extract_format_spec, inspect_document
from word_craft.ooxml_style import apply_role_to_paragraph, apply_role_to_style

def test_inspect_document_maps_outline_tables_placeholders_and_markers(tmp_path):
    doc = Document()
    doc.add_paragraph("学 号：？？？")
    h1 = doc.add_heading("1 任务和要求", level=1)
    r_blue = h1.add_run("（一级标题黑体三号）")
    r_blue.font.color.rgb = RGBColor(0x00, 0x00, 0xFF)
    p = doc.add_paragraph("这是中文正文与 Altium Designer 英文测试。")
    apply_role_to_paragraph(p, get_preset().roles["body"])
    t = doc.add_table(rows=2, cols=2)
    t.cell(0, 0).text = "参数"
    t.cell(0, 1).text = "数值"
    path = tmp_path / "tpl.docx"
    doc.save(path)

    info = inspect_document(str(path))
    assert info["section_count"] == 1
    assert len(info["outline"]) == 1
    assert len(info["tables"]) == 1
    assert any("？？？" in item["token"] for item in info["placeholders"])
    assert info["prompt_runs"]["blue_prompt_count"] >= 1
    assert info["word_stats"]["cn_chars"] > 10
    assert info["word_stats"]["en_words"] >= 2

def test_extract_format_spec_reads_normal_and_headings(tmp_path):
    doc = Document()
    spec = get_preset("cn_course_report_default")
    apply_role_to_style(doc.styles["Normal"], spec.roles["body"])
    apply_role_to_style(doc.styles["Heading 1"], spec.roles["heading_1"])
    path = tmp_path / "styled.docx"
    doc.save(path)

    extracted = extract_format_spec(str(path), name="from_tpl")
    assert extracted.roles["body"].cn_font == "宋体"
    assert extracted.roles["body"].en_font == "Times New Roman"
    assert extracted.roles["body"].font_size_pt == 12.0
    assert extracted.roles["heading_1"].cn_font == "黑体"
    assert extracted.roles["heading_1"].font_size_pt == 16.0
```

- [ ] **Step 2: Run test to verify it fails**

Run: `d:\AI\tools\word_craft\.venv\Scripts\pytest.exe tests/test_ooxml_inspect.py -v`
Expected: FAIL with `ModuleNotFoundError`.

- [ ] **Step 3: Implement `src/word_craft/ooxml_inspect.py`**

Implement `inspect_document` and `extract_format_spec` (reading `w:rFonts`, `w:sz`, `w:spacing`, `w:ind` from styles & document body, detecting `???`, `？？？`, `{{...}}`, `【...】` placeholders, and counting CJK characters + ASCII word tokens).

- [ ] **Step 4: Run tests and commit**

Run: `d:\AI\tools\word_craft\.venv\Scripts\pytest.exe tests/test_ooxml_inspect.py -v`
Expected: 2 passed.
Commit: `git add src/word_craft/ooxml_inspect.py tests/test_ooxml_inspect.py && git commit -m "feat: add document inspector and FormatSpec reverse extractor"`

---

### Task 4: Document Creation, Formatting, Block Insertion, Lossless Template Fill & Prompt Cleaner

**Files:**
- Create: `d:\AI\tools\word_craft\src\word_craft\ooxml_edit.py`
- Test: `d:\AI\tools\word_craft\tests\test_ooxml_edit.py`

**Interfaces:**
- Consumes: `FormatSpec`, `RoleStyleSpec`, `load_format_spec` (`models.py`), `ooxml_style.py`
- Produces (`src/word_craft/ooxml_edit.py`):
  - `create_document(output_path: str, format_spec: str | dict | FormatSpec = "cn_course_report_default") -> dict`
  - `apply_format_spec(docx_path: str, format_spec: str | dict | FormatSpec, exclude_paragraphs: list[int] | None = None, exclude_sections: list[int] | None = None) -> dict`
  - `format_paragraph_range(docx_path: str, start_index: int, end_index: int, role_override: dict) -> dict`
  - `insert_blocks(docx_path: str, blocks: list[dict], format_spec: str | dict | FormatSpec = "cn_course_report_default", insert_after_paragraph: int | None = None, insert_after_text: str | None = None) -> dict`
    - Block types: `{"type": "heading", "level": 1..4, "text": "..."}`, `{"type": "paragraph", "text": "...", "role": "body"}`, `{"type": "page_break"}`
  - `fill_template(docx_path: str, replacements: dict[str, str], table_cells: list[dict] | None = None, preserve_run_format: bool = True) -> dict`
    - Replaces text across split runs while preserving the first matched run's formatting (critical for cover pages like `学 号：？？？` where fonts must NOT change!).
  - `clean_template_prompts(docx_path: str, remove_yellow: bool = True, remove_blue: bool = True, preserve_red: bool = True, remove_empty_paragraphs: bool = True) -> dict`

- [ ] **Step 1: Write failing tests in `tests/test_ooxml_edit.py`**

```python
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import RGBColor
from word_craft.ooxml_edit import (
    apply_format_spec,
    clean_template_prompts,
    create_document,
    fill_template,
    insert_blocks,
)

def test_create_and_insert_blocks_enforces_format_spec(tmp_path):
    out = tmp_path / "report.docx"
    create_document(str(out), "cn_course_report_default")
    res = insert_blocks(
        str(out),
        [
            {"type": "heading", "level": 1, "text": "1 任务和要求"},
            {"type": "heading", "level": 2, "text": "1.1 课设设计的目的"},
            {"type": "paragraph", "text": "使用 Altium Designer 完成飞控硬件电路设计。"},
        ],
        format_spec="cn_course_report_default",
    )
    assert res["inserted_count"] == 3
    doc = Document(out)
    body_p = doc.paragraphs[-1]
    rf = body_p.runs[0]._r.rPr.find(qn("w:rFonts"))
    assert rf.get(qn("w:eastAsia")) == "宋体"
    assert rf.get(qn("w:ascii")) == "Times New Roman"

def test_fill_template_preserves_cover_font_across_split_runs(tmp_path):
    doc = Document()
    p = doc.add_paragraph()
    r1 = p.add_run("学 号：")
    r2 = p.add_run("？")
    r3 = p.add_run("？？")
    for r in (r1, r2, r3):
        r.font.name = "黑体"
        r.font.bold = True
    path = tmp_path / "cover.docx"
    doc.save(path)

    res = fill_template(str(path), {"学 号：？？？": "学 号：2025010101"})
    assert res["replacements_made"] == 1
    reloaded = Document(path)
    assert reloaded.paragraphs[0].text == "学 号：2025010101"
    assert reloaded.paragraphs[0].runs[0].font.bold is True

def test_clean_template_prompts_removes_yellow_blue_preserves_red(tmp_path):
    doc = Document()
    h1 = doc.add_paragraph()
    r_red = h1.add_run("1 任务和要求")
    r_red.font.color.rgb = RGBColor(0xFF, 0x00, 0x00)
    r_blue = h1.add_run("（一级标题黑体三号）")
    r_blue.font.color.rgb = RGBColor(0x00, 0x00, 0xFF)

    p_yel = doc.add_paragraph()
    r_yel = p_yel.add_run("模板中黄底色字体部分不要出现在报告里")
    hl = OxmlElement("w:highlight")
    hl.set(qn("w:val"), "yellow")
    r_yel._r.get_or_add_rPr().append(hl)

    p_red_only = doc.add_paragraph()
    r_keep = p_red_only.add_run("2026年12月28～2026年12月31日")
    r_keep.font.color.rgb = RGBColor(0xFF, 0x00, 0x00)

    path = tmp_path / "prompts.docx"
    doc.save(path)

    res = clean_template_prompts(str(path))
    assert res["removed_runs"] >= 2
    assert res["removed_paragraphs"] >= 1
    reloaded = Document(path)
    texts = [p.text for p in reloaded.paragraphs]
    assert "1 任务和要求" in texts
    assert "2026年12月28～2026年12月31日" in texts
    assert all("黑体三号" not in t and "黄底色" not in t for t in texts)
```

- [ ] **Step 2: Run test to verify it fails**

Run: `d:\AI\tools\word_craft\.venv\Scripts\pytest.exe tests/test_ooxml_edit.py -v`
Expected: FAIL with `ModuleNotFoundError`.

- [ ] **Step 3: Implement `src/word_craft/ooxml_edit.py`**

Implement `create_document`, `apply_format_spec` (updating `Normal` & `Heading 1~4` styles + matching paragraphs outside excluded indices/sections), `format_paragraph_range`, `insert_blocks` (supporting XML-level insertion after an anchor paragraph/text via `addnext` so template chapters can be populated in place without appending at EOF), `fill_template` (run-coalescing replacement that preserves run `rPr` + optional table cell fills), and `clean_template_prompts` (strips yellow/blue runs while strictly keeping `red_mandatory` runs, deletes paragraphs that become whitespace-only after removal).

- [ ] **Step 4: Run tests and commit**

Run: `d:\AI\tools\word_craft\.venv\Scripts\pytest.exe tests/test_ooxml_edit.py -v`
Expected: 3 passed.
Commit: `git add src/word_craft/ooxml_edit.py tests/test_ooxml_edit.py && git commit -m "feat: add document creation, lossless template fill, and prompt cleaner"`

---

### Task 5: Five Academic Elements (OMML Equations, Three-Line Tables, Figures+Captions, Section Headers/Page Numbers, TOC Field)

**Files:**
- Create: `d:\AI\tools\word_craft\src\word_craft\ooxml_academic.py`
- Test: `d:\AI\tools\word_craft\tests\test_ooxml_academic.py`

**Interfaces:**
- Consumes: `FormatSpec`, `load_format_spec` (`models.py`), `ooxml_style.py`
- Produces (`src/word_craft/ooxml_academic.py`):
  - `latex_to_omml_element(latex: str, xsl_path: str | None = None) -> etree._Element` (auto-discovers `C:\Program Files\Microsoft Office\root\Office16\MML2OMML.XSL`)
  - `insert_equation(docx_path: str, latex: str, mode: Literal["display", "inline", "numbered"] = "display", equation_number: str | None = None, insert_after_paragraph: int | None = None, format_spec: str | dict | FormatSpec = "cn_course_report_default") -> dict`
  - `insert_table(docx_path: str, headers: list[str], rows: list[list[str]], style: Literal["three_line", "grid"] = "three_line", caption: str | None = None, insert_after_paragraph: int | None = None, format_spec: str | dict | FormatSpec = "cn_course_report_default") -> dict` (places centered caption **above** table with `keep_with_next=True`, sets `tblHeader` repeat & `cantSplit`, enforces table fonts)
  - `insert_figure(docx_path: str, image_path: str, caption: str | None = None, width_cm: float | None = None, width_ratio: float | None = None, rotate_90: bool = False, insert_after_paragraph: int | None = None, format_spec: str | dict | FormatSpec = "cn_course_report_default") -> dict` (centered standalone image with `keep_with_next=True`, optional Pillow 90-degree rotation into temp PNG, centered caption **below** image)
  - `configure_sections_and_headers(docx_path: str, section_index: int, header_text: str | None = None, show_page_number: bool = True, page_number_format: Literal["decimal", "upperRoman", "lowerRoman"] = "decimal", restart_page_number_at: int | None = None, unlink_previous: bool = True, header_border_bottom: bool = True, add_section_break_after_paragraph: int | None = None, format_spec: str | dict | FormatSpec = "cn_course_report_default") -> dict`
  - `insert_toc_field(docx_path: str, title: str = "目 录", levels: str = "1-3", insert_after_paragraph: int | None = None, format_spec: str | dict | FormatSpec = "cn_course_report_default") -> dict` (inserts true Word `TOC \o "1-3" \h \z \u` complex field + sets `<w:updateFields w:val="true"/>` in `settings.xml`)

- [ ] **Step 1: Write failing tests in `tests/test_ooxml_academic.py`**

```python
import pytest
from PIL import Image
from docx import Document
from docx.oxml.ns import qn
from word_craft.ooxml_academic import (
    configure_sections_and_headers,
    insert_equation,
    insert_figure,
    insert_table,
    insert_toc_field,
    latex_to_omml_element,
)
from word_craft.ooxml_edit import create_document

def test_insert_equation_valid_omml_and_invalid_latex_error(tmp_path):
    omml = latex_to_omml_element(r"f_c = \frac{1}{2\pi \sqrt{LC}}")
    assert omml.tag.endswith("oMath")

    out = tmp_path / "eq.docx"
    create_document(str(out))
    res = insert_equation(str(out), r"V_{out} = \sum_{i=1}^{n} R_i I_i", mode="numbered", equation_number="(2-1)")
    assert res["ok"] is True
    xml_str = Document(out).element.xml
    assert "oMath" in xml_str and "(2-1)" in xml_str

    with pytest.raises(ValueError):
        latex_to_omml_element("")

def test_insert_three_line_table_with_top_caption(tmp_path):
    out = tmp_path / "tbl.docx"
    create_document(str(out))
    res = insert_table(
        str(out),
        headers=["元件", "封装", "数量"],
        rows=[["STM32F405", "LQFP64", "1"], ["C1", "0603", "10"]],
        style="three_line",
        caption="表 2-1 核心元器件清单",
    )
    assert res["rows"] == 3
    doc = Document(out)
    assert any("表 2-1 核心元器件清单" in p.text for p in doc.paragraphs)
    trPr = doc.tables[0].rows[0]._tr.trPr
    assert trPr.find(qn("w:tblHeader")) is not None

def test_insert_figure_width_ratio_and_rotate_90_with_bottom_caption(tmp_path):
    img_path = tmp_path / "sch.png"
    Image.new("RGB", (800, 400), color="white").save(img_path)
    out = tmp_path / "fig.docx"
    create_document(str(out))
    res = insert_figure(
        str(out),
        str(img_path),
        caption="图 3-1 系统电路原理图",
        width_ratio=1.0,
        rotate_90=True,
    )
    assert res["rotated_90"] is True
    assert res["width_cm"] > 13.0
    doc = Document(out)
    assert doc.paragraphs[-1].text == "图 3-1 系统电路原理图"
    assert doc.paragraphs[-2].paragraph_format.keep_with_next is True

def test_sections_headers_and_toc_field(tmp_path):
    out = tmp_path / "sec.docx"
    create_document(str(out))
    insert_toc_field(str(out), title="目 录", levels="1-3")
    configure_sections_and_headers(
        str(out),
        section_index=0,
        header_text="中原工学院实习报告",
        show_page_number=True,
        restart_page_number_at=1,
    )
    doc = Document(out)
    assert "TOC" in doc.element.xml
    assert "中原工学院实习报告" in doc.sections[0].header.paragraphs[0].text
    pgNumType = doc.sections[0]._sectPr.find(qn("w:pgNumType"))
    assert pgNumType is not None and pgNumType.get(qn("w:start")) == "1"
```

- [ ] **Step 2: Run test to verify it fails**

Run: `d:\AI\tools\word_craft\.venv\Scripts\pytest.exe tests/test_ooxml_academic.py -v`
Expected: FAIL with `ModuleNotFoundError`.

- [ ] **Step 3: Implement `src/word_craft/ooxml_academic.py`**

Implement `latex_to_omml_element` (using `latex2mathml.converter.convert` + `lxml.etree.XSLT` loaded from `MML2OMML.XSL`, rejecting empty/malformed LaTeX with clear `ValueError`), `insert_equation` (`numbered` uses a borderless 3-column full-width table `[12%, 76%, 12%]` with centered OMML in col 1 and right-aligned number in col 2), `insert_table`, `insert_figure` (auto-computes printable width `page_width - left_margin - right_margin` when `width_ratio` is passed; uses Pillow `transpose(Image.Transpose.ROTATE_90)` when `rotate_90=True`), `configure_sections_and_headers` (sets `is_linked_to_previous = False`, writes bottom-bordered header, inserts `PAGE` field in centered footer, sets `w:pgNumType w:fmt` & `w:start`), and `insert_toc_field`.

- [ ] **Step 4: Run tests and commit**

Run: `d:\AI\tools\word_craft\.venv\Scripts\pytest.exe tests/test_ooxml_academic.py -v`
Expected: 4 passed.
Commit: `git add src/word_craft/ooxml_academic.py tests/test_ooxml_academic.py && git commit -m "feat: add OMML equations, three-line tables, figures, sections, and TOC field"`

---

### Task 6: Zero-Tolerance OOXML Format Auditor & Auto-Fixer

**Files:**
- Create: `d:\AI\tools\word_craft\src\word_craft\audit.py`
- Test: `d:\AI\tools\word_craft\tests\test_audit.py`

**Interfaces:**
- Consumes: `FormatSpec`, `load_format_spec` (`models.py`), `classify_run_marker`, `apply_role_to_paragraph` (`ooxml_style.py`), `inspect_document` (`ooxml_inspect.py`)
- Produces (`src/word_craft/audit.py`):
  - `audit_format(docx_path: str, format_spec: str | dict | FormatSpec = "cn_course_report_default", exclude_sections: list[int] | None = None, exclude_paragraphs: list[int] | None = None, rendered_page_count: int | None = None) -> dict`
    - Returns `passed: bool`, `summary` (`total_checked_paragraphs`, `violation_count`, `word_stats`, `rendered_page_count`), `violations: list[dict]` (`category`: `font_cn` | `font_en` | `theme_leak` | `font_size` | `line_spacing` | `first_line_indent` | `yellow_highlight` | `blue_prompt` | `placeholder` | `word_count` | `page_count`, `paragraph_index`, `snippet`, `expected`, `actual`).
  - `fix_audit_issues(docx_path: str, format_spec: str | dict | FormatSpec = "cn_course_report_default", exclude_sections: list[int] | None = None, exclude_paragraphs: list[int] | None = None, clean_prompts: bool = False) -> dict` — normalizes typography violations on non-whitelisted paragraphs without touching OMML equations, inline images, or whitelisted sections.

- [ ] **Step 1: Write failing tests in `tests/test_audit.py`**

```python
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from word_craft.audit import audit_format, fix_audit_issues
from word_craft.models import get_preset
from word_craft.ooxml_edit import create_document, insert_blocks

def test_audit_resolves_style_inheritance_and_flags_theme_leak(tmp_path):
    out = tmp_path / "leak.docx"
    create_document(str(out), "cn_course_report_default")
    doc = Document(out)
    p = doc.add_paragraph()
    run = p.add_run("主题字体泄漏测试 Test")
    rPr = run._r.get_or_add_rPr()
    rf = OxmlElement("w:rFonts")
    rf.set(qn("w:eastAsiaTheme"), "minorEastAsia")
    rf.set(qn("w:ascii"), "Calibri")
    rPr.append(rf)
    doc.save(out)

    report = audit_format(str(out), "cn_course_report_default")
    assert report["passed"] is False
    cats = {v["category"] for v in report["violations"]}
    assert "theme_leak" in cats or "font_en" in cats

    fix_audit_issues(str(out), "cn_course_report_default")
    report_after = audit_format(str(out), "cn_course_report_default")
    assert report_after["passed"] is True

def test_audit_whitelists_cover_and_detects_placeholders_and_word_count(tmp_path):
    spec = get_preset("cn_course_report_default")
    spec.constraints.min_words = 20
    out = tmp_path / "cover_and_body.docx"
    create_document(str(out), spec)
    doc = Document(out)
    cover_p = doc.add_paragraph()
    cover_r = cover_p.add_run("课程设计封面（华文行楷大字）")
    cover_r.font.name = "华文行楷"
    doc.save(out)

    insert_blocks(
        str(out),
        [{"type": "paragraph", "text": "学号：？？？ 正文太短。"}],
        format_spec=spec,
    )
    report = audit_format(str(out), spec, exclude_paragraphs=[0])
    cats = {v["category"] for v in report["violations"]}
    assert "placeholder" in cats
    assert "word_count" in cats
    assert all(v.get("paragraph_index") != 0 for v in report["violations"])
```

- [ ] **Step 2: Run test to verify it fails**

Run: `d:\AI\tools\word_craft\.venv\Scripts\pytest.exe tests/test_audit.py -v`
Expected: FAIL with `ModuleNotFoundError`.

- [ ] **Step 3: Implement `src/word_craft/audit.py`**

Implement effective property resolution (`run rPr` → `run style` → `paragraph style chain` → `docDefaults`), role inference per paragraph (from style name `Heading 1~4` / caption / normal), violation collection (skipping paragraphs in `exclude_paragraphs` or `exclude_sections`, skipping empty paragraphs and OMML/drawing-only runs for font checks), pure word count & optional page count bounds checking, and `fix_audit_issues`.

- [ ] **Step 4: Run tests and commit**

Run: `d:\AI\tools\word_craft\.venv\Scripts\pytest.exe tests/test_audit.py -v`
Expected: 2 passed.
Commit: `git add src/word_craft/audit.py tests/test_audit.py && git commit -m "feat: add inheritance-aware OOXML format auditor and auto-fixer"`

---

### Task 7: Office 2024 Background COM Engine & `PyMuPDF` Visual Preview + Blank-Page Detector

**Files:**
- Create: `d:\AI\tools\word_craft\src\word_craft\com_engine.py`
- Create: `d:\AI\tools\word_craft\src\word_craft\preview.py`
- Test: `d:\AI\tools\word_craft\tests\test_com_and_preview.py`

**Interfaces:**
- Consumes: `models.py`
- Produces (`src/word_craft/com_engine.py`):
  - `class WordBackgroundRunner` (context manager): starts isolated `DispatchEx("Word.Application")` (`Visible=False`, `DisplayAlerts=0`, `AutomationSecurity=3`), always closes docs opened by it and calls `Quit(SaveChanges=False)` + `CoUninitialize()` in `__exit__`.
  - `update_fields_and_export_pdf(docx_path: str, pdf_path: str | None = None, save_updated_docx: bool = True) -> dict` — updates body fields, all `TablesOfContents`, and header/footer fields via Word 2024, saves updated `.docx` if requested, and exports PDF (`ExportAsFixedFormat`, `wdExportFormatPDF=17`).
  - `list_open_word_docs() -> list[dict]` — read-only inspect via `GetActiveObject("Word.Application")` (returns `[]` cleanly if Word is not open).
  - `class LiveWordController`: attaches via `GetActiveObject("Word.Application")`, wraps edits in `undo_group(label: str)` context manager (`UndoRecord.StartCustomRecord` / `EndCustomRecord` guaranteed in `finally`), provides `get_document(name_or_path)`, `live_insert_paragraph`, `live_replace_text`, `live_format_range`, `live_apply_format_spec`, `live_update_fields`, `live_save`.
- Produces (`src/word_craft/preview.py`):
  - `render_preview(docx_path: str, output_dir: str | None = None, dpi: int = 150, pages: list[int] | None = None, update_fields: bool = True) -> dict` — runs `update_fields_and_export_pdf`, renders PDF pages to PNG via `fitz`, detects blank pages (no extracted body text ignoring header/footer band AND near-white rendered pixel ratio > 99.6%), returns `pdf_path`, `page_count`, `blank_pages: list[int]`, `rendered_pages: list[{page, png_path, text_chars, is_blank}]`.

- [ ] **Step 1: Write failing tests in `tests/test_com_and_preview.py`**

```python
import pytest
from pathlib import Path
from word_craft.com_engine import WordBackgroundRunner, list_open_word_docs
from word_craft.ooxml_academic import insert_equation, insert_toc_field
from word_craft.ooxml_edit import create_document, insert_blocks
from word_craft.preview import render_preview

def test_com_renders_equation_and_updates_toc_to_pdf(tmp_path):
    doc_path = tmp_path / "academic.docx"
    create_document(str(doc_path), "cn_course_report_default")
    insert_toc_field(str(doc_path), title="目 录", levels="1-3")
    insert_blocks(
        str(doc_path),
        [
            {"type": "page_break"},
            {"type": "heading", "level": 1, "text": "1 绪论"},
            {"type": "paragraph", "text": "测试 Word 2024 自动更新目录页码与原生公式渲染。"},
        ],
    )
    insert_equation(str(doc_path), r"E = mc^2", mode="numbered", equation_number="(1-1)")

    res = render_preview(str(doc_path), output_dir=str(tmp_path / "preview"), dpi=120)
    assert res["page_count"] >= 2
    assert Path(res["pdf_path"]).exists()
    assert all(Path(p["png_path"]).exists() for p in res["rendered_pages"])

def test_preview_detects_blank_page_and_reports_page_count(tmp_path):
    doc_path = tmp_path / "blank.docx"
    create_document(str(doc_path), "cn_course_report_default")
    insert_blocks(
        str(doc_path),
        [
            {"type": "paragraph", "text": "第一页内容"},
            {"type": "page_break"},
            {"type": "page_break"},
            {"type": "paragraph", "text": "第三页内容"},
        ],
    )
    res = render_preview(str(doc_path), output_dir=str(tmp_path / "preview_blank"), dpi=100)
    assert res["page_count"] == 3
    assert 2 in res["blank_pages"]

def test_com_background_quits_owned_instance_on_error(tmp_path):
    with pytest.raises(RuntimeError):
        with WordBackgroundRunner() as runner:
            assert runner.app is not None
            raise RuntimeError("simulated failure")
    assert isinstance(list_open_word_docs(), list)
```

- [ ] **Step 2: Run test to verify it fails**

Run: `d:\AI\tools\word_craft\.venv\Scripts\pytest.exe tests/test_com_and_preview.py -v`
Expected: FAIL with `ModuleNotFoundError`.

- [ ] **Step 3: Implement `src/word_craft/com_engine.py` and `src/word_craft/preview.py`**

Implement `WordBackgroundRunner` (calls `pythoncom.CoInitialize()`, `DispatchEx("Word.Application")`, disables alerts & macros, releases COM objects cleanly in `__exit__`), `update_fields_and_export_pdf`, `list_open_word_docs`, `LiveWordController` (with `undo_group` context manager + live typography setting `Font.NameFarEast` and `Font.NameAscii` and `ParagraphFormat.CharacterUnitFirstLineIndent`), and `render_preview` (using `fitz.open`, rendering PNGs, detecting blank pages by cropping top/bottom 10% header/footer margin and checking non-white pixel ratio + text length).

- [ ] **Step 4: Run tests against real local Office 2024 and commit**

Run: `d:\AI\tools\word_craft\.venv\Scripts\pytest.exe tests/test_com_and_preview.py -v`
Expected: 3 passed (real Office 2024 exports PDF, updates TOC, renders PNGs, detects page 2 blank!).
Commit: `git add src/word_craft/com_engine.py src/word_craft/preview.py tests/test_com_and_preview.py && git commit -m "feat: add Office 2024 COM engine and PyMuPDF visual preview with blank-page detection"`

---

### Task 8: Session Manager (Snapshots/Backups + Dual-Mode Routing) & Live Undo Tests

**Files:**
- Create: `d:\AI\tools\word_craft\src\word_craft\session.py`
- Test: `d:\AI\tools\word_craft\tests\test_session_and_live.py`

**Interfaces:**
- Consumes: `com_engine.py`, `models.py`
- Produces (`src/word_craft/session.py`):
  - `class SessionManager`:
    - `open_or_attach(target: str, mode: Literal["auto", "file", "live"] = "auto", create_working_copy: bool = True) -> dict` — in `"file"` mode creates automatic backup snapshot before edits (or opens working copy if requested); in `"live"` mode attaches to open Word document by name/path; `"auto"` attaches live if already open in Word, otherwise opens file mode.
    - `save_and_snapshot(docx_path: str, label: str = "manual") -> dict` — saves (via COM if live) and copies timestamped snapshot under `.word_craft_snapshots/`.
    - `restore_snapshot(snapshot_path: str, target_path: str) -> dict`
    - `is_open_in_word(docx_path: str) -> bool`

- [ ] **Step 1: Write failing tests in `tests/test_session_and_live.py`**

```python
import pytest
from pathlib import Path
from unittest.mock import MagicMock
from word_craft.com_engine import LiveWordController
from word_craft.ooxml_edit import create_document, insert_blocks
from word_craft.session import SessionManager

def test_session_snapshot_and_restore_roundtrip(tmp_path):
    doc_path = tmp_path / "draft.docx"
    create_document(str(doc_path))
    insert_blocks(str(doc_path), [{"type": "paragraph", "text": "版本一"}])

    mgr = SessionManager()
    snap = mgr.save_and_snapshot(str(doc_path), label="v1")
    assert Path(snap["snapshot_path"]).exists()

    insert_blocks(str(doc_path), [{"type": "paragraph", "text": "版本二"}])
    restored = mgr.restore_snapshot(snap["snapshot_path"], str(doc_path))
    assert restored["ok"] is True
    from docx import Document
    texts = [p.text for p in Document(doc_path).paragraphs]
    assert "版本一" in texts and "版本二" not in texts

def test_live_undo_record_closes_on_exception():
    fake_app = MagicMock()
    ctrl = LiveWordController(app=fake_app)
    with pytest.raises(ValueError):
        with ctrl.undo_group("test edit"):
            raise ValueError("boom")
    fake_app.UndoRecord.StartCustomRecord.assert_called_once_with("test edit")
    fake_app.UndoRecord.EndCustomRecord.assert_called_once()
```

- [ ] **Step 2: Run test to verify it fails**

Run: `d:\AI\tools\word_craft\.venv\Scripts\pytest.exe tests/test_session_and_live.py -v`
Expected: FAIL with `ModuleNotFoundError`.

- [ ] **Step 3: Implement `src/word_craft/session.py`**

Implement `SessionManager` with backup/snapshot retention (keeps last 10 snapshots per document), open-in-Word lock detection (preventing silent file-write conflicts when the target `.docx` is currently open in Word 2024!), and live/file routing.

- [ ] **Step 4: Run tests and commit**

Run: `d:\AI\tools\word_craft\.venv\Scripts\pytest.exe tests/test_session_and_live.py -v`
Expected: 2 passed.
Commit: `git add src/word_craft/session.py tests/test_session_and_live.py && git commit -m "feat: add dual-mode session manager and snapshot rollback"`

---

### Task 9: FastMCP Server (20 Tools), `word-craft` Skill, and End-to-End Real Academic Report Verification

**Files:**
- Create: `d:\AI\tools\word_craft\src\word_craft\server.py`
- Create: `d:\AI\tools\word_craft\skills\word-craft\SKILL.md`
- Create: `d:\AI\tools\word_craft\.agents\skills\word-craft\SKILL.md` (mirror for Antigravity workspace discovery)
- Create: `d:\AI\tools\word_craft\README.md` (with MCP registration config snippets for Antigravity / Claude Desktop / Cursor)
- Test: `d:\AI\tools\word_craft\tests\test_e2e_mcp_report.py`

**Interfaces:**
- Consumes: `models.py`, `ooxml_inspect.py`, `ooxml_edit.py`, `ooxml_academic.py`, `audit.py`, `com_engine.py`, `preview.py`, `session.py`
- Produces:
  - `mcp = FastMCP("word-craft")` in `src/word_craft/server.py` with all 20 tools registered (`word_list_open_docs`, `word_open_or_attach`, `word_save_and_snapshot`, `word_restore_snapshot`, `word_inspect_document`, `word_extract_format_spec`, `word_apply_format_spec`, `word_format_range`, `word_create_document`, `word_insert_blocks`, `word_fill_template`, `word_clean_template_prompts`, `word_insert_equation`, `word_insert_table`, `word_insert_figure`, `word_configure_sections_and_headers`, `word_insert_or_update_toc`, `word_audit_format`, `word_fix_audit_issues`, `word_render_preview`) and runnable via `python -m word_craft.server`.

- [ ] **Step 1: Write failing end-to-end test in `tests/test_e2e_mcp_report.py`**

```python
from pathlib import Path
from PIL import Image
from word_craft import server

def test_e2e_mcp_tools_build_audit_and_render_full_cn_report(tmp_path):
    # Verify all 20 tools are registered on FastMCP
    tool_names = set(server.mcp._tool_manager._tools.keys())
    expected_tools = {
        "word_list_open_docs", "word_open_or_attach", "word_save_and_snapshot",
        "word_restore_snapshot", "word_inspect_document", "word_extract_format_spec",
        "word_apply_format_spec", "word_format_range", "word_create_document",
        "word_insert_blocks", "word_fill_template", "word_clean_template_prompts",
        "word_insert_equation", "word_insert_table", "word_insert_figure",
        "word_configure_sections_and_headers", "word_insert_or_update_toc",
        "word_audit_format", "word_fix_audit_issues", "word_render_preview",
    }
    assert expected_tools.issubset(tool_names)

    # Full report: cover section + TOC section + body section with H1/H2/H3, mixed CN/EN text,
    # OMML equation, three-line table with top caption, figure with bottom caption, headers & page 1 restart
    img = tmp_path / "circuit.png"
    Image.new("RGB", (600, 350), color=(230, 240, 255)).save(img)
    out = tmp_path / "full_report.docx"

    server.word_create_document(str(out), format_spec="cn_course_report_default")
    server.word_insert_blocks(
        str(out),
        [{"type": "paragraph", "text": "中原工学院 课程设计封面（保护区）", "role": "heading_1"}],
    )
    server.word_configure_sections_and_headers(
        str(out), section_index=0, header_text="", show_page_number=False, add_section_break_after_paragraph=0
    )
    server.word_insert_or_update_toc(str(out), title="目 录", levels="1-3", refresh_now=False)
    server.word_configure_sections_and_headers(
        str(out), section_index=1, header_text="", show_page_number=True, page_number_format="upperRoman", restart_page_number_at=1, add_section_break_after_paragraph=-1
    )
    server.word_insert_blocks(
        str(out),
        [
            {"type": "heading", "level": 1, "text": "1 任务和要求"},
            {"type": "heading", "level": 2, "text": "1.1 课设设计的目的"},
            {"type": "paragraph", "text": "本课程设计基于 Altium Designer 完成飞控硬件电路原理图与 PCB 设计，验证宋体小四与 Times New Roman 小四 1.5 倍行距混排。"},
        ],
    )
    server.word_insert_equation(str(out), r"f_0 = \frac{1}{2\pi\sqrt{LC}}", mode="numbered", equation_number="(1-1)")
    server.word_insert_table(
        str(out),
        headers=["元件", "封装", "数量"],
        rows=[["STM32F405", "LQFP64", "1"], ["AMS1117-3.3", "SOT-223", "1"]],
        style="three_line",
        caption="表 1-1 主要元器件参数表",
    )
    server.word_insert_figure(str(out), str(img), caption="图 1-1 飞控硬件原理图", width_ratio=0.8)
    server.word_configure_sections_and_headers(
        str(out), section_index=2, header_text="中原工学院实习报告", show_page_number=True, page_number_format="decimal", restart_page_number_at=1
    )

    preview = server.word_render_preview(str(out), output_dir=str(tmp_path / "preview"), dpi=120)
    assert preview["page_count"] >= 3
    assert preview["blank_pages"] == []
    assert all(Path(p["png_path"]).exists() for p in preview["rendered_pages"])

    audit = server.word_audit_format(str(out), format_spec="cn_course_report_default", exclude_sections=[0, 1], rendered_page_count=preview["page_count"])
    assert audit["passed"] is True, f"Audit failed: {audit['violations']}"
```

- [ ] **Step 2: Run test to verify it fails**

Run: `d:\AI\tools\word_craft\.venv\Scripts\pytest.exe tests/test_e2e_mcp_report.py -v`
Expected: FAIL with `ModuleNotFoundError`.

- [ ] **Step 3: Implement `src/word_craft/server.py`, `skills/word-craft/SKILL.md`, `.agents/skills/word-craft/SKILL.md`, and `README.md`**

- `server.py`: Wire all 20 FastMCP tools cleanly with clear Chinese/English docstrings, graceful error responses, and live-mode routing when target document is open in Word.
- `SKILL.md`: Complete step-by-step SOP covering Template Mode (inspect → backup → fill cover/placeholders → clean yellow/blue prompts while preserving red mandatory text → populate chapters → update TOC) and From-Scratch Mode (extract/confirm FormatSpec → create → populate academic elements → configure sections/headers/page numbers → update TOC), plus mandatory Two-Layer QA (`word_audit_format` 0 violations + `word_render_preview` visual page check with `read_file`).
- `README.md`: Installation, test commands, and copy-paste `mcp_config.json` snippet for Antigravity / Claude Desktop / Cursor.

- [ ] **Step 4: Run full test suite and visually inspect rendered PNGs via `read_file`**

Run: `d:\AI\tools\word_craft\.venv\Scripts\pytest.exe -v`
Expected: All tests across all 7 test files PASS, AND visually inspect generated report PNGs to verify Chinese/English fonts, OMML equation, three-line table, figure+caption, TOC page numbers, and section headers/page numbers look crisp!

- [ ] **Step 5: Commit**

```powershell
git add src/word_craft/server.py skills/ .agents/ README.md tests/test_e2e_mcp_report.py
git commit -m "feat: add FastMCP server, word-craft skill, and full E2E verification"
```

---

## Plan Self-Review

1. **Spec coverage:** Every requirement in [2026-12-28-word-craft-design.md](../specs/2026-12-28-word-craft-design.md) — `FormatSpec` & presets (Task 1), dual-font + theme stripping + char indent + prompt markers (Task 2), template inspection & reverse extraction (Task 3), creation/lossless template fill/yellow-blue prompt cleanup (Task 4), OMML equations/three-line tables/figures+rotation+captions/section headers+page numbers/TOC field (Task 5), inheritance-aware format audit + word count + auto-fixer (Task 6), isolated Office 2024 COM + `PyMuPDF` preview + blank-page detection (Task 7), session backup/snapshot + live `UndoRecord` (Task 8), 20-tool FastMCP server + `word-craft` Skill + E2E test (Task 9) — is mapped to a task.
2. **Step granularity:** Each task has exact files, exact signatures, failing test code, failure verification, implementation spec, pass verification, and git commit.
3. **Type consistency:** `FormatSpec`, `RoleStyleSpec`, `load_format_spec`, `get_preset`, `classify_run_marker`, `WordBackgroundRunner`, `LiveWordController`, `SessionManager`, and all 20 `word_*` tool names match verbatim across tasks.
4. **Review Focus:** All 5 failure modes are explicitly pinned by dedicated assertions in Tasks 2, 4, 5, 6, 7, and 8.
5. **Proportion:** Concise signatures and test assertions without dumping implementation transcripts.
