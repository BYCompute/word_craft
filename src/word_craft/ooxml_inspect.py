"""Document structure mapper, word counter, and reverse FormatSpec extractor."""

from __future__ import annotations

import re
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn

from word_craft.models import (
    FormatSpec,
    PageSetupSpec,
    RoleStyleSpec,
    get_preset,
)
from word_craft.ooxml_style import classify_run_marker

_CJK_RE = re.compile(r"[\u4e00-\u9fff\u3400-\u4dbf]")
_EN_WORD_RE = re.compile(r"[A-Za-z0-9]+(?:[-'][A-Za-z0-9]+)*")
_PLACEHOLDER_PATTERNS = (
    re.compile(r"\?{3,}"),
    re.compile(r"？{3,}"),
    re.compile(r"\{\{[^{}]+\}\}"),
    re.compile(r"_{3,}"),
)

_JC_REVERSE = {
    "left": "left",
    "start": "left",
    "center": "center",
    "right": "right",
    "end": "right",
    "both": "justify",
    "distribute": "justify",
}


def count_words(text: str) -> dict[str, int]:
    """Count pure Chinese characters and English/numeric words."""
    cn_chars = len(_CJK_RE.findall(text))
    en_words = len(_EN_WORD_RE.findall(text))
    return {
        "cn_chars": cn_chars,
        "en_words": en_words,
        "total_words": cn_chars + en_words,
    }


def get_paragraph_section_map(doc: Document) -> list[int]:
    """Map each top-level body paragraph index to its 0-based section index."""
    section_idx = 0
    mapping: list[int] = []
    for p in doc.paragraphs:
        mapping.append(section_idx)
        pPr = p._p.find(qn("w:pPr"))
        if pPr is not None and pPr.find(qn("w:sectPr")) is not None:
            section_idx += 1
    return mapping


def _find_placeholders(text: str) -> list[str]:
    tokens: list[str] = []
    for pat in _PLACEHOLDER_PATTERNS:
        for m in pat.finditer(text):
            tok = m.group(0)
            if tok not in tokens:
                tokens.append(tok)
    return tokens


def _heading_level_from_style(style_name: str | None) -> int | None:
    if not style_name:
        return None
    s = style_name.strip().lower()
    for lvl in range(1, 10):
        if s == f"heading {lvl}" or s == f"标题 {lvl}" or s == f"heading{lvl}":
            return lvl
    return None


def inspect_document(docx_path: str, max_paragraphs: int = 300) -> dict:
    """Inspect sections, headers/footers, outline, tables, placeholders, markers, and word count."""
    path = Path(docx_path).resolve()
    doc = Document(str(path))
    sec_map = get_paragraph_section_map(doc)

    sections = []
    for idx, sec in enumerate(doc.sections):
        header_text = "\n".join(p.text for p in sec.header.paragraphs if p.text.strip())
        footer_text = "\n".join(p.text for p in sec.footer.paragraphs if p.text.strip())
        sections.append(
            {
                "index": idx,
                "width_cm": round(sec.page_width.cm, 2) if sec.page_width else None,
                "height_cm": round(sec.page_height.cm, 2) if sec.page_height else None,
                "margin_top_cm": round(sec.top_margin.cm, 2) if sec.top_margin else None,
                "margin_bottom_cm": round(sec.bottom_margin.cm, 2) if sec.bottom_margin else None,
                "margin_left_cm": round(sec.left_margin.cm, 2) if sec.left_margin else None,
                "margin_right_cm": round(sec.right_margin.cm, 2) if sec.right_margin else None,
                "header_text": header_text,
                "footer_text": footer_text,
                "header_linked_to_previous": bool(sec.header.is_linked_to_previous),
                "footer_linked_to_previous": bool(sec.footer.is_linked_to_previous),
                "different_first_page": bool(sec.different_first_page_header_footer),
            }
        )

    outline = []
    paragraphs = []
    placeholders = []
    yellow_count = 0
    blue_count = 0
    red_count = 0
    yellow_samples: list[dict] = []
    blue_samples: list[dict] = []
    red_samples: list[dict] = []
    all_text_parts: list[str] = []

    for idx, p in enumerate(doc.paragraphs):
        text = p.text
        style_name = p.style.name if p.style else "Normal"
        if text.strip():
            all_text_parts.append(text)

        lvl = _heading_level_from_style(style_name)
        if lvl is not None and text.strip():
            outline.append({"paragraph_index": idx, "level": lvl, "text": text.strip()[:120]})

        p_markers: set[str] = set()
        for run in p.runs:
            if not run.text.strip():
                continue
            marker = classify_run_marker(run)
            if marker != "normal":
                p_markers.add(marker)
            if marker == "yellow_highlight":
                yellow_count += 1
                if len(yellow_samples) < 10:
                    yellow_samples.append({"paragraph_index": idx, "text": run.text[:80]})
            elif marker == "blue_prompt":
                blue_count += 1
                if len(blue_samples) < 10:
                    blue_samples.append({"paragraph_index": idx, "text": run.text[:80]})
            elif marker == "red_mandatory":
                red_count += 1
                if len(red_samples) < 10:
                    red_samples.append({"paragraph_index": idx, "text": run.text[:80]})

        for tok in _find_placeholders(text):
            placeholders.append(
                {"location": f"paragraph:{idx}", "text": text.strip()[:120], "token": tok}
            )

        if idx < max_paragraphs:
            paragraphs.append(
                {
                    "index": idx,
                    "section_index": sec_map[idx] if idx < len(sec_map) else 0,
                    "style": style_name,
                    "text": text[:160],
                    "markers": sorted(p_markers),
                }
            )

    tables = []
    for t_idx, table in enumerate(doc.tables):
        preview_rows = []
        for r_idx, row in enumerate(table.rows):
            row_texts = [c.text.strip().replace("\n", " ")[:40] for c in row.cells]
            if r_idx < 3:
                preview_rows.append(row_texts)
            for c_idx, cell in enumerate(row.cells):
                cell_text = cell.text.strip()
                if cell_text:
                    all_text_parts.append(cell_text)
                for tok in _find_placeholders(cell_text):
                    placeholders.append(
                        {
                            "location": f"table:{t_idx}:row:{r_idx}:col:{c_idx}",
                            "text": cell_text[:120],
                            "token": tok,
                        }
                    )
        tables.append(
            {
                "index": t_idx,
                "rows": len(table.rows),
                "cols": len(table.columns),
                "preview": preview_rows,
            }
        )

    word_stats = count_words("\n".join(all_text_parts))

    return {
        "path": str(path),
        "section_count": len(sections),
        "sections": sections,
        "paragraph_count": len(doc.paragraphs),
        "outline": outline,
        "paragraphs": paragraphs,
        "tables": tables,
        "placeholders": placeholders,
        "prompt_runs": {
            "yellow_highlight_count": yellow_count,
            "blue_prompt_count": blue_count,
            "red_mandatory_count": red_count,
            "yellow_samples": yellow_samples,
            "blue_samples": blue_samples,
            "red_samples": red_samples,
        },
        "word_stats": word_stats,
    }


def _extract_role_from_style(style, fallback: RoleStyleSpec) -> RoleStyleSpec:
    el = style._element
    rPr = el.find(qn("w:rPr"))
    pPr = el.find(qn("w:pPr"))

    cn_font = fallback.cn_font
    en_font = fallback.en_font
    font_size: str | float = fallback.font_size_pt
    bold = fallback.bold
    italic = fallback.italic
    color_hex = fallback.color_hex

    if rPr is not None:
        rf = rPr.find(qn("w:rFonts"))
        if rf is not None:
            cn_val = rf.get(qn("w:eastAsia"))
            en_val = rf.get(qn("w:ascii")) or rf.get(qn("w:hAnsi"))
            if cn_val:
                cn_font = cn_val
            if en_val:
                en_font = en_val
        sz = rPr.find(qn("w:sz"))
        if sz is not None and sz.get(qn("w:val")):
            try:
                font_size = int(sz.get(qn("w:val"))) / 2.0
            except ValueError:
                pass
        b = rPr.find(qn("w:b"))
        if b is not None:
            val = (b.get(qn("w:val")) or "1").lower()
            bold = val not in ("0", "false", "off")
        i_el = rPr.find(qn("w:i"))
        if i_el is not None:
            val = (i_el.get(qn("w:val")) or "1").lower()
            italic = val not in ("0", "false", "off")
        c_el = rPr.find(qn("w:color"))
        if c_el is not None and c_el.get(qn("w:val")) not in (None, "auto", "AUTO"):
            val = c_el.get(qn("w:val")).strip().lstrip("#").upper()
            if len(val) == 6:
                color_hex = val

    line_spacing_type = fallback.line_spacing_type
    line_spacing_value = fallback.line_spacing_value
    first_line_chars = fallback.first_line_chars
    space_before_pt = fallback.space_before_pt
    space_after_pt = fallback.space_after_pt
    alignment = fallback.alignment
    keep_with_next = fallback.keep_with_next

    if pPr is not None:
        spacing = pPr.find(qn("w:spacing"))
        if spacing is not None:
            if spacing.get(qn("w:before")):
                try:
                    space_before_pt = int(spacing.get(qn("w:before"))) / 20.0
                except ValueError:
                    pass
            if spacing.get(qn("w:after")):
                try:
                    space_after_pt = int(spacing.get(qn("w:after"))) / 20.0
                except ValueError:
                    pass
            line = spacing.get(qn("w:line"))
            rule = spacing.get(qn("w:lineRule")) or "auto"
            if line:
                try:
                    line_val = int(line)
                    if rule == "exact":
                        line_spacing_type = "exact"
                        line_spacing_value = round(line_val / 20.0, 2)
                    else:
                        line_spacing_type = "multiple"
                        line_spacing_value = round(line_val / 240.0, 2)
                except ValueError:
                    pass
        ind = pPr.find(qn("w:ind"))
        if ind is not None and ind.get(qn("w:firstLineChars")):
            try:
                first_line_chars = round(int(ind.get(qn("w:firstLineChars"))) / 100.0, 2)
            except ValueError:
                pass
        jc = pPr.find(qn("w:jc"))
        if jc is not None and jc.get(qn("w:val")) in _JC_REVERSE:
            alignment = _JC_REVERSE[jc.get(qn("w:val"))]
        if pPr.find(qn("w:keepNext")) is not None:
            keep_with_next = True

    return RoleStyleSpec(
        cn_font=cn_font,
        en_font=en_font,
        font_size=font_size,
        bold=bold,
        italic=italic,
        color_hex=color_hex,
        line_spacing_type=line_spacing_type,
        line_spacing_value=line_spacing_value,
        first_line_chars=first_line_chars,
        space_before_pt=space_before_pt,
        space_after_pt=space_after_pt,
        alignment=alignment,
        keep_with_next=keep_with_next,
    )


def extract_format_spec(docx_path: str, name: str = "extracted") -> FormatSpec:
    """Reverse-extract a best-effort FormatSpec from an existing .docx template."""
    path = Path(docx_path).resolve()
    doc = Document(str(path))
    base = get_preset("cn_course_report_default")

    page_setup = base.page_setup.model_copy(deep=True)
    if doc.sections:
        sec = doc.sections[-1]
        if sec.page_width and abs(sec.page_width.cm - 21.59) < 0.3:
            paper_size = "Letter"
        else:
            paper_size = "A4"
        page_setup = PageSetupSpec(
            paper_size=paper_size,
            margin_top_cm=round(sec.top_margin.cm, 2) if sec.top_margin else 2.54,
            margin_bottom_cm=round(sec.bottom_margin.cm, 2) if sec.bottom_margin else 2.54,
            margin_left_cm=round(sec.left_margin.cm, 2) if sec.left_margin else 3.17,
            margin_right_cm=round(sec.right_margin.cm, 2) if sec.right_margin else 3.17,
        )

    roles = {k: v.model_copy(deep=True) for k, v in base.roles.items()}
    style_role_map = {
        "Normal": "body",
        "Heading 1": "heading_1",
        "Heading 2": "heading_2",
        "Heading 3": "heading_3",
        "Heading 4": "heading_4",
    }
    for style_name, role_name in style_role_map.items():
        try:
            style = doc.styles[style_name]
        except KeyError:
            continue
        roles[role_name] = _extract_role_from_style(style, roles[role_name])

    return FormatSpec(
        name=name,
        description=f"Extracted from {path.name}",
        page_setup=page_setup,
        roles=roles,
        constraints=base.constraints.model_copy(deep=True),
    )
