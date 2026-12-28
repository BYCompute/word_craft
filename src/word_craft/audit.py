"""Inheritance-aware OOXML format auditor and safe auto-fixer."""

from __future__ import annotations

import re
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn

from word_craft.models import FormatSpec, RoleStyleSpec, load_format_spec
from word_craft.ooxml_edit import (
    _apply_styles_from_spec,
    _infer_role_name_for_paragraph,
    clean_template_prompts,
)
from word_craft.ooxml_inspect import count_words, get_paragraph_section_map
from word_craft.ooxml_style import (
    THEME_FONT_ATTRS,
    apply_role_to_paragraph,
    classify_run_marker,
)

_CJK_CHAR_RE = re.compile(r"[\u4e00-\u9fff\u3400-\u4dbf]")
_ASCII_ALNUM_RE = re.compile(r"[A-Za-z0-9]")


def _style_chain(style) -> list:
    chain = []
    seen = set()
    cur = style
    while cur is not None and id(cur._element) not in seen:
        seen.add(id(cur._element))
        chain.append(cur)
        cur = getattr(cur, "base_style", None)
    return chain


def _get_doc_defaults_rpr(doc: Document):
    dd = doc.styles.element.find(qn("w:docDefaults"))
    if dd is None:
        return None
    rpr_def = dd.find(qn("w:rPrDefault"))
    if rpr_def is None:
        return None
    return rpr_def.find(qn("w:rPr"))


def _resolve_effective_run_props(run, paragraph, doc: Document) -> dict:
    """Resolve effective font properties: run rPr -> run style -> paragraph style -> docDefaults."""
    sources = []
    run_rpr = run._r.find(qn("w:rPr"))
    if run_rpr is not None:
        sources.append(run_rpr)
    for st in _style_chain(getattr(run, "style", None)):
        rpr = st._element.find(qn("w:rPr"))
        if rpr is not None:
            sources.append(rpr)
    for st in _style_chain(getattr(paragraph, "style", None)):
        rpr = st._element.find(qn("w:rPr"))
        if rpr is not None:
            sources.append(rpr)
    dd_rpr = _get_doc_defaults_rpr(doc)
    if dd_rpr is not None:
        sources.append(dd_rpr)

    cn_font = None
    en_font = None
    size_pt = None
    theme_leaks: list[str] = []

    for rpr in sources:
        rf = rpr.find(qn("w:rFonts"))
        if rf is not None:
            for attr in THEME_FONT_ATTRS:
                val = rf.get(qn(attr))
                if val:
                    if attr == "w:eastAsiaTheme" and cn_font is None:
                        theme_leaks.append(f"{attr}={val}")
                    elif attr in ("w:asciiTheme", "w:hAnsiTheme") and en_font is None:
                        theme_leaks.append(f"{attr}={val}")
                    elif attr == "w:cstheme":
                        theme_leaks.append(f"{attr}={val}")
            if cn_font is None and rf.get(qn("w:eastAsia")):
                cn_font = rf.get(qn("w:eastAsia"))
            if en_font is None and (rf.get(qn("w:ascii")) or rf.get(qn("w:hAnsi"))):
                en_font = rf.get(qn("w:ascii")) or rf.get(qn("w:hAnsi"))
        if size_pt is None:
            sz = rpr.find(qn("w:sz"))
            if sz is not None and sz.get(qn("w:val")):
                try:
                    size_pt = int(sz.get(qn("w:val"))) / 2.0
                except ValueError:
                    pass

    return {
        "cn_font": cn_font,
        "en_font": en_font,
        "size_pt": size_pt,
        "theme_leaks": sorted(set(theme_leaks)),
    }


def _resolve_effective_paragraph_layout(paragraph) -> dict:
    """Resolve effective spacing and firstLineChars: pPr -> paragraph style chain."""
    sources = []
    ppr = paragraph._p.find(qn("w:pPr"))
    if ppr is not None:
        sources.append(ppr)
    for st in _style_chain(getattr(paragraph, "style", None)):
        sp = st._element.find(qn("w:pPr"))
        if sp is not None:
            sources.append(sp)

    line_type = None
    line_value = None
    first_line_chars = None

    for el in sources:
        if line_value is None:
            spacing = el.find(qn("w:spacing"))
            if spacing is not None and spacing.get(qn("w:line")):
                try:
                    raw = int(spacing.get(qn("w:line")))
                    rule = spacing.get(qn("w:lineRule")) or "auto"
                    if rule == "exact":
                        line_type = "exact"
                        line_value = round(raw / 20.0, 2)
                    else:
                        line_type = "multiple"
                        line_value = round(raw / 240.0, 2)
                except ValueError:
                    pass
        if first_line_chars is None:
            ind = el.find(qn("w:ind"))
            if ind is not None and ind.get(qn("w:firstLineChars")) is not None:
                try:
                    first_line_chars = round(int(ind.get(qn("w:firstLineChars"))) / 100.0, 2)
                except ValueError:
                    pass

    return {
        "line_spacing_type": line_type,
        "line_spacing_value": line_value,
        "first_line_chars": first_line_chars,
    }


def _is_non_text_only_run(run) -> bool:
    if run.text and run.text.strip():
        return False
    r_el = run._r
    for tag in ("w:drawing", "w:pict", "w:object", "w:fldChar", "w:instrText", "w:br", "w:tab"):
        if r_el.find(qn(tag)) is not None:
            return True
    return True


def _paragraph_is_only_object_or_field(p) -> bool:
    if p.text.strip():
        return False
    for tag in ("w:drawing", "w:pict", "m:oMath", "m:oMathPara", "w:fldChar"):
        if p._p.find(f".//{qn(tag)}") is not None:
            return True
    return True


def audit_format(
    docx_path: str,
    format_spec: str | dict | FormatSpec = "cn_course_report_default",
    exclude_sections: list[int] | None = None,
    exclude_paragraphs: list[int] | None = None,
    rendered_page_count: int | None = None,
) -> dict:
    """Audit a .docx file against FormatSpec with full style-inheritance resolution."""
    spec = load_format_spec(format_spec)
    path = Path(docx_path).resolve()
    doc = Document(str(path))
    sec_map = get_paragraph_section_map(doc)
    excl_s = set(exclude_sections or [])
    excl_p = set(exclude_paragraphs or [])
    constraints = spec.constraints

    violations: list[dict] = []
    checked_paragraphs = 0
    checked_text_parts: list[str] = []

    for idx, p in enumerate(doc.paragraphs):
        if idx in excl_p:
            continue
        sec_idx = sec_map[idx] if idx < len(sec_map) else 0
        if sec_idx in excl_s:
            continue
        if not p.text.strip() or _paragraph_is_only_object_or_field(p):
            continue

        # Skip TOC field display paragraphs (both instrText and TOC 1..9 generated styles)
        style_name_lower = (p.style.name if p.style else "").strip().lower()
        if style_name_lower.startswith("toc"):
            continue
        if p._p.find(f".//{qn('w:instrText')}") is not None:
            instr = "".join(el.text or "" for el in p._p.findall(f".//{qn('w:instrText')}"))
            if "TOC" in instr.upper():
                continue

        checked_paragraphs += 1
        text = p.text
        checked_text_parts.append(text)
        snippet = text.strip()[:60]
        role_name = _infer_role_name_for_paragraph(p, spec)
        role = spec.roles.get(role_name) or spec.roles.get("body") or RoleStyleSpec()

        # Check placeholders
        for token in constraints.forbid_placeholders:
            if token and token in text:
                violations.append(
                    {
                        "category": "placeholder",
                        "paragraph_index": idx,
                        "snippet": snippet,
                        "expected": f"no placeholder {token!r}",
                        "actual": f"found {token!r}",
                    }
                )

        # Paragraph layout checks (skip exact spacing check for figure/equation wrapper empty text)
        layout = _resolve_effective_paragraph_layout(p)
        if role.line_spacing_type == layout["line_spacing_type"]:
            if layout["line_spacing_value"] is not None and abs(
                layout["line_spacing_value"] - role.line_spacing_value
            ) > 0.05:
                violations.append(
                    {
                        "category": "line_spacing",
                        "paragraph_index": idx,
                        "snippet": snippet,
                        "expected": f"{role.line_spacing_type}:{role.line_spacing_value}",
                        "actual": f"{layout['line_spacing_type']}:{layout['line_spacing_value']}",
                    }
                )
        elif layout["line_spacing_value"] is not None:
            violations.append(
                {
                    "category": "line_spacing",
                    "paragraph_index": idx,
                    "snippet": snippet,
                    "expected": f"{role.line_spacing_type}:{role.line_spacing_value}",
                    "actual": f"{layout['line_spacing_type']}:{layout['line_spacing_value']}",
                }
            )

        if role_name == "body" and role.first_line_chars > 0:
            actual_ind = layout["first_line_chars"]
            if actual_ind is None or abs(actual_ind - role.first_line_chars) > 0.15:
                violations.append(
                    {
                        "category": "first_line_indent",
                        "paragraph_index": idx,
                        "snippet": snippet,
                        "expected": f"{role.first_line_chars} chars",
                        "actual": f"{actual_ind} chars" if actual_ind is not None else "unset",
                    }
                )

        # Run-level typography & prompt markers
        for run in p.runs:
            if _is_non_text_only_run(run):
                continue
            r_text = run.text
            marker = classify_run_marker(run)
            if constraints.forbid_yellow_highlight and marker == "yellow_highlight":
                violations.append(
                    {
                        "category": "yellow_highlight",
                        "paragraph_index": idx,
                        "snippet": r_text.strip()[:60],
                        "expected": "no yellow highlight prompt",
                        "actual": "yellow_highlight",
                    }
                )
            if constraints.forbid_blue_prompt and marker == "blue_prompt":
                violations.append(
                    {
                        "category": "blue_prompt",
                        "paragraph_index": idx,
                        "snippet": r_text.strip()[:60],
                        "expected": "no blue prompt text",
                        "actual": "blue_prompt",
                    }
                )

            eff = _resolve_effective_run_props(run, p, doc)
            if eff["theme_leaks"]:
                violations.append(
                    {
                        "category": "theme_leak",
                        "paragraph_index": idx,
                        "snippet": r_text.strip()[:60],
                        "expected": "explicit fonts with no *Theme overrides",
                        "actual": ", ".join(eff["theme_leaks"]),
                    }
                )

            has_cn = bool(_CJK_CHAR_RE.search(r_text))
            has_en = bool(_ASCII_ALNUM_RE.search(r_text))
            if has_cn and eff["cn_font"] != role.cn_font:
                violations.append(
                    {
                        "category": "font_cn",
                        "paragraph_index": idx,
                        "snippet": r_text.strip()[:60],
                        "expected": role.cn_font,
                        "actual": eff["cn_font"] or "unset",
                    }
                )
            if has_en and eff["en_font"] != role.en_font:
                violations.append(
                    {
                        "category": "font_en",
                        "paragraph_index": idx,
                        "snippet": r_text.strip()[:60],
                        "expected": role.en_font,
                        "actual": eff["en_font"] or "unset",
                    }
                )
            if eff["size_pt"] is not None and abs(eff["size_pt"] - role.font_size_pt) > 0.25:
                violations.append(
                    {
                        "category": "font_size",
                        "paragraph_index": idx,
                        "snippet": r_text.strip()[:60],
                        "expected": f"{role.font_size_pt}pt",
                        "actual": f"{eff['size_pt']}pt",
                    }
                )

    # Include non-excluded table text in word count (deduplicating merged cells & skipping 1x3 oMath wrappers)
    omath_tag = "{http://schemas.openxmlformats.org/officeDocument/2006/math}oMath"
    cur_sec = 0
    seen_tcs: set[int] = set()
    for child in doc.element.body:
        if child.tag == qn("w:p"):
            ppr = child.find(qn("w:pPr"))
            if ppr is not None and ppr.find(qn("w:sectPr")) is not None:
                cur_sec += 1
        elif child.tag == qn("w:tbl") and cur_sec not in excl_s:
            if child.find(f".//{omath_tag}") is not None:
                rows_xml = child.findall(qn("w:tr"))
                if len(rows_xml) == 1 and len(rows_xml[0].findall(qn("w:tc"))) == 3:
                    continue
            for tc in child.findall(f".//{qn('w:tc')}"):
                tc_id = id(tc)
                if tc_id in seen_tcs:
                    continue
                seen_tcs.add(tc_id)
                ct = "".join(el.text or "" for el in tc.findall(f".//{qn('w:t')}")).strip()
                if ct:
                    checked_text_parts.append(ct)

    word_stats = count_words("\n".join(checked_text_parts))
    if constraints.min_words is not None and word_stats["total_words"] < constraints.min_words:
        violations.append(
            {
                "category": "word_count",
                "paragraph_index": None,
                "snippet": "document word count",
                "expected": f">= {constraints.min_words}",
                "actual": str(word_stats["total_words"]),
            }
        )
    if constraints.max_words is not None and word_stats["total_words"] > constraints.max_words:
        violations.append(
            {
                "category": "word_count",
                "paragraph_index": None,
                "snippet": "document word count",
                "expected": f"<= {constraints.max_words}",
                "actual": str(word_stats["total_words"]),
            }
        )

    if rendered_page_count is not None:
        if constraints.min_pages is not None and rendered_page_count < constraints.min_pages:
            violations.append(
                {
                    "category": "page_count",
                    "paragraph_index": None,
                    "snippet": "rendered page count",
                    "expected": f">= {constraints.min_pages}",
                    "actual": str(rendered_page_count),
                }
            )
        if constraints.max_pages is not None and rendered_page_count > constraints.max_pages:
            violations.append(
                {
                    "category": "page_count",
                    "paragraph_index": None,
                    "snippet": "rendered page count",
                    "expected": f"<= {constraints.max_pages}",
                    "actual": str(rendered_page_count),
                }
            )

    return {
        "passed": len(violations) == 0,
        "path": str(path),
        "format_spec": spec.name,
        "summary": {
            "total_checked_paragraphs": checked_paragraphs,
            "violation_count": len(violations),
            "word_stats": word_stats,
            "rendered_page_count": rendered_page_count,
        },
        "violations": violations,
    }


def fix_audit_issues(
    docx_path: str,
    format_spec: str | dict | FormatSpec = "cn_course_report_default",
    exclude_sections: list[int] | None = None,
    exclude_paragraphs: list[int] | None = None,
    clean_prompts: bool = False,
) -> dict:
    """Safely normalize typography/spacing/theme-leak issues across non-excluded paragraphs."""
    prompt_res = None
    if clean_prompts:
        prompt_res = clean_template_prompts(docx_path, remove_yellow=True, remove_blue=True, preserve_red=True)

    spec = load_format_spec(format_spec)
    path = Path(docx_path).resolve()
    doc = Document(str(path))
    _apply_styles_from_spec(doc, spec)

    excl_s = set(exclude_sections or [])
    excl_p = set(exclude_paragraphs or [])
    sec_map = get_paragraph_section_map(doc)

    fixed_paragraphs = 0
    for idx, p in enumerate(doc.paragraphs):
        if idx in excl_p:
            continue
        sec_idx = sec_map[idx] if idx < len(sec_map) else 0
        if sec_idx in excl_s:
            continue
        if not p.text.strip() or _paragraph_is_only_object_or_field(p):
            continue
        style_name_lower = (p.style.name if p.style else "").strip().lower()
        if style_name_lower.startswith("toc"):
            continue
        if p._p.find(f".//{qn('w:instrText')}") is not None:
            instr = "".join(el.text or "" for el in p._p.findall(f".//{qn('w:instrText')}"))
            if "TOC" in instr.upper():
                continue
        role_name = _infer_role_name_for_paragraph(p, spec)
        role = spec.roles.get(role_name) or spec.roles.get("body")
        if role is not None:
            apply_role_to_paragraph(p, role, apply_to_runs=True, preserve_run_colors=True)
            fixed_paragraphs += 1

    doc.save(str(path))
    return {
        "ok": True,
        "path": str(path),
        "fixed_paragraphs": fixed_paragraphs,
        "prompt_cleanup": prompt_res,
    }
