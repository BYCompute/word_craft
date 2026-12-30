"""Document creation, FormatSpec application, block insertion, lossless fill, and prompt cleanup."""

from __future__ import annotations

import re
from pathlib import Path

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm
from docx.text.paragraph import Paragraph

from word_craft.models import FormatSpec, RoleStyleSpec, load_format_spec
from word_craft.ooxml_inspect import get_paragraph_section_map
from word_craft.ooxml_style import (
    apply_role_to_paragraph,
    apply_role_to_style,
    classify_run_marker,
    set_doc_defaults_fonts,
)


_FIG_CAPTION_RE = re.compile(r"^(?:图|附图|附录图|Figure|Fig\.)\s*[\dA-Za-z]")
_TBL_CAPTION_RE = re.compile(r"^(?:表|附表|附录表|Table)\s*[\dA-Za-z]")


def _looks_like_caption(text: str, regex: re.Pattern[str]) -> bool:
    if len(text) > 80:
        return False
    if text.endswith(("。", "；", "！", "?", "？", "!")):
        return False
    if "，" in text or "、" in text:
        return False
    return bool(regex.match(text))


def _infer_role_name_for_paragraph(paragraph, spec: FormatSpec) -> str:
    style_name = (paragraph.style.name if paragraph.style else "Normal").strip().lower()
    for lvl in (1, 2, 3, 4):
        if style_name in (f"heading {lvl}", f"标题 {lvl}", f"heading{lvl}"):
            key = f"heading_{lvl}"
            if key in spec.roles:
                return key
    txt = paragraph.text.strip()
    if "caption" in style_name or "题注" in style_name:
        if txt.startswith(("表", "附表", "附录表", "Table")) and "caption_table" in spec.roles:
            return "caption_table"
        if "caption_figure" in spec.roles:
            return "caption_figure"
    if _looks_like_caption(txt, _FIG_CAPTION_RE) and "caption_figure" in spec.roles:
        return "caption_figure"
    if _looks_like_caption(txt, _TBL_CAPTION_RE) and "caption_table" in spec.roles:
        return "caption_table"
    if style_name.startswith("toc") and "toc" in spec.roles:
        return "toc"
    return "body"


def _apply_page_setup(section, spec: FormatSpec) -> None:
    ps = spec.page_setup
    section.page_width = Cm(ps.page_width_cm)
    section.page_height = Cm(ps.page_height_cm)
    section.top_margin = Cm(ps.margin_top_cm)
    section.bottom_margin = Cm(ps.margin_bottom_cm)
    section.left_margin = Cm(ps.margin_left_cm)
    section.right_margin = Cm(ps.margin_right_cm)


def _apply_styles_from_spec(doc: Document, spec: FormatSpec) -> None:
    body_role = spec.roles.get("body")
    if body_role is not None:
        set_doc_defaults_fonts(doc, body_role)
        apply_role_to_style(doc.styles["Normal"], body_role)

    heading_map = {
        "heading_1": "Heading 1",
        "heading_2": "Heading 2",
        "heading_3": "Heading 3",
        "heading_4": "Heading 4",
    }
    for role_key, style_name in heading_map.items():
        if role_key in spec.roles:
            try:
                apply_role_to_style(doc.styles[style_name], spec.roles[role_key])
            except KeyError:
                continue


def create_document(
    output_path: str,
    format_spec: str | dict | FormatSpec = "cn_course_report_default",
) -> dict:
    """Create a new .docx initialized with FormatSpec page setup, docDefaults, and core styles."""
    spec = load_format_spec(format_spec)
    out = Path(output_path).resolve()
    out.parent.mkdir(parents=True, exist_ok=True)

    doc = Document()
    _apply_page_setup(doc.sections[0], spec)
    _apply_styles_from_spec(doc, spec)
    doc.save(str(out))
    return {
        "ok": True,
        "path": str(out),
        "format_spec": spec.name,
        "paper_size": spec.page_setup.paper_size,
    }


def apply_format_spec(
    docx_path: str,
    format_spec: str | dict | FormatSpec = "cn_course_report_default",
    exclude_paragraphs: list[int] | None = None,
    exclude_sections: list[int] | None = None,
) -> dict:
    """Enforce FormatSpec on document styles and non-excluded paragraphs."""
    spec = load_format_spec(format_spec)
    path = Path(docx_path).resolve()
    doc = Document(str(path))
    _apply_styles_from_spec(doc, spec)

    excl_p = set(exclude_paragraphs or [])
    excl_s = set(exclude_sections or [])
    sec_map = get_paragraph_section_map(doc)

    styled_count = 0
    for idx, p in enumerate(doc.paragraphs):
        if idx in excl_p:
            continue
        sec_idx = sec_map[idx] if idx < len(sec_map) else 0
        if sec_idx in excl_s:
            continue
        if not p.text.strip():
            continue
        role_name = _infer_role_name_for_paragraph(p, spec)
        role = spec.roles.get(role_name) or spec.roles.get("body")
        if role is not None:
            apply_role_to_paragraph(p, role, apply_to_runs=True, preserve_run_colors=True)
            styled_count += 1

    doc.save(str(path))
    return {
        "ok": True,
        "path": str(path),
        "styled_paragraphs": styled_count,
        "excluded_paragraphs": sorted(excl_p),
        "excluded_sections": sorted(excl_s),
    }


def format_paragraph_range(
    docx_path: str,
    start_index: int,
    end_index: int,
    role_override: dict,
    base_format_spec: str | dict | FormatSpec = "cn_course_report_default",
) -> dict:
    """Apply fine-grained RoleStyleSpec overrides to paragraphs [start_index, end_index] inclusive."""
    spec = load_format_spec(base_format_spec)
    path = Path(docx_path).resolve()
    doc = Document(str(path))

    total = len(doc.paragraphs)
    if total == 0:
        return {"ok": True, "path": str(path), "updated_paragraphs": 0}
    lo = max(0, start_index)
    hi = min(total - 1, end_index)
    if lo > hi:
        raise ValueError(f"Invalid paragraph range [{start_index}, {end_index}] for {total} paragraphs")

    updated = 0
    for idx in range(lo, hi + 1):
        p = doc.paragraphs[idx]
        role_name = _infer_role_name_for_paragraph(p, spec)
        base_role = spec.roles.get(role_name, RoleStyleSpec())
        merged = base_role.model_copy(update=role_override)
        merged = RoleStyleSpec.model_validate(merged.model_dump())
        preserve_colors = "color_hex" not in role_override
        apply_role_to_paragraph(p, merged, apply_to_runs=True, preserve_run_colors=preserve_colors)
        updated += 1

    doc.save(str(path))
    return {"ok": True, "path": str(path), "updated_paragraphs": updated}


def resolve_anchor_element(
    doc: Document,
    insert_after_paragraph: int | None = None,
    insert_after_text: str | None = None,
):
    """Return the XML <w:p> element to insert after, or None to append at body end."""
    if insert_after_paragraph is not None:
        if insert_after_paragraph < 0:
            return doc.paragraphs[-1]._p if doc.paragraphs else None
        if insert_after_paragraph >= len(doc.paragraphs):
            raise IndexError(
                f"insert_after_paragraph={insert_after_paragraph} out of range (0..{len(doc.paragraphs) - 1})"
            )
        return doc.paragraphs[insert_after_paragraph]._p

    if insert_after_text:
        for p in doc.paragraphs:
            if insert_after_text in p.text:
                return p._p
        raise ValueError(f"Anchor text not found: {insert_after_text!r}")

    return None


def insert_paragraph_after_anchor(doc: Document, anchor_p):
    """Create a new <w:p> either directly after anchor_p or appended before <w:sectPr>."""
    if anchor_p is None:
        p = doc.add_paragraph()
        return p, p._p
    new_p = OxmlElement("w:p")
    anchor_p.addnext(new_p)
    return Paragraph(new_p, doc), new_p


def insert_blocks(
    docx_path: str,
    blocks: list[dict],
    format_spec: str | dict | FormatSpec = "cn_course_report_default",
    insert_after_paragraph: int | None = None,
    insert_after_text: str | None = None,
) -> dict:
    """Insert a sequence of heading, paragraph, or page_break blocks bound to FormatSpec."""
    spec = load_format_spec(format_spec)
    path = Path(docx_path).resolve()
    doc = Document(str(path))
    anchor_el = resolve_anchor_element(doc, insert_after_paragraph, insert_after_text)

    inserted = 0
    for block in blocks:
        btype = block.get("type", "paragraph")
        p, p_el = insert_paragraph_after_anchor(doc, anchor_el)
        if anchor_el is not None:
            anchor_el = p_el

        if btype == "page_break":
            run = p.add_run()
            br = OxmlElement("w:br")
            br.set(qn("w:type"), "page")
            run._r.append(br)
            inserted += 1
            continue

        text = str(block.get("text", ""))
        if btype == "heading":
            level = int(block.get("level", 1))
            style_name = f"Heading {level}"
            try:
                p.style = doc.styles[style_name]
            except KeyError:
                pass
            role_key = f"heading_{level}"
            role = spec.roles.get(role_key) or spec.roles.get("heading_1") or spec.roles["body"]
        else:
            role_key = str(block.get("role", "body"))
            role = spec.roles.get(role_key) or spec.roles.get("body") or RoleStyleSpec()

        p.add_run(text)
        apply_role_to_paragraph(p, role, apply_to_runs=True, preserve_run_colors=False)
        inserted += 1

    doc.save(str(path))
    return {"ok": True, "path": str(path), "inserted_count": inserted}


def _replace_in_paragraph_runs(paragraph, old: str, new: str, preserve_run_format: bool = True) -> int:
    """Replace `old` with `new` even when split across multiple w:r runs, advancing cursor safely."""
    if not old:
        return 0
    count = 0
    search_start = 0
    while True:
        runs = paragraph.runs
        if not runs:
            break
        full_text = "".join(r.text for r in runs)
        pos = full_text.find(old, search_start)
        if pos == -1:
            break
        end_pos = pos + len(old)

        cursor = 0
        first_hit = True
        for r in runs:
            r_text = r.text
            r_start = cursor
            r_end = cursor + len(r_text)
            cursor = r_end
            if r_end <= pos or r_start >= end_pos:
                continue
            local_start = max(0, pos - r_start)
            local_end = min(len(r_text), end_pos - r_start)
            if first_hit:
                r.text = r_text[:local_start] + new + r_text[local_end:]
                first_hit = False
            else:
                r.text = r_text[:local_start] + r_text[local_end:]
        count += 1
        search_start = pos + len(new)
    return count


def fill_template(
    docx_path: str,
    replacements: dict[str, str],
    table_cells: list[dict] | None = None,
    preserve_run_format: bool = True,
) -> dict:
    """Losslessly replace placeholder text across body, headers/footers, and tables."""
    path = Path(docx_path).resolve()
    doc = Document(str(path))
    total_replaced = 0

    for old, new in replacements.items():
        for p in doc.paragraphs:
            total_replaced += _replace_in_paragraph_runs(p, old, new, preserve_run_format)
        seen_tcs: set[int] = set()
        for t in doc.tables:
            for row in t.rows:
                for cell in row.cells:
                    tc_id = id(cell._tc)
                    if tc_id in seen_tcs:
                        continue
                    seen_tcs.add(tc_id)
                    for p in cell.paragraphs:
                        total_replaced += _replace_in_paragraph_runs(p, old, new, preserve_run_format)
        for sec in doc.sections:
            for p in sec.header.paragraphs:
                total_replaced += _replace_in_paragraph_runs(p, old, new, preserve_run_format)
            for p in sec.footer.paragraphs:
                total_replaced += _replace_in_paragraph_runs(p, old, new, preserve_run_format)

    table_cells_updated = 0
    for item in table_cells or []:
        t_idx = int(item["table_index"])
        r_idx = int(item["row"])
        c_idx = int(item["col"])
        new_text = str(item["text"])
        cell = doc.tables[t_idx].cell(r_idx, c_idx)
        if cell.paragraphs and cell.paragraphs[0].runs and preserve_run_format:
            first_run = cell.paragraphs[0].runs[0]
            first_run.text = new_text
            for extra_r in cell.paragraphs[0].runs[1:]:
                extra_r.text = ""
            for extra_p in cell.paragraphs[1:]:
                for r in extra_p.runs:
                    r.text = ""
        else:
            cell.text = new_text
        table_cells_updated += 1

    doc.save(str(path))
    return {
        "ok": True,
        "path": str(path),
        "replacements_made": total_replaced,
        "table_cells_updated": table_cells_updated,
    }


def _paragraph_has_non_text_object(p_el) -> bool:
    for tag in (
        "w:drawing",
        "w:pict",
        "w:object",
        "m:oMath",
        "m:oMathPara",
        "w:fldChar",
        "w:fldSimple",
        "w:hyperlink",
        "w:bookmarkStart",
        "w:commentRangeStart",
        "w:br",
    ):
        if p_el.find(f".//{qn(tag)}") is not None:
            return True
    return False


def clean_template_prompts(
    docx_path: str,
    remove_yellow: bool = True,
    remove_blue: bool = True,
    preserve_red: bool = True,
    remove_empty_paragraphs: bool = True,
) -> dict:
    """Remove yellow-highlighted and blue instructional prompt runs while preserving mandatory red text."""
    path = Path(docx_path).resolve()
    doc = Document(str(path))
    removed_runs = 0
    removed_paragraphs = 0
    preserved_red_runs = 0

    def _clean_paragraph_list(paragraphs, inside_cell: bool = False) -> None:
        nonlocal removed_runs, removed_paragraphs, preserved_red_runs
        to_delete = []
        remaining_count = len(paragraphs)
        for p in list(paragraphs):
            had_removal = False
            for r in list(p.runs):
                marker = classify_run_marker(r)
                if marker == "red_mandatory":
                    if preserve_red:
                        preserved_red_runs += 1
                    continue
                should_remove = (remove_yellow and marker == "yellow_highlight") or (
                    remove_blue and marker == "blue_prompt"
                )
                if should_remove:
                    r._r.getparent().remove(r._r)
                    removed_runs += 1
                    had_removal = True

            if (
                remove_empty_paragraphs
                and had_removal
                and not p.text.strip()
                and not _paragraph_has_non_text_object(p._p)
                and p._p.find(f"{qn('w:pPr')}/{qn('w:sectPr')}") is None
            ):
                # ECMA-376 §17.4.66 requires every <w:tc> to retain at least one <w:p>
                if inside_cell and remaining_count <= 1:
                    continue
                to_delete.append(p._p)
                remaining_count -= 1

        for p_el in to_delete:
            parent = p_el.getparent()
            if parent is not None:
                parent.remove(p_el)
                removed_paragraphs += 1

    _clean_paragraph_list(doc.paragraphs, inside_cell=False)
    seen_tcs: set[int] = set()
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                tc_id = id(cell._tc)
                if tc_id in seen_tcs:
                    continue
                seen_tcs.add(tc_id)
                _clean_paragraph_list(cell.paragraphs, inside_cell=True)

    doc.save(str(path))
    return {
        "ok": True,
        "path": str(path),
        "removed_runs": removed_runs,
        "removed_paragraphs": removed_paragraphs,
        "preserved_red_runs": preserved_red_runs,
    }


def _paragraph_has_figure(p_el) -> bool:
    return (
        p_el.find(f".//{qn('w:drawing')}") is not None
        or p_el.find(f".//{qn('w:pict')}") is not None
    )


def delete_paragraphs(
    docx_path: str,
    paragraph_indices: list[int] | None = None,
    start_index: int | None = None,
    end_index: int | None = None,
    match_text: str | None = None,
    include_preceding_figure: bool = False,
    include_following_caption: bool = False,
    max_matches: int | None = None,
) -> dict:
    """Atomically delete paragraphs by index, range, or text match (optionally removing paired figure/caption)."""
    path = Path(docx_path).resolve()
    doc = Document(str(path))
    paras = list(doc.paragraphs)
    total = len(paras)

    targets: set[int] = set()
    if paragraph_indices:
        for i in paragraph_indices:
            idx = int(i)
            if 0 <= idx < total:
                targets.add(idx)

    if start_index is not None or end_index is not None:
        lo = max(0, int(start_index if start_index is not None else 0))
        hi = min(total - 1, int(end_index if end_index is not None else total - 1))
        for idx in range(lo, hi + 1):
            targets.add(idx)

    if match_text:
        hit_count = 0
        for idx, p in enumerate(paras):
            if match_text in p.text:
                targets.add(idx)
                hit_count += 1
                if max_matches is not None and hit_count >= max_matches:
                    break

    expanded = set(targets)
    for idx in sorted(targets):
        if include_preceding_figure and idx - 1 >= 0:
            prev_p = paras[idx - 1]
            if not prev_p.text.strip() and _paragraph_has_figure(prev_p._p):
                expanded.add(idx - 1)
        if include_following_caption and idx + 1 < total:
            next_p = paras[idx + 1]
            nt = next_p.text.strip()
            sname = (next_p.style.name if next_p.style else "").strip().lower()
            if (
                "caption" in sname
                or "题注" in sname
                or _looks_like_caption(nt, _FIG_CAPTION_RE)
                or _looks_like_caption(nt, _TBL_CAPTION_RE)
            ):
                expanded.add(idx + 1)

    deleted_indices = sorted(expanded)
    deleted_count = 0
    cleared_sect_count = 0

    for idx in reversed(deleted_indices):
        p_el = paras[idx]._p
        has_sect = p_el.find(f"{qn('w:pPr')}/{qn('w:sectPr')}") is not None
        if has_sect:
            # Preserve the <w:sectPr> section break; clear only runs/objects/text
            for child in list(p_el):
                if child.tag != qn("w:pPr"):
                    p_el.remove(child)
            cleared_sect_count += 1
        else:
            parent = p_el.getparent()
            if parent is not None:
                parent.remove(p_el)
                deleted_count += 1

    doc.save(str(path))
    return {
        "ok": True,
        "path": str(path),
        "deleted_count": deleted_count,
        "cleared_section_break_paragraphs": cleared_sect_count,
        "deleted_indices": deleted_indices,
    }
