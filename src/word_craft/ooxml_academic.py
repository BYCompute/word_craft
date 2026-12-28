"""Academic Word elements: OMML equations, three-line tables, figures+captions, sections, and TOC."""

from __future__ import annotations

import hashlib
from pathlib import Path
from typing import Literal

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
from latex2mathml.converter import convert as latex_to_mathml
from lxml import etree
from PIL import Image

from word_craft.models import FormatSpec, RoleStyleSpec, load_format_spec
from word_craft.ooxml_edit import insert_paragraph_after_anchor, resolve_anchor_element
from word_craft.ooxml_style import (
    apply_role_to_paragraph,
    apply_role_to_run,
    set_table_borderless,
    set_table_borders_grid,
    set_table_borders_three_line,
)

_MML2OMML_CANDIDATES = (
    r"C:\Program Files\Microsoft Office\root\Office16\MML2OMML.XSL",
    r"C:\Program Files\Microsoft Office\Root\Office16\MML2OMML.XSL",
    r"C:\Program Files (x86)\Microsoft Office\root\Office16\MML2OMML.XSL",
    r"C:\Program Files\Microsoft Office\Office16\MML2OMML.XSL",
    r"C:\Program Files\Microsoft Office\Office15\MML2OMML.XSL",
)

_OMML_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
_MATHML_NS = "http://www.w3.org/1998/Math/MathML"
_XSLT_CACHE: dict[str, etree.XSLT] = {}


def find_mml2omml_xsl(xsl_path: str | None = None) -> Path:
    """Locate Microsoft Office's built-in MML2OMML.XSL stylesheet."""
    if xsl_path:
        p = Path(xsl_path)
        if not p.exists():
            raise FileNotFoundError(f"MML2OMML.XSL not found at {xsl_path}")
        return p
    for cand in _MML2OMML_CANDIDATES:
        p = Path(cand)
        if p.exists():
            return p
    raise FileNotFoundError(
        "Could not locate Office MML2OMML.XSL. Expected under C:\\Program Files\\Microsoft Office\\root\\Office16\\"
    )


def _get_xslt(xsl_path: Path) -> etree.XSLT:
    key = str(xsl_path.resolve())
    if key not in _XSLT_CACHE:
        xsl_doc = etree.parse(key)
        _XSLT_CACHE[key] = etree.XSLT(xsl_doc)
    return _XSLT_CACHE[key]


def latex_to_omml_element(latex: str, xsl_path: str | None = None) -> etree._Element:
    """Convert a LaTeX math string to a native Word <m:oMath> XML element using Office MML2OMML.XSL."""
    cleaned = (latex or "").strip()
    if cleaned.startswith("$$") and cleaned.endswith("$$") and len(cleaned) > 4:
        cleaned = cleaned[2:-2].strip()
    elif cleaned.startswith("$") and cleaned.endswith("$") and len(cleaned) > 2:
        cleaned = cleaned[1:-1].strip()
    if not cleaned:
        raise ValueError("LaTeX expression must not be empty.")

    try:
        mathml_str = latex_to_mathml(cleaned)
    except Exception as exc:
        raise ValueError(f"Failed to parse LaTeX expression {latex!r}: {exc}") from exc

    try:
        mathml_tree = etree.fromstring(mathml_str.encode("utf-8"))
    except etree.XMLSyntaxError as exc:
        raise ValueError(f"Generated invalid MathML for {latex!r}: {exc}") from exc

    # Ensure MathML namespace is present on root
    if not mathml_tree.tag.startswith(f"{{{_MATHML_NS}}}"):
        mathml_tree.tag = f"{{{_MATHML_NS}}}math"

    xslt = _get_xslt(find_mml2omml_xsl(xsl_path))
    omml_doc = xslt(mathml_tree)
    omml_root = omml_doc.getroot()
    if omml_root is None:
        raise ValueError(f"MML2OMML.XSL produced empty output for {latex!r}")

    if omml_root.tag.endswith("oMath"):
        result = omml_root
    else:
        found = omml_root.find(f".//{{{_OMML_NS}}}oMath")
        if found is None:
            raise ValueError(f"No <m:oMath> produced for {latex!r}")
        result = found

    if len(list(result)) == 0:
        raise ValueError(f"Converted <m:oMath> is empty for {latex!r}")
    return result


def _wrap_omath_para(omath_el: etree._Element) -> etree._Element:
    para = etree.Element(f"{{{_OMML_NS}}}oMathPara")
    para.append(omath_el)
    return para


def _set_cell_width_cm(cell, width_cm: float) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    old = tcPr.find(qn("w:tcW"))
    if old is not None:
        tcPr.remove(old)
    tcW = OxmlElement("w:tcW")
    tcW.set(qn("w:w"), str(int(round(width_cm * 566.929))))
    tcW.set(qn("w:type"), "dxa")
    tcPr.append(tcW)


def _set_table_fixed_width_cm(table, col_widths_cm: list[float]) -> None:
    total_twips = int(round(sum(col_widths_cm) * 566.929))
    tblPr = table._tbl.tblPr
    old_w = tblPr.find(qn("w:tblW"))
    if old_w is not None:
        tblPr.remove(old_w)
    tblW = OxmlElement("w:tblW")
    tblW.set(qn("w:w"), str(total_twips))
    tblW.set(qn("w:type"), "dxa")
    tblPr.append(tblW)

    old_layout = tblPr.find(qn("w:tblLayout"))
    if old_layout is not None:
        tblPr.remove(old_layout)
    tblLayout = OxmlElement("w:tblLayout")
    tblLayout.set(qn("w:type"), "fixed")
    tblPr.append(tblLayout)

    tblGrid = table._tbl.find(qn("w:tblGrid"))
    if tblGrid is not None:
        table._tbl.remove(tblGrid)
    tblGrid = OxmlElement("w:tblGrid")
    for w_cm in col_widths_cm:
        gc = OxmlElement("w:gridCol")
        gc.set(qn("w:w"), str(int(round(w_cm * 566.929))))
        tblGrid.append(gc)
    tblPr.addnext(tblGrid)

    for row in table.rows:
        for idx, w_cm in enumerate(col_widths_cm):
            _set_cell_width_cm(row.cells[idx], w_cm)


def insert_equation(
    docx_path: str,
    latex: str,
    mode: Literal["display", "inline", "numbered"] = "display",
    equation_number: str | None = None,
    insert_after_paragraph: int | None = None,
    format_spec: str | dict | FormatSpec = "cn_course_report_default",
) -> dict:
    """Insert a native editable Word OMML equation from LaTeX."""
    spec = load_format_spec(format_spec)
    path = Path(docx_path).resolve()
    doc = Document(str(path))
    omath = latex_to_omml_element(latex)

    body_role = spec.roles.get("body", RoleStyleSpec())
    anchor_el = resolve_anchor_element(doc, insert_after_paragraph=insert_after_paragraph)

    if mode == "inline":
        if anchor_el is not None:
            from docx.text.paragraph import Paragraph

            p = Paragraph(anchor_el, doc)
        elif doc.paragraphs:
            p = doc.paragraphs[-1]
        else:
            p = doc.add_paragraph()
        p._p.append(omath)
    elif mode == "numbered":
        printable_cm = spec.page_setup.printable_width_cm
        if doc.sections:
            sec = doc.sections[-1]
            if sec.page_width and sec.left_margin and sec.right_margin:
                printable_cm = sec.page_width.cm - sec.left_margin.cm - sec.right_margin.cm

        table = doc.add_table(rows=1, cols=3)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        set_table_borderless(table)
        _set_table_fixed_width_cm(table, [printable_cm * 0.12, printable_cm * 0.74, printable_cm * 0.14])

        for cell in table.rows[0].cells:
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

        # Center equation in column 1
        eq_p = table.cell(0, 1).paragraphs[0]
        eq_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        eq_p.paragraph_format.space_before = Cm(0.15)
        eq_p.paragraph_format.space_after = Cm(0.15)
        eq_p._p.append(_wrap_omath_para(omath))

        # Right-align equation number in column 2
        num_text = equation_number or ""
        num_p = table.cell(0, 2).paragraphs[0]
        num_role = body_role.model_copy(
            update={"alignment": "right", "first_line_chars": 0.0, "line_spacing_value": 1.15}
        )
        run = num_p.add_run(num_text)
        apply_role_to_paragraph(num_p, num_role, apply_to_runs=False)
        apply_role_to_run(run, num_role)

        # Prevent row split
        trPr = table.rows[0]._tr.get_or_add_trPr()
        if trPr.find(qn("w:cantSplit")) is None:
            trPr.append(OxmlElement("w:cantSplit"))

        if anchor_el is not None:
            anchor_el.addnext(table._tbl)
    else:
        p, _ = insert_paragraph_after_anchor(doc, anchor_el)
        disp_role = body_role.model_copy(
            update={
                "alignment": "center",
                "first_line_chars": 0.0,
                "space_before_pt": 4.0,
                "space_after_pt": 4.0,
            }
        )
        apply_role_to_paragraph(p, disp_role, apply_to_runs=False)
        p._p.append(_wrap_omath_para(omath))

    doc.save(str(path))
    return {
        "ok": True,
        "path": str(path),
        "mode": mode,
        "equation_number": equation_number,
        "latex": latex,
    }


def _mark_row_header_and_no_split(row, is_header: bool) -> None:
    trPr = row._tr.get_or_add_trPr()
    if trPr.find(qn("w:cantSplit")) is None:
        trPr.append(OxmlElement("w:cantSplit"))
    if is_header and trPr.find(qn("w:tblHeader")) is None:
        trPr.append(OxmlElement("w:tblHeader"))


def insert_table(
    docx_path: str,
    headers: list[str],
    rows: list[list[str]],
    style: Literal["three_line", "grid"] = "three_line",
    caption: str | None = None,
    insert_after_paragraph: int | None = None,
    format_spec: str | dict | FormatSpec = "cn_course_report_default",
) -> dict:
    """Insert a formatted academic table (three-line or grid) with centered top caption."""
    if not headers:
        raise ValueError("Table headers must not be empty.")
    spec = load_format_spec(format_spec)
    path = Path(docx_path).resolve()
    doc = Document(str(path))

    anchor_el = resolve_anchor_element(doc, insert_after_paragraph=insert_after_paragraph)
    cap_role = spec.roles.get("caption_table", RoleStyleSpec(font_size="五号", alignment="center", keep_with_next=True))
    hd_role = spec.roles.get("table_header", RoleStyleSpec(font_size="五号", bold=True, alignment="center", line_spacing_value=1.15))
    bd_role = spec.roles.get("table_body", RoleStyleSpec(font_size="五号", alignment="center", line_spacing_value=1.15))

    if caption:
        cap_p, cap_el = insert_paragraph_after_anchor(doc, anchor_el)
        cap_p.add_run(caption)
        apply_role_to_paragraph(
            cap_p,
            cap_role.model_copy(update={"keep_with_next": True, "alignment": "center", "first_line_chars": 0.0}),
            apply_to_runs=True,
        )
        anchor_el = cap_el

    ncols = len(headers)
    total_rows = 1 + len(rows)
    table = doc.add_table(rows=total_rows, cols=ncols)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER

    printable_cm = spec.page_setup.printable_width_cm
    if doc.sections and doc.sections[-1].page_width and doc.sections[-1].left_margin and doc.sections[-1].right_margin:
        printable_cm = (
            doc.sections[-1].page_width.cm
            - doc.sections[-1].left_margin.cm
            - doc.sections[-1].right_margin.cm
        )
    col_w = printable_cm / ncols
    _set_table_fixed_width_cm(table, [col_w] * ncols)

    # Header row
    _mark_row_header_and_no_split(table.rows[0], is_header=True)
    for c_idx, text in enumerate(headers):
        cell = table.cell(0, c_idx)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.add_run(str(text))
        apply_role_to_paragraph(p, hd_role, apply_to_runs=True)

    # Body rows
    for r_offset, row_data in enumerate(rows):
        row_idx = r_offset + 1
        _mark_row_header_and_no_split(table.rows[row_idx], is_header=False)
        for c_idx in range(ncols):
            val = row_data[c_idx] if c_idx < len(row_data) else ""
            cell = table.cell(row_idx, c_idx)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.add_run(str(val))
            apply_role_to_paragraph(p, bd_role, apply_to_runs=True)

    if style == "three_line":
        set_table_borders_three_line(table)
    else:
        set_table_borders_grid(table)

    if anchor_el is not None:
        anchor_el.addnext(table._tbl)

    doc.save(str(path))
    return {
        "ok": True,
        "path": str(path),
        "style": style,
        "rows": total_rows,
        "cols": ncols,
        "caption": caption,
    }


def insert_figure(
    docx_path: str,
    image_path: str,
    caption: str | None = None,
    width_cm: float | None = None,
    width_ratio: float | None = None,
    rotate_90: bool = False,
    insert_after_paragraph: int | None = None,
    format_spec: str | dict | FormatSpec = "cn_course_report_default",
) -> dict:
    """Insert a standalone centered figure (optionally rotated 90 deg) with centered bottom caption."""
    img_src = Path(image_path).resolve()
    if not img_src.exists():
        raise FileNotFoundError(f"Image file not found: {img_src}")

    spec = load_format_spec(format_spec)
    path = Path(docx_path).resolve()
    doc = Document(str(path))

    printable_cm = spec.page_setup.printable_width_cm
    if doc.sections and doc.sections[-1].page_width and doc.sections[-1].left_margin and doc.sections[-1].right_margin:
        printable_cm = (
            doc.sections[-1].page_width.cm
            - doc.sections[-1].left_margin.cm
            - doc.sections[-1].right_margin.cm
        )

    if width_cm is not None:
        target_w_cm = float(width_cm)
    elif width_ratio is not None:
        target_w_cm = printable_cm * float(width_ratio)
    else:
        target_w_cm = printable_cm * 0.85

    final_img_path = img_src
    if rotate_90:
        rot_dir = path.parent / ".word_craft_preview" / "_rotated"
        rot_dir.mkdir(parents=True, exist_ok=True)
        digest = hashlib.sha1(str(img_src).encode("utf-8")).hexdigest()[:10]
        final_img_path = rot_dir / f"{img_src.stem}_{digest}_rot90.png"
        with Image.open(img_src) as im:
            im.transpose(Image.Transpose.ROTATE_90).save(final_img_path, format="PNG")

    anchor_el = resolve_anchor_element(doc, insert_after_paragraph=insert_after_paragraph)
    img_p, img_p_el = insert_paragraph_after_anchor(doc, anchor_el)
    img_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    img_p.paragraph_format.first_line_indent = Cm(0)
    img_p.paragraph_format.space_before = Pt(8.0)
    img_p.paragraph_format.space_after = Pt(2.0)
    img_p.paragraph_format.keep_with_next = bool(caption)
    ind = img_p._p.get_or_add_pPr().find(qn("w:ind"))
    if ind is not None:
        ind.set(qn("w:firstLineChars"), "0")
    img_p.add_run().add_picture(str(final_img_path), width=Cm(target_w_cm))

    if caption:
        cap_role = spec.roles.get(
            "caption_figure",
            RoleStyleSpec(font_size="五号", alignment="center", line_spacing_value=1.25),
        )
        cap_p, _ = insert_paragraph_after_anchor(doc, img_p_el)
        cap_p.add_run(caption)
        apply_role_to_paragraph(
            cap_p,
            cap_role.model_copy(update={"alignment": "center", "first_line_chars": 0.0}),
            apply_to_runs=True,
        )

    doc.save(str(path))
    return {
        "ok": True,
        "path": str(path),
        "image_path": str(img_src),
        "width_cm": round(target_w_cm, 2),
        "rotated_90": rotate_90,
        "caption": caption,
    }


def _add_complex_field_to_paragraph(paragraph, instruction: str, role: RoleStyleSpec | None = None) -> None:
    """Insert a Word complex field (begin / instrText / separate / placeholder / end)."""
    r_begin = paragraph.add_run()
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    r_begin._r.append(fld_begin)

    r_instr = paragraph.add_run()
    instr = OxmlElement("w:instrText")
    instr.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    instr.text = f" {instruction.strip()} "
    r_instr._r.append(instr)

    r_sep = paragraph.add_run()
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    r_sep._r.append(fld_sep)

    r_val = paragraph.add_run("1")
    if role is not None:
        apply_role_to_run(r_val, role)

    r_end = paragraph.add_run()
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    r_end._r.append(fld_end)


def _set_paragraph_bottom_border(paragraph, border_pt: float = 0.75, color: str = "000000") -> None:
    pPr = paragraph._p.get_or_add_pPr()
    old = pPr.find(qn("w:pBdr"))
    if old is not None:
        pPr.remove(old)
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), str(max(1, int(round(border_pt * 8)))))
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), color)
    pBdr.append(bottom)
    pPr.append(pBdr)


def _insert_next_page_section_break_after(doc: Document, paragraph_index: int) -> None:
    """Split the document into a new section after the specified paragraph index."""
    import copy

    if paragraph_index < 0:
        target_p = doc.paragraphs[-1]
    else:
        target_p = doc.paragraphs[paragraph_index]

    body_sectPr = doc._body._body.find(qn("w:sectPr"))
    new_sectPr = copy.deepcopy(body_sectPr)
    # Keep existing header/footer/pgNumType on the preceding section (new_sectPr)
    # and strip them from body_sectPr so the new trailing section owns fresh independent parts.
    for tag in ("w:headerReference", "w:footerReference", "w:pgNumType"):
        for old_el in list(body_sectPr.findall(qn(tag))):
            body_sectPr.remove(old_el)
    type_el = new_sectPr.find(qn("w:type"))
    if type_el is None:
        type_el = OxmlElement("w:type")
        new_sectPr.append(type_el)
    type_el.set(qn("w:val"), "nextPage")

    pPr = target_p._p.get_or_add_pPr()
    old_sp = pPr.find(qn("w:sectPr"))
    if old_sp is not None:
        pPr.remove(old_sp)
    pPr.append(new_sectPr)


def configure_sections_and_headers(
    docx_path: str,
    section_index: int,
    header_text: str | None = None,
    show_page_number: bool = True,
    page_number_format: Literal["decimal", "upperRoman", "lowerRoman"] = "decimal",
    restart_page_number_at: int | None = None,
    unlink_previous: bool = True,
    header_border_bottom: bool = True,
    add_section_break_after_paragraph: int | None = None,
    format_spec: str | dict | FormatSpec = "cn_course_report_default",
) -> dict:
    """Configure a section's header, bottom border, footer PAGE field, numbering format, and optional break."""
    spec = load_format_spec(format_spec)
    path = Path(docx_path).resolve()
    doc = Document(str(path))

    if add_section_break_after_paragraph is not None:
        _insert_next_page_section_break_after(doc, add_section_break_after_paragraph)

    if section_index < 0 or section_index >= len(doc.sections):
        raise IndexError(
            f"section_index={section_index} out of range (0..{len(doc.sections) - 1})"
        )

    sec = doc.sections[section_index]
    header_role = spec.roles.get(
        "header", RoleStyleSpec(font_size="五号", alignment="center", line_spacing_value=1.0)
    )
    footer_role = spec.roles.get(
        "footer", RoleStyleSpec(font_size="小五", alignment="center", line_spacing_value=1.0)
    )

    if unlink_previous and section_index > 0:
        sec.header.is_linked_to_previous = False
        sec.footer.is_linked_to_previous = False

    # Header
    if header_text is not None:
        hp = sec.header.paragraphs[0]
        hp.clear()
        if header_text:
            hp.add_run(header_text)
            apply_role_to_paragraph(hp, header_role, apply_to_runs=True)
            if header_border_bottom:
                _set_paragraph_bottom_border(hp, border_pt=0.75)
        else:
            pPr = hp._p.get_or_add_pPr()
            old_bdr = pPr.find(qn("w:pBdr"))
            if old_bdr is not None:
                pPr.remove(old_bdr)

    # Footer / page number
    fp = sec.footer.paragraphs[0]
    fp.clear()
    if show_page_number:
        apply_role_to_paragraph(fp, footer_role, apply_to_runs=False)
        _add_complex_field_to_paragraph(fp, "PAGE", role=footer_role)

    # Page numbering XML (fmt + optional restart)
    sectPr = sec._sectPr
    pgNumType = sectPr.find(qn("w:pgNumType"))
    if pgNumType is None:
        pgNumType = OxmlElement("w:pgNumType")
        sectPr.append(pgNumType)
    pgNumType.set(qn("w:fmt"), page_number_format)
    if restart_page_number_at is not None:
        pgNumType.set(qn("w:start"), str(int(restart_page_number_at)))
    elif qn("w:start") in pgNumType.attrib and section_index == 0:
        del pgNumType.attrib[qn("w:start")]

    doc.save(str(path))
    return {
        "ok": True,
        "path": str(path),
        "section_index": section_index,
        "section_count": len(doc.sections),
        "header_text": header_text,
        "show_page_number": show_page_number,
        "page_number_format": page_number_format,
        "restart_page_number_at": restart_page_number_at,
    }


def _enable_update_fields_on_open(doc: Document) -> None:
    settings = doc.settings.element
    el = settings.find(qn("w:updateFields"))
    if el is None:
        el = OxmlElement("w:updateFields")
        settings.append(el)
    el.set(qn("w:val"), "true")


def insert_toc_field(
    docx_path: str,
    title: str = "目 录",
    levels: str = "1-3",
    insert_after_paragraph: int | None = None,
    format_spec: str | dict | FormatSpec = "cn_course_report_default",
) -> dict:
    """Insert a native Word TOC field plus title and mark settings.xml updateFields=true."""
    spec = load_format_spec(format_spec)
    path = Path(docx_path).resolve()
    doc = Document(str(path))

    anchor_el = resolve_anchor_element(doc, insert_after_paragraph=insert_after_paragraph)
    title_role = spec.roles.get(
        "heading_1",
        RoleStyleSpec(cn_font="黑体", en_font="Times New Roman", font_size="三号", alignment="center"),
    )
    toc_role = spec.roles.get(
        "toc",
        RoleStyleSpec(cn_font="宋体", en_font="Times New Roman", font_size="小四", alignment="left"),
    )

    if title:
        tp, tp_el = insert_paragraph_after_anchor(doc, anchor_el)
        tp.add_run(title)
        apply_role_to_paragraph(
            tp,
            title_role.model_copy(update={"alignment": "center", "first_line_chars": 0.0}),
            apply_to_runs=True,
        )
        anchor_el = tp_el

    fp, _ = insert_paragraph_after_anchor(doc, anchor_el)
    apply_role_to_paragraph(fp, toc_role, apply_to_runs=False)
    instr = f'TOC \\o "{levels}" \\h \\z \\u'
    _add_complex_field_to_paragraph(fp, instr, role=toc_role)
    # Replace placeholder "1" inside TOC field with helpful hint until Office refreshes it
    for r in fp.runs:
        if r.text == "1":
            r.text = "（打开或运行预览更新目录页码）"
            apply_role_to_run(r, toc_role)

    _enable_update_fields_on_open(doc)
    doc.save(str(path))
    return {
        "ok": True,
        "path": str(path),
        "title": title,
        "levels": levels,
        "instruction": instr,
    }
