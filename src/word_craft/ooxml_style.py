"""Low-level OOXML primitives for dual-font typography, spacing, borders, and prompt markers."""

from __future__ import annotations

from typing import Literal

from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from word_craft.models import RoleStyleSpec

THEME_FONT_ATTRS = (
    "w:asciiTheme",
    "w:hAnsiTheme",
    "w:eastAsiaTheme",
    "w:cstheme",
)

ALIGNMENT_MAP = {
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
    "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
}

RunMarker = Literal["normal", "yellow_highlight", "blue_prompt", "red_mandatory"]


def _get_or_create_child(parent, tag: str, insert_first: bool = False):
    el = parent.find(qn(tag))
    if el is None:
        el = OxmlElement(tag)
        if insert_first:
            parent.insert(0, el)
        else:
            # In CT_PPr, w:sectPr MUST remain the final child element
            sect_pr = parent.find(qn("w:sectPr")) if parent.tag == qn("w:pPr") else None
            if sect_pr is not None:
                sect_pr.addprevious(el)
            else:
                parent.append(el)
    return el


def set_rpr_fonts(
    rPr,
    cn_font: str,
    en_font: str,
    font_size_pt: float | None = None,
    bold: bool | None = None,
    italic: bool | None = None,
    color_hex: str | None = None,
) -> None:
    """Explicitly lock all 4 w:rFonts slots, strip theme font overrides, and set sz/szCs."""
    rFonts = _get_or_create_child(rPr, "w:rFonts", insert_first=True)
    for attr in THEME_FONT_ATTRS:
        qn_attr = qn(attr)
        if qn_attr in rFonts.attrib:
            del rFonts.attrib[qn_attr]

    rFonts.set(qn("w:ascii"), en_font)
    rFonts.set(qn("w:hAnsi"), en_font)
    rFonts.set(qn("w:eastAsia"), cn_font)
    rFonts.set(qn("w:cs"), en_font)
    if qn("w:hint") in rFonts.attrib:
        del rFonts.attrib[qn("w:hint")]

    if font_size_pt is not None:
        half_pts = str(int(round(font_size_pt * 2)))
        sz = _get_or_create_child(rPr, "w:sz")
        sz.set(qn("w:val"), half_pts)
        szCs = _get_or_create_child(rPr, "w:szCs")
        szCs.set(qn("w:val"), half_pts)

    if bold is not None:
        b = rPr.find(qn("w:b"))
        bCs = rPr.find(qn("w:bCs"))
        if bold:
            if b is None:
                b = OxmlElement("w:b")
                rPr.append(b)
            elif qn("w:val") in b.attrib:
                del b.attrib[qn("w:val")]
            if bCs is None:
                bCs = OxmlElement("w:bCs")
                rPr.append(bCs)
            elif qn("w:val") in bCs.attrib:
                del bCs.attrib[qn("w:val")]
        else:
            if b is None:
                b = OxmlElement("w:b")
                rPr.append(b)
            b.set(qn("w:val"), "0")
            if bCs is None:
                bCs = OxmlElement("w:bCs")
                rPr.append(bCs)
            bCs.set(qn("w:val"), "0")

    if italic is not None:
        i_el = rPr.find(qn("w:i"))
        if italic:
            if i_el is None:
                i_el = OxmlElement("w:i")
                rPr.append(i_el)
            elif qn("w:val") in i_el.attrib:
                del i_el.attrib[qn("w:val")]
        else:
            if i_el is None:
                i_el = OxmlElement("w:i")
                rPr.append(i_el)
            i_el.set(qn("w:val"), "0")

    if color_hex is not None:
        normalized = color_hex.strip().lstrip("#").upper()
        color_el = _get_or_create_child(rPr, "w:color")
        color_el.set(qn("w:val"), normalized)
        for theme_attr in ("w:themeColor", "w:themeTint", "w:themeShade"):
            qn_attr = qn(theme_attr)
            if qn_attr in color_el.attrib:
                del color_el.attrib[qn_attr]


def set_ppr_spacing_and_indent(pPr, role: RoleStyleSpec) -> None:
    """Apply line spacing, before/after spacing, character-unit indent, and keepNext to w:pPr."""
    spacing = _get_or_create_child(pPr, "w:spacing")
    spacing.set(qn("w:before"), str(int(round(role.space_before_pt * 20))))
    spacing.set(qn("w:after"), str(int(round(role.space_after_pt * 20))))
    if role.line_spacing_type == "multiple":
        spacing.set(qn("w:line"), str(int(round(role.line_spacing_value * 240))))
        spacing.set(qn("w:lineRule"), "auto")
    else:
        spacing.set(qn("w:line"), str(int(round(role.line_spacing_value * 20))))
        spacing.set(qn("w:lineRule"), "exact")

    ind = _get_or_create_child(pPr, "w:ind")
    if role.first_line_chars and role.first_line_chars > 0:
        ind.set(qn("w:firstLineChars"), str(int(round(role.first_line_chars * 100))))
        # Remove conflicting explicit twip indent so Word honors character units accurately
        for attr in ("w:firstLine", "w:hanging", "w:hangingChars"):
            qn_attr = qn(attr)
            if qn_attr in ind.attrib:
                del ind.attrib[qn_attr]
    else:
        ind.set(qn("w:firstLineChars"), "0")
        ind.set(qn("w:firstLine"), "0")
        for attr in ("w:hanging", "w:hangingChars"):
            qn_attr = qn(attr)
            if qn_attr in ind.attrib:
                del ind.attrib[qn_attr]

    keep_next = pPr.find(qn("w:keepNext"))
    if role.keep_with_next:
        if keep_next is None:
            _get_or_create_child(pPr, "w:keepNext")
    elif keep_next is not None:
        pPr.remove(keep_next)

    jc = _get_or_create_child(pPr, "w:jc")
    jc_map = {"left": "left", "center": "center", "right": "right", "justify": "both"}
    jc.set(qn("w:val"), jc_map[role.alignment])


def apply_role_to_run(run, role: RoleStyleSpec, preserve_color: bool = False) -> None:
    """Apply RoleStyleSpec font properties directly onto a python-docx Run."""
    rPr = run._r.get_or_add_rPr()
    set_rpr_fonts(
        rPr,
        cn_font=role.cn_font,
        en_font=role.en_font,
        font_size_pt=role.font_size_pt,
        bold=role.bold,
        italic=role.italic,
        color_hex=None if preserve_color else role.color_hex,
    )


def apply_role_to_paragraph(
    paragraph,
    role: RoleStyleSpec,
    apply_to_runs: bool = True,
    preserve_run_colors: bool = True,
) -> None:
    """Apply paragraph layout + optional run-level font locking to a python-docx Paragraph."""
    pPr = paragraph._p.get_or_add_pPr()
    set_ppr_spacing_and_indent(pPr, role)

    # Also set paragraph mark rPr so empty paragraphs and newly typed text match
    pmark_rPr = _get_or_create_child(pPr, "w:rPr")
    set_rpr_fonts(
        pmark_rPr,
        cn_font=role.cn_font,
        en_font=role.en_font,
        font_size_pt=role.font_size_pt,
        bold=role.bold,
        italic=role.italic,
        color_hex=role.color_hex,
    )

    if apply_to_runs:
        for run in paragraph.runs:
            # Skip runs that carry only drawing/field control objects with no text
            if not run.text:
                continue
            apply_role_to_run(run, role, preserve_color=preserve_run_colors)


def apply_role_to_style(style, role: RoleStyleSpec) -> None:
    """Apply RoleStyleSpec to a python-docx Style element (Paragraph or Character style)."""
    style_el = style._element
    rPr = style_el.find(qn("w:rPr"))
    if rPr is None:
        rPr = OxmlElement("w:rPr")
        style_el.append(rPr)
    set_rpr_fonts(
        rPr,
        cn_font=role.cn_font,
        en_font=role.en_font,
        font_size_pt=role.font_size_pt,
        bold=role.bold,
        italic=role.italic,
        color_hex=role.color_hex,
    )

    style_type = style_el.get(qn("w:type"))
    if style_type in (None, "paragraph"):
        pPr = style_el.find(qn("w:pPr"))
        if pPr is None:
            pPr = OxmlElement("w:pPr")
            style_el.append(pPr)
        set_ppr_spacing_and_indent(pPr, role)


def set_doc_defaults_fonts(doc, role: RoleStyleSpec) -> None:
    """Update w:docDefaults rPrDefault so inherited fallbacks match the FormatSpec."""
    styles_el = doc.styles.element
    doc_defaults = styles_el.find(qn("w:docDefaults"))
    if doc_defaults is None:
        doc_defaults = OxmlElement("w:docDefaults")
        styles_el.insert(0, doc_defaults)
    rPrDefault = _get_or_create_child(doc_defaults, "w:rPrDefault")
    rPr = _get_or_create_child(rPrDefault, "w:rPr")
    set_rpr_fonts(
        rPr,
        cn_font=role.cn_font,
        en_font=role.en_font,
        font_size_pt=role.font_size_pt,
        bold=False,
        italic=False,
    )


def _make_border(tag: str, val: str, sz_eighth_pt: int = 0, color: str = "000000"):
    el = OxmlElement(tag)
    el.set(qn("w:val"), val)
    if val != "none" and val != "nil":
        el.set(qn("w:sz"), str(sz_eighth_pt))
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), color)
    return el


def set_table_borders_three_line(
    table,
    top_bottom_pt: float = 1.5,
    header_pt: float = 0.75,
    color: str = "000000",
) -> None:
    """Format table as academic three-line table (top/bottom 1.5pt, header rule 0.75pt, no verticals)."""
    tb_sz = max(1, int(round(top_bottom_pt * 8)))
    hd_sz = max(1, int(round(header_pt * 8)))

    tblPr = table._tbl.tblPr
    old_borders = tblPr.find(qn("w:tblBorders"))
    if old_borders is not None:
        tblPr.remove(old_borders)
    tblBorders = OxmlElement("w:tblBorders")
    tblBorders.append(_make_border("w:top", "single", tb_sz, color))
    tblBorders.append(_make_border("w:left", "none"))
    tblBorders.append(_make_border("w:bottom", "single", tb_sz, color))
    tblBorders.append(_make_border("w:right", "none"))
    tblBorders.append(_make_border("w:insideH", "none"))
    tblBorders.append(_make_border("w:insideV", "none"))
    tblPr.append(tblBorders)

    # Clear cell borders and set bottom rule on header row
    for row_idx, row in enumerate(table.rows):
        for cell in row.cells:
            tcPr = cell._tc.get_or_add_tcPr()
            old_tc_borders = tcPr.find(qn("w:tcBorders"))
            if old_tc_borders is not None:
                tcPr.remove(old_tc_borders)
            if row_idx == 0:
                tcBorders = OxmlElement("w:tcBorders")
                tcBorders.append(_make_border("w:bottom", "single", hd_sz, color))
                tcBorders.append(_make_border("w:left", "none"))
                tcBorders.append(_make_border("w:right", "none"))
                tcPr.append(tcBorders)


def set_table_borders_grid(table, border_pt: float = 0.5, color: str = "000000") -> None:
    """Format table with uniform thin grid borders."""
    sz = max(1, int(round(border_pt * 8)))
    tblPr = table._tbl.tblPr
    old_borders = tblPr.find(qn("w:tblBorders"))
    if old_borders is not None:
        tblPr.remove(old_borders)
    tblBorders = OxmlElement("w:tblBorders")
    for side in ("w:top", "w:left", "w:bottom", "w:right", "w:insideH", "w:insideV"):
        tblBorders.append(_make_border(side, "single", sz, color))
    tblPr.append(tblBorders)


def set_table_borderless(table) -> None:
    """Remove all borders from a layout table (e.g. numbered equation wrapper)."""
    tblPr = table._tbl.tblPr
    old_borders = tblPr.find(qn("w:tblBorders"))
    if old_borders is not None:
        tblPr.remove(old_borders)
    tblBorders = OxmlElement("w:tblBorders")
    for side in ("w:top", "w:left", "w:bottom", "w:right", "w:insideH", "w:insideV"):
        tblBorders.append(_make_border(side, "none"))
    tblPr.append(tblBorders)


def _parse_hex_rgb(val: str | None) -> tuple[int, int, int] | None:
    if not val:
        return None
    cleaned = val.strip().lstrip("#").upper()
    if cleaned in ("AUTO", "NONE", "") or len(cleaned) != 6:
        return None
    try:
        return int(cleaned[0:2], 16), int(cleaned[2:4], 16), int(cleaned[4:6], 16)
    except ValueError:
        return None


def _is_yellow_fill(hex_val: str | None) -> bool:
    rgb = _parse_hex_rgb(hex_val)
    if rgb is None:
        return False
    r, g, b = rgb
    return r >= 200 and g >= 200 and b <= 130


def classify_run_marker(run) -> RunMarker:
    """Classify a run as normal, yellow_highlight, blue_prompt, or red_mandatory."""
    rPr = run._r.find(qn("w:rPr"))
    if rPr is None:
        return "normal"

    # 1. Yellow highlight or yellow shading takes highest priority as prompt marker
    hl = rPr.find(qn("w:highlight"))
    if hl is not None and (hl.get(qn("w:val")) or "").lower() in ("yellow", "darkyellow"):
        return "yellow_highlight"

    shd = rPr.find(qn("w:shd"))
    if shd is not None and _is_yellow_fill(shd.get(qn("w:fill"))):
        return "yellow_highlight"

    # 2. Color-based classification: blue prompt vs mandatory red text
    color_el = rPr.find(qn("w:color"))
    if color_el is not None:
        rgb = _parse_hex_rgb(color_el.get(qn("w:val")))
        if rgb is not None:
            r, g, b = rgb
            if b > 150 and b > r + 60 and b > g + 40:
                return "blue_prompt"
            if r > 160 and r > g + 70 and r > b + 70:
                return "red_mandatory"

    return "normal"
