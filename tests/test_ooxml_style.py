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
    set_table_borders_grid,
    set_table_borders_three_line,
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
    r_shd = p.add_run("底纹黄字")
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:fill"), "FFFF00")
    r_shd._r.get_or_add_rPr().append(shd)
    r_norm = p.add_run("正常正文")

    assert classify_run_marker(r_red) == "red_mandatory"
    assert classify_run_marker(r_blue) == "blue_prompt"
    assert classify_run_marker(r_yel) == "yellow_highlight"
    assert classify_run_marker(r_shd) == "yellow_highlight"
    assert classify_run_marker(r_norm) == "normal"


def test_three_line_and_grid_table_borders_and_style_application():
    doc = Document()
    spec = get_preset("cn_course_report_default")
    apply_role_to_style(doc.styles["Normal"], spec.roles["body"])
    normal_rpr = doc.styles["Normal"]._element.find(qn("w:rPr"))
    assert normal_rpr.find(qn("w:rFonts")).get(qn("w:eastAsia")) == "宋体"

    t = doc.add_table(rows=3, cols=2)
    set_table_borders_three_line(t, top_bottom_pt=1.5, header_pt=0.75)
    tbl_borders = t._tbl.tblPr.find(qn("w:tblBorders"))
    assert tbl_borders.find(qn("w:top")).get(qn("w:sz")) == "12"
    assert tbl_borders.find(qn("w:bottom")).get(qn("w:sz")) == "12"
    assert tbl_borders.find(qn("w:insideV")).get(qn("w:val")) == "none"

    t2 = doc.add_table(rows=2, cols=2)
    set_table_borders_grid(t2, border_pt=0.5)
    tb2 = t2._tbl.tblPr.find(qn("w:tblBorders"))
    assert tb2.find(qn("w:insideV")).get(qn("w:val")) == "single"
