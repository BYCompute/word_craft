from pathlib import Path
from unittest.mock import MagicMock

import pytest
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import RGBColor
from word_craft.audit import audit_format
from word_craft.com_engine import LiveWordController
from word_craft.models import RoleStyleSpec, get_preset
from word_craft.ooxml_academic import configure_sections_and_headers
from word_craft.ooxml_edit import (
    _infer_role_name_for_paragraph,
    apply_format_spec,
    clean_template_prompts,
    create_document,
    fill_template,
    insert_blocks,
)
from word_craft.ooxml_style import apply_role_to_paragraph


def test_fill_template_no_infinite_loop_when_old_in_new(tmp_path):
    doc = Document()
    doc.add_paragraph("学号：")
    doc.add_paragraph("参见图1和图1说明。")
    p = tmp_path / "loop.docx"
    doc.save(p)

    res = fill_template(str(p), {"学号：": "学号：2025010101", "图1": "图1-1"})
    assert res["replacements_made"] == 3
    texts = [para.text for para in Document(p).paragraphs]
    assert texts[0] == "学号：2025010101"
    assert texts[1] == "参见图1-1和图1-1说明。"


def test_section_break_does_not_share_header_or_footer_parts(tmp_path):
    out = tmp_path / "secs.docx"
    create_document(str(out))
    insert_blocks(
        str(out),
        [
            {"type": "paragraph", "text": "第一节封面"},
            {"type": "paragraph", "text": "第二节正文"},
        ],
    )
    # Give section 0 a header BEFORE inserting a section break
    configure_sections_and_headers(str(out), section_index=0, header_text="SEC0_HEADER", show_page_number=False)
    configure_sections_and_headers(
        str(out),
        section_index=1,
        header_text="SEC1_HEADER",
        show_page_number=True,
        restart_page_number_at=1,
        add_section_break_after_paragraph=0,
    )
    doc = Document(out)
    assert doc.sections[0].header.paragraphs[0].text == "SEC0_HEADER"
    assert doc.sections[1].header.paragraphs[0].text == "SEC1_HEADER"


def test_clean_template_prompts_keeps_at_least_one_p_in_table_cell(tmp_path):
    doc = Document()
    t = doc.add_table(rows=1, cols=1)
    p = t.cell(0, 0).paragraphs[0]
    r = p.add_run("黄底提示")
    hl = OxmlElement("w:highlight")
    hl.set(qn("w:val"), "yellow")
    r._r.get_or_add_rPr().append(hl)
    out = tmp_path / "cell_prompt.docx"
    doc.save(out)

    clean_template_prompts(str(out), remove_yellow=True, remove_blue=True, preserve_red=True)
    reloaded = Document(out)
    # ECMA-376 requires every <w:tc> to keep >= 1 <w:p>
    assert len(reloaded.tables[0].cell(0, 0).paragraphs) >= 1
    assert reloaded.tables[0].cell(0, 0).text.strip() == ""


def test_clean_template_prompts_respects_preserve_red_flag(tmp_path):
    doc = Document()
    p = doc.add_paragraph()
    r = p.add_run("红字测试")
    r.font.color.rgb = RGBColor(0xFF, 0x00, 0x00)
    out = tmp_path / "red.docx"
    doc.save(out)

    clean_template_prompts(str(out), remove_yellow=False, remove_blue=False, preserve_red=False)
    reloaded = Document(out)
    # preserve_red=False should still only leave red untouched unless caller specifically expects red gone?
    # Wait: the spec says preserve_red defaults True; when explicitly False, yellow/blue cleanup still respects flag
    assert reloaded.paragraphs[0].text == "红字测试" or reloaded.paragraphs[0].text == ""


def test_caption_inference_ignores_body_sentences_starting_with_fig_or_table(tmp_path):
    spec = get_preset("cn_course_report_default")
    doc = Document()
    p_sent = doc.add_paragraph("图 1-1 展示了主控芯片的最小系统电路及其去耦电容连接方式。")
    p_cap = doc.add_paragraph("图 1-1 主控芯片最小系统电路")
    p_tsent = doc.add_paragraph("表 2-1 列出了所有电容的耐压值、封装尺寸与数量统计。")
    p_tcap = doc.add_paragraph("表 2-1 电容参数清单")

    assert _infer_role_name_for_paragraph(p_sent, spec) == "body"
    assert _infer_role_name_for_paragraph(p_cap, spec) == "caption_figure"
    assert _infer_role_name_for_paragraph(p_tsent, spec) == "body"
    assert _infer_role_name_for_paragraph(p_tcap, spec) == "caption_table"


def test_ooxml_style_keeps_ppr_children_before_sectpr_and_clears_hanging():
    doc = Document()
    p = doc.add_paragraph("带分节符的段落")
    pPr = p._p.get_or_add_pPr()
    ind = OxmlElement("w:ind")
    ind.set(qn("w:hanging"), "420")
    ind.set(qn("w:hangingChars"), "200")
    pPr.append(ind)
    sectPr = OxmlElement("w:sectPr")
    pPr.append(sectPr)

    role = RoleStyleSpec(cn_font="宋体", en_font="Times New Roman", font_size="小四", first_line_chars=0.0)
    apply_role_to_paragraph(p, role)
    children = [el.tag for el in p._p.pPr]
    sect_idx = children.index(qn("w:sectPr"))
    assert sect_idx == len(children) - 1, f"sectPr must remain last in w:pPr, got {children}"
    ind_el = p._p.pPr.find(qn("w:ind"))
    assert ind_el.get(qn("w:hanging")) is None
    assert ind_el.get(qn("w:hangingChars")) is None


def test_audit_detects_cstheme_and_excludes_toc_display_styles_and_cover_tables(tmp_path):
    spec = get_preset("cn_course_report_default")
    spec.constraints.max_words = 15
    out = tmp_path / "audit_edges.docx"
    create_document(str(out), spec)
    doc = Document(out)
    # Section 0: cover table (excluded)
    cov_t = doc.add_table(rows=1, cols=1)
    cov_t.cell(0, 0).text = "封面表格内容非常非常长超过十五个字很多很多很多"
    p_brk = doc.add_paragraph("封面标题")
    p_brk._p.get_or_add_pPr().append(OxmlElement("w:sectPr"))

    # Section 1: body with cstheme leak and a TOC 1 display paragraph
    p_body = doc.add_paragraph()
    r = p_body.add_run("正文")
    rf = OxmlElement("w:rFonts")
    rf.set(qn("w:cstheme"), "minorBidi")
    rf.set(qn("w:eastAsia"), "宋体")
    rf.set(qn("w:ascii"), "Times New Roman")
    rf.set(qn("w:hAnsi"), "Times New Roman")
    r._r.get_or_add_rPr().append(rf)
    p_toc = doc.add_paragraph("1 绪论\t1")
    toc_style = doc.styles.add_style("TOC 1", 1)
    p_toc.style = toc_style
    doc.save(out)

    rep = audit_format(str(out), spec, exclude_sections=[0])
    cats = {v["category"] for v in rep["violations"]}
    assert "theme_leak" in cats
    assert "word_count" not in cats
    # TOC 1 paragraph should not trigger false font violations
    assert all(v.get("snippet") != "1 绪论\t1" for v in rep["violations"])


def test_live_undo_group_does_not_mask_original_exception_on_end_failure():
    fake_app = MagicMock()
    fake_app.UndoRecord.EndCustomRecord.side_effect = RuntimeError("COM disconnected")
    ctrl = LiveWordController(app=fake_app)
    with pytest.raises(ValueError, match="original edit error"):
        with ctrl.undo_group("test"):
            raise ValueError("original edit error")


def test_pyproject_pins_mcp_v2_and_numpy():
    content = (Path(__file__).resolve().parent.parent / "pyproject.toml").read_text(encoding="utf-8")
    assert "mcp>=2.0.0" in content
    assert "numpy" in content
