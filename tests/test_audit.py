from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import RGBColor
from word_craft.audit import audit_format, fix_audit_issues
from word_craft.models import get_preset
from word_craft.ooxml_academic import insert_equation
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


def test_audit_skips_omml_equations_and_flags_blue_yellow_prompts(tmp_path):
    out = tmp_path / "mixed.docx"
    create_document(str(out), "cn_course_report_default")
    insert_blocks(str(out), [{"type": "paragraph", "text": "合规正文段。"}])
    insert_equation(str(out), r"E = mc^2", mode="display")
    doc = Document(out)
    p = doc.add_paragraph()
    r = p.add_run("（请删掉蓝色提示）")
    r.font.color.rgb = RGBColor(0x00, 0x00, 0xFF)
    doc.save(out)

    report = audit_format(str(out), "cn_course_report_default")
    cats = {v["category"] for v in report["violations"]}
    assert "blue_prompt" in cats
    fix_audit_issues(str(out), "cn_course_report_default", clean_prompts=True)
    report_after = audit_format(str(out), "cn_course_report_default")
    assert report_after["passed"] is True


def test_audit_recognizes_figure_and_table_captions(tmp_path):
    from PIL import Image
    from word_craft.ooxml_academic import insert_figure, insert_table

    img = tmp_path / "demo.png"
    Image.new("RGB", (400, 200), color="white").save(img)
    out = tmp_path / "captions.docx"
    create_document(str(out), "cn_course_report_default")
    insert_blocks(str(out), [{"type": "paragraph", "text": "如图表所示为测试数据。"}])
    insert_table(str(out), ["参数", "值"], [["R", "1kΩ"]], caption="表 1-1 测试电阻参数")
    insert_figure(str(out), str(img), caption="图 1-1 电路测试截图", width_ratio=0.6)

    report = audit_format(str(out), "cn_course_report_default")
    assert report["passed"] is True, f"Unexpected violations: {report['violations']}"
