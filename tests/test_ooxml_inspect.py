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
