from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import RGBColor
from word_craft.ooxml_edit import (
    apply_format_spec,
    clean_template_prompts,
    create_document,
    fill_template,
    format_paragraph_range,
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


def test_insert_blocks_after_anchor_paragraph(tmp_path):
    out = tmp_path / "anchor.docx"
    create_document(str(out))
    insert_blocks(
        str(out),
        [
            {"type": "heading", "level": 1, "text": "第一章"},
            {"type": "heading", "level": 1, "text": "第二章"},
        ],
    )
    insert_blocks(
        str(out),
        [{"type": "paragraph", "text": "插入到第一章后面"}],
        insert_after_text="第一章",
    )
    texts = [p.text for p in Document(out).paragraphs]
    assert texts.index("插入到第一章后面") == texts.index("第一章") + 1


def test_fill_template_preserves_cover_font_across_split_runs(tmp_path):
    doc = Document()
    p = doc.add_paragraph()
    r1 = p.add_run("学 号：")
    r2 = p.add_run("？")
    r3 = p.add_run("？？")
    for r in (r1, r2, r3):
        r.font.name = "黑体"
        r.font.bold = True
    t = doc.add_table(rows=1, cols=2)
    t.cell(0, 0).text = "姓名"
    t.cell(0, 1).text = "???"
    path = tmp_path / "cover.docx"
    doc.save(path)

    res = fill_template(
        str(path),
        {"学 号：？？？": "学 号：2025010101"},
        table_cells=[{"table_index": 0, "row": 0, "col": 1, "text": "张三"}],
    )
    assert res["replacements_made"] == 1
    assert res["table_cells_updated"] == 1
    reloaded = Document(path)
    assert reloaded.paragraphs[0].text == "学 号：2025010101"
    assert reloaded.paragraphs[0].runs[0].font.bold is True
    assert reloaded.tables[0].cell(0, 1).text == "张三"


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


def test_apply_format_spec_and_format_range(tmp_path):
    out = tmp_path / "fmt.docx"
    create_document(str(out))
    doc = Document(out)
    p0 = doc.add_paragraph("封面保护行")
    p0.runs[0].font.name = "楷体"
    doc.add_paragraph("需要被规范化的正文段落 Test")
    doc.save(out)

    res = apply_format_spec(str(out), "cn_course_report_default", exclude_paragraphs=[0])
    assert res["styled_paragraphs"] == 1
    res2 = format_paragraph_range(str(out), 1, 1, {"font_size": "小三", "bold": True})
    assert res2["updated_paragraphs"] == 1
    reloaded = Document(out)
    assert reloaded.paragraphs[0].runs[0].font.name == "楷体"
    assert reloaded.paragraphs[1].runs[0]._r.rPr.find(qn("w:sz")).get(qn("w:val")) == "30"
