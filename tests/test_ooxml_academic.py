import pytest
from PIL import Image
from docx import Document
from docx.oxml.ns import qn
from word_craft.ooxml_academic import (
    configure_sections_and_headers,
    insert_equation,
    insert_figure,
    insert_table,
    insert_toc_field,
    latex_to_omml_element,
)
from word_craft.ooxml_edit import create_document


def test_insert_equation_valid_omml_and_invalid_latex_error(tmp_path):
    omml = latex_to_omml_element(r"f_c = \frac{1}{2\pi \sqrt{LC}}")
    assert omml.tag.endswith("oMath")
    assert len(list(omml)) > 0

    out = tmp_path / "eq.docx"
    create_document(str(out))
    res = insert_equation(
        str(out),
        r"V_{out} = \sum_{i=1}^{n} R_i I_i",
        mode="numbered",
        equation_number="(2-1)",
    )
    assert res["ok"] is True
    xml_str = Document(out).element.xml
    assert "oMath" in xml_str and "(2-1)" in xml_str

    with pytest.raises(ValueError):
        latex_to_omml_element("")


def test_insert_three_line_table_with_top_caption(tmp_path):
    out = tmp_path / "tbl.docx"
    create_document(str(out))
    res = insert_table(
        str(out),
        headers=["元件", "封装", "数量"],
        rows=[["STM32F405", "LQFP64", "1"], ["C1", "0603", "10"]],
        style="three_line",
        caption="表 2-1 核心元器件清单",
    )
    assert res["rows"] == 3
    doc = Document(out)
    assert any("表 2-1 核心元器件清单" in p.text for p in doc.paragraphs)
    trPr = doc.tables[0].rows[0]._tr.trPr
    assert trPr.find(qn("w:tblHeader")) is not None
    assert trPr.find(qn("w:cantSplit")) is not None


def test_insert_figure_width_ratio_and_rotate_90_with_bottom_caption(tmp_path):
    img_path = tmp_path / "sch.png"
    Image.new("RGB", (800, 400), color="white").save(img_path)
    out = tmp_path / "fig.docx"
    create_document(str(out))
    res = insert_figure(
        str(out),
        str(img_path),
        caption="图 3-1 系统电路原理图",
        width_ratio=1.0,
        rotate_90=True,
    )
    assert res["rotated_90"] is True
    assert res["width_cm"] > 13.0
    doc = Document(out)
    assert doc.paragraphs[-1].text == "图 3-1 系统电路原理图"
    assert doc.paragraphs[-2].paragraph_format.keep_with_next is True
    assert doc.paragraphs[-2].paragraph_format.space_before is not None
    assert doc.paragraphs[-2].paragraph_format.space_before.pt >= 6.0


def test_sections_headers_and_toc_field(tmp_path):
    out = tmp_path / "sec.docx"
    create_document(str(out))
    insert_toc_field(str(out), title="目 录", levels="1-3")
    configure_sections_and_headers(
        str(out),
        section_index=0,
        header_text="中原工学院实习报告",
        show_page_number=True,
        restart_page_number_at=1,
    )
    doc = Document(out)
    assert "TOC" in doc.element.xml
    assert "中原工学院实习报告" in doc.sections[0].header.paragraphs[0].text
    pgNumType = doc.sections[0]._sectPr.find(qn("w:pgNumType"))
    assert pgNumType is not None and pgNumType.get(qn("w:start")) == "1"
