import pytest
from word_craft.models import FormatSpec, get_preset, load_format_spec, resolve_font_size_pt


def test_chinese_font_size_resolution():
    assert resolve_font_size_pt("小四") == 12.0
    assert resolve_font_size_pt("三号") == 16.0
    assert resolve_font_size_pt("四号") == 14.0
    assert resolve_font_size_pt("五号") == 10.5
    assert resolve_font_size_pt(12) == 12.0
    with pytest.raises(ValueError):
        resolve_font_size_pt("不存在字号")


def test_default_preset_matches_cn_course_report():
    spec = get_preset("cn_course_report_default")
    assert spec.roles["body"].cn_font == "宋体"
    assert spec.roles["body"].en_font == "Times New Roman"
    assert spec.roles["body"].font_size_pt == 12.0
    assert spec.roles["body"].line_spacing_value == 1.5
    assert spec.roles["body"].first_line_chars == 2.0
    assert spec.roles["heading_1"].cn_font == "黑体"
    assert spec.roles["heading_1"].font_size_pt == 16.0
    assert spec.roles["heading_1"].alignment == "center"
    assert spec.roles["heading_1"].color_hex == "000000"
    assert spec.roles["heading_2"].cn_font == "黑体"
    assert spec.roles["heading_2"].font_size_pt == 14.0
    assert spec.roles["heading_2"].color_hex == "000000"
    assert spec.roles["heading_3"].cn_font == "宋体"
    assert spec.roles["heading_3"].font_size_pt == 12.0
    assert spec.roles["heading_3"].color_hex == "000000"


def test_load_format_spec_from_json_file_and_preset(tmp_path):
    spec = get_preset("cn_course_report_default")
    p = tmp_path / "spec.json"
    p.write_text(spec.model_dump_json(), encoding="utf-8")
    loaded = load_format_spec(str(p))
    assert loaded.name == spec.name
    assert load_format_spec("cn_course_report_default").name == spec.name
