"""Pydantic FormatSpec models, Chinese font-size aliases, and report presets."""

from __future__ import annotations

import json
from pathlib import Path
from typing import Literal

from pydantic import BaseModel, Field, field_validator

CN_FONT_SIZES: dict[str, float] = {
    "初号": 42.0,
    "小初": 36.0,
    "一号": 26.0,
    "小一": 24.0,
    "二号": 22.0,
    "小二": 18.0,
    "三号": 16.0,
    "小三": 15.0,
    "四号": 14.0,
    "小四": 12.0,
    "五号": 10.5,
    "小五": 9.0,
    "六号": 7.5,
    "小六": 6.5,
    "七号": 5.5,
    "八号": 5.0,
}

# Reverse lookup rounded to 1 decimal for human-friendly reporting
PT_TO_CN_FONT_SIZE: dict[float, str] = {v: k for k, v in CN_FONT_SIZES.items()}


def resolve_font_size_pt(size: str | float | int) -> float:
    """Resolve a Chinese font size alias (e.g. '小四') or numeric pt value to float pt."""
    if isinstance(size, bool):
        raise ValueError(f"Invalid font size: {size!r}")
    if isinstance(size, (int, float)):
        val = float(size)
        if val <= 0:
            raise ValueError(f"Font size must be positive, got {val}")
        return val
    if isinstance(size, str):
        cleaned = size.strip()
        if cleaned in CN_FONT_SIZES:
            return CN_FONT_SIZES[cleaned]
        stripped_pt = cleaned.lower().removesuffix("pt").strip()
        try:
            val = float(stripped_pt)
            if val > 0:
                return val
        except ValueError:
            pass
    raise ValueError(f"Unknown font size: {size!r}")


class RoleStyleSpec(BaseModel):
    """Typography and paragraph rules for one semantic document role."""

    cn_font: str = "宋体"
    en_font: str = "Times New Roman"
    font_size: str | float = "小四"
    bold: bool = False
    italic: bool = False
    color_hex: str | None = None
    line_spacing_type: Literal["multiple", "exact"] = "multiple"
    line_spacing_value: float = 1.5
    first_line_chars: float = 0.0
    space_before_pt: float = 0.0
    space_after_pt: float = 0.0
    alignment: Literal["left", "center", "right", "justify"] = "justify"
    keep_with_next: bool = False

    @field_validator("font_size")
    @classmethod
    def _validate_font_size(cls, value: str | float) -> str | float:
        resolve_font_size_pt(value)
        return value

    @field_validator("color_hex")
    @classmethod
    def _normalize_color_hex(cls, value: str | None) -> str | None:
        if value is None:
            return None
        cleaned = value.strip().lstrip("#").upper()
        if len(cleaned) != 6 or any(c not in "0123456789ABCDEF" for c in cleaned):
            raise ValueError(f"Invalid RGB hex color: {value!r}")
        return cleaned

    @property
    def font_size_pt(self) -> float:
        return resolve_font_size_pt(self.font_size)


class PageSetupSpec(BaseModel):
    """Page dimensions and margins."""

    paper_size: Literal["A4", "Letter"] = "A4"
    margin_top_cm: float = 2.54
    margin_bottom_cm: float = 2.54
    margin_left_cm: float = 3.17
    margin_right_cm: float = 3.17

    @property
    def page_width_cm(self) -> float:
        return 21.0 if self.paper_size == "A4" else 21.59

    @property
    def page_height_cm(self) -> float:
        return 29.7 if self.paper_size == "A4" else 27.94

    @property
    def printable_width_cm(self) -> float:
        return self.page_width_cm - self.margin_left_cm - self.margin_right_cm


class ReportConstraints(BaseModel):
    """Document-level QA constraints."""

    min_words: int | None = None
    max_words: int | None = None
    min_pages: int | None = None
    max_pages: int | None = None
    forbid_yellow_highlight: bool = True
    forbid_blue_prompt: bool = True
    forbid_placeholders: list[str] = Field(default_factory=lambda: ["???", "？？？"])
    forbid_blank_pages: bool = True


class FormatSpec(BaseModel):
    """Complete formatting constitution for a Word report."""

    name: str
    description: str = ""
    page_setup: PageSetupSpec = Field(default_factory=PageSetupSpec)
    roles: dict[str, RoleStyleSpec] = Field(default_factory=dict)
    constraints: ReportConstraints = Field(default_factory=ReportConstraints)


def _build_cn_course_report_default() -> FormatSpec:
    return FormatSpec(
        name="cn_course_report_default",
        description=(
            "中文课程设计/实验报告默认规范：正文中文宋体小四、英文/数字 Times New Roman 小四、"
            "1.5倍行距、首行缩进2字符；一级标题黑体三号居中；二级标题黑体四号；三级标题宋体小四；A4。"
        ),
        page_setup=PageSetupSpec(
            paper_size="A4",
            margin_top_cm=2.54,
            margin_bottom_cm=2.54,
            margin_left_cm=3.17,
            margin_right_cm=3.17,
        ),
        roles={
            "body": RoleStyleSpec(
                cn_font="宋体",
                en_font="Times New Roman",
                font_size="小四",
                bold=False,
                line_spacing_type="multiple",
                line_spacing_value=1.5,
                first_line_chars=2.0,
                space_before_pt=0.0,
                space_after_pt=0.0,
                alignment="justify",
            ),
            "heading_1": RoleStyleSpec(
                cn_font="黑体",
                en_font="Times New Roman",
                font_size="三号",
                bold=False,
                color_hex="000000",
                line_spacing_type="multiple",
                line_spacing_value=1.5,
                first_line_chars=0.0,
                space_before_pt=12.0,
                space_after_pt=6.0,
                alignment="center",
                keep_with_next=True,
            ),
            "heading_2": RoleStyleSpec(
                cn_font="黑体",
                en_font="Times New Roman",
                font_size="四号",
                bold=False,
                color_hex="000000",
                line_spacing_type="multiple",
                line_spacing_value=1.5,
                first_line_chars=0.0,
                space_before_pt=6.0,
                space_after_pt=3.0,
                alignment="left",
                keep_with_next=True,
            ),
            "heading_3": RoleStyleSpec(
                cn_font="宋体",
                en_font="Times New Roman",
                font_size="小四",
                bold=True,
                color_hex="000000",
                line_spacing_type="multiple",
                line_spacing_value=1.5,
                first_line_chars=0.0,
                space_before_pt=3.0,
                space_after_pt=2.0,
                alignment="left",
                keep_with_next=True,
            ),
            "heading_4": RoleStyleSpec(
                cn_font="宋体",
                en_font="Times New Roman",
                font_size="小四",
                bold=False,
                color_hex="000000",
                line_spacing_type="multiple",
                line_spacing_value=1.5,
                first_line_chars=0.0,
                space_before_pt=2.0,
                space_after_pt=1.0,
                alignment="left",
                keep_with_next=True,
            ),
            "caption_figure": RoleStyleSpec(
                cn_font="宋体",
                en_font="Times New Roman",
                font_size="五号",
                bold=False,
                line_spacing_type="multiple",
                line_spacing_value=1.25,
                first_line_chars=0.0,
                space_before_pt=3.0,
                space_after_pt=6.0,
                alignment="center",
            ),
            "caption_table": RoleStyleSpec(
                cn_font="宋体",
                en_font="Times New Roman",
                font_size="五号",
                bold=False,
                line_spacing_type="multiple",
                line_spacing_value=1.25,
                first_line_chars=0.0,
                space_before_pt=6.0,
                space_after_pt=3.0,
                alignment="center",
                keep_with_next=True,
            ),
            "table_header": RoleStyleSpec(
                cn_font="宋体",
                en_font="Times New Roman",
                font_size="五号",
                bold=True,
                line_spacing_type="multiple",
                line_spacing_value=1.15,
                first_line_chars=0.0,
                space_before_pt=2.0,
                space_after_pt=2.0,
                alignment="center",
            ),
            "table_body": RoleStyleSpec(
                cn_font="宋体",
                en_font="Times New Roman",
                font_size="五号",
                bold=False,
                line_spacing_type="multiple",
                line_spacing_value=1.15,
                first_line_chars=0.0,
                space_before_pt=2.0,
                space_after_pt=2.0,
                alignment="center",
            ),
            "header": RoleStyleSpec(
                cn_font="宋体",
                en_font="Times New Roman",
                font_size="五号",
                bold=False,
                line_spacing_type="multiple",
                line_spacing_value=1.0,
                first_line_chars=0.0,
                alignment="center",
            ),
            "footer": RoleStyleSpec(
                cn_font="宋体",
                en_font="Times New Roman",
                font_size="小五",
                bold=False,
                line_spacing_type="multiple",
                line_spacing_value=1.0,
                first_line_chars=0.0,
                alignment="center",
            ),
            "toc": RoleStyleSpec(
                cn_font="宋体",
                en_font="Times New Roman",
                font_size="小四",
                bold=False,
                line_spacing_type="multiple",
                line_spacing_value=1.5,
                first_line_chars=0.0,
                alignment="left",
            ),
        },
        constraints=ReportConstraints(
            forbid_yellow_highlight=True,
            forbid_blue_prompt=True,
            forbid_placeholders=["???", "？？？"],
            forbid_blank_pages=True,
        ),
    )


_PRESETS = {
    "cn_course_report_default": _build_cn_course_report_default,
}


def list_presets() -> list[str]:
    """Return available built-in FormatSpec preset names."""
    return sorted(_PRESETS.keys())


def get_preset(name: str = "cn_course_report_default") -> FormatSpec:
    """Return a fresh copy of a built-in FormatSpec preset."""
    if name not in _PRESETS:
        available = ", ".join(list_presets())
        raise ValueError(f"Unknown preset {name!r}. Available: {available}")
    return _PRESETS[name]()


def load_format_spec(spec_or_path: str | dict | FormatSpec) -> FormatSpec:
    """Load a FormatSpec from an instance, dict, preset name, JSON string, or JSON file path."""
    if isinstance(spec_or_path, FormatSpec):
        return spec_or_path.model_copy(deep=True)
    if isinstance(spec_or_path, dict):
        return FormatSpec.model_validate(spec_or_path)
    if isinstance(spec_or_path, str):
        raw = spec_or_path.strip()
        if raw in _PRESETS:
            return get_preset(raw)
        path = Path(raw)
        if path.exists() and path.is_file():
            data = json.loads(path.read_text(encoding="utf-8"))
            return FormatSpec.model_validate(data)
        if raw.startswith("{"):
            data = json.loads(raw)
            return FormatSpec.model_validate(data)
        raise ValueError(f"Cannot load FormatSpec from {spec_or_path!r} (not a preset, file, or JSON object)")
    raise TypeError(f"Unsupported format_spec type: {type(spec_or_path).__name__}")
