#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = [
#   "python-docx",
# ]
# ///
"""Inspect, standardize, and validate DOCX formatting."""

from __future__ import annotations

import argparse
import copy
import json
import logging
import os
import re
import subprocess
import sys
from collections import Counter
from pathlib import Path
from typing import Any, Iterable

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


LOGGER = logging.getLogger("word-standardizer")

PRESETS: dict[str, dict[str, Any]] = {
    "enterprise-technical": {
        "body_font": "仿宋",
        "body_size_pt": 12.0,
        "body_alignment": "keep",
        "body_first_line_indent_chars": 0.0,
        "heading_font": "仿宋",
        "heading_sizes_pt": {
            "1": 16.0, "2": 14.0, "3": 12.0, "4": 12.0,
            "5": 12.0, "6": 12.0, "7": 12.0, "8": 12.0,
        },
        "heading_spacing_pt": {
            "1": [0.0, 0.0], "2": [0.0, 0.0], "3": [0.0, 0.0],
            "4": [0.0, 0.0], "5": [0.0, 0.0], "6": [0.0, 0.0],
            "7": [0.0, 0.0], "8": [0.0, 0.0],
        },
        "title_font": "仿宋",
        "title_size_pt": 18.0,
        "title_bold": True,
        "title_space_before_pt": 0.0,
        "title_space_after_pt": 6.0,
        "cover_info_font": "仿宋",
        "cover_info_size_pt": 12.0,
        "cover_info_space_before_pt": 0.0,
        "cover_info_space_after_pt": 0.0,
        "caption_font": "仿宋",
        "caption_size_pt": 12.0,
        "caption_space_before_pt": 0.0,
        "caption_space_after_pt": 0.0,
        "line_spacing": 1.5,
        "space_before_pt": 0.0,
        "space_after_pt": 0.0,
        "margin_top_in": 1.0,
        "margin_bottom_in": 1.0,
        "margin_left_in": 0.75,
        "margin_right_in": 0.75,
        "table_border_pt": 0.5,
        "prevent_table_row_split": False,
        "page_number": False,
    },
    "simple-business": {
        "body_font": "宋体",
        "body_size_pt": 12.0,
        "body_alignment": "keep",
        "body_first_line_indent_chars": 0.0,
        "heading_font": "黑体",
        "heading_sizes_pt": {
            "1": 16.0, "2": 14.0, "3": 12.0, "4": 12.0,
            "5": 12.0, "6": 12.0, "7": 12.0, "8": 12.0,
        },
        "heading_spacing_pt": {
            "1": [0.0, 0.0], "2": [0.0, 0.0], "3": [0.0, 0.0],
            "4": [0.0, 0.0], "5": [0.0, 0.0], "6": [0.0, 0.0],
            "7": [0.0, 0.0], "8": [0.0, 0.0],
        },
        "title_font": "黑体",
        "title_size_pt": 18.0,
        "title_bold": True,
        "title_space_before_pt": 0.0,
        "title_space_after_pt": 6.0,
        "cover_info_font": "宋体",
        "cover_info_size_pt": 12.0,
        "cover_info_space_before_pt": 0.0,
        "cover_info_space_after_pt": 0.0,
        "caption_font": "宋体",
        "caption_size_pt": 12.0,
        "caption_space_before_pt": 0.0,
        "caption_space_after_pt": 0.0,
        "line_spacing": 1.5,
        "space_before_pt": 0.0,
        "space_after_pt": 0.0,
        "margin_top_in": 1.0,
        "margin_bottom_in": 1.0,
        "margin_left_in": 0.75,
        "margin_right_in": 0.75,
        "table_border_pt": 0.5,
        "prevent_table_row_split": False,
        "page_number": True,
    },
    "enterprise-polished": {
        "body_font": "仿宋",
        "body_size_pt": 12.0,
        "body_alignment": "justify",
        "body_first_line_indent_chars": 2.0,
        "heading_font": "黑体",
        "heading_sizes_pt": {
            "1": 16.0, "2": 14.0, "3": 12.0, "4": 12.0,
            "5": 12.0, "6": 12.0, "7": 12.0, "8": 12.0,
        },
        "heading_spacing_pt": {
            "1": [12.0, 6.0], "2": [10.0, 4.0], "3": [6.0, 3.0],
            "4": [3.0, 0.0], "5": [3.0, 0.0], "6": [3.0, 0.0],
            "7": [3.0, 0.0], "8": [3.0, 0.0],
        },
        "title_font": "黑体",
        "title_size_pt": 22.0,
        "title_bold": True,
        "title_space_before_pt": 210.0,
        "title_space_after_pt": 30.0,
        "cover_info_font": "仿宋",
        "cover_info_size_pt": 16.0,
        "cover_info_space_before_pt": 0.0,
        "cover_info_space_after_pt": 6.0,
        "caption_font": "宋体",
        "caption_size_pt": 10.5,
        "caption_space_before_pt": 3.0,
        "caption_space_after_pt": 6.0,
        "line_spacing": 1.5,
        "space_before_pt": 0.0,
        "space_after_pt": 0.0,
        "margin_top_in": 1.0,
        "margin_bottom_in": 1.0,
        "margin_left_in": 0.75,
        "margin_right_in": 0.75,
        "table_border_pt": 0.5,
        "prevent_table_row_split": True,
        "page_number": False,
    },
}

ALLOWED_CONFIG_KEYS = frozenset(next(iter(PRESETS.values())).keys())
HEADING_ALIASES = {
    **{f"H{level}": level for level in range(1, 9)},
    **{f"标题 {level}": level for level in range(1, 9)},
    **{f"Heading {level}": level for level in range(1, 9)},
}
COVER_INFO_STYLE_NAMES = {
    "Subtitle", "副标题", "Author", "作者", "Date", "日期",
    "Cover Info", "封面信息", "Cover Unit", "封面单位",
    "Cover Author", "封面编写人", "Cover Date", "封面日期",
}
CAPTION_STYLE_NAMES = {"Caption", "题注", "图注", "表注"}
BODY_STYLE_NAMES = {"Normal", "正文", "Body Text", "正文文本", "First Paragraph"}


def configure_logging(verbose: bool) -> None:
    logging.basicConfig(
        level=logging.DEBUG if verbose else logging.INFO,
        format="[%(levelname)s] %(message)s",
    )


def load_profile(preset: str, config_path: Path | None) -> dict[str, Any]:
    profile = copy.deepcopy(PRESETS[preset])
    if not config_path:
        return profile
    with config_path.open("r", encoding="utf-8") as handle:
        overrides = json.load(handle)
    if not isinstance(overrides, dict):
        raise ValueError("自定义配置必须是 JSON 对象")
    unknown = sorted(set(overrides) - ALLOWED_CONFIG_KEYS)
    if unknown:
        raise ValueError(f"未知配置字段: {', '.join(unknown)}")
    for key in ("heading_sizes_pt", "heading_spacing_pt"):
        if key in overrides:
            if not isinstance(overrides[key], dict):
                raise ValueError(f"{key} 必须是映射")
            profile[key].update(overrides.pop(key))
    profile.update(overrides)
    validate_profile(profile)
    return profile


def validate_profile(profile: dict[str, Any]) -> None:
    font_keys = ("body_font", "heading_font", "title_font", "cover_info_font", "caption_font")
    if any(not str(profile[key]).strip() for key in font_keys):
        raise ValueError("字体名称不能为空")
    for key in (
        "body_size_pt", "title_size_pt", "cover_info_size_pt", "caption_size_pt",
        "line_spacing", "margin_top_in", "margin_bottom_in", "margin_left_in",
        "margin_right_in", "table_border_pt",
    ):
        if float(profile[key]) <= 0:
            raise ValueError(f"{key} 必须大于 0")
    for key in (
        "space_before_pt", "space_after_pt", "body_first_line_indent_chars",
        "title_space_before_pt", "title_space_after_pt", "cover_info_space_before_pt",
        "cover_info_space_after_pt", "caption_space_before_pt", "caption_space_after_pt",
    ):
        if float(profile[key]) < 0:
            raise ValueError(f"{key} 不能小于 0")
    if profile["body_alignment"] not in {"keep", "left", "center", "right", "justify"}:
        raise ValueError("body_alignment 必须是 keep/left/center/right/justify")
    for key in ("title_bold", "prevent_table_row_split", "page_number"):
        if not isinstance(profile[key], bool):
            raise ValueError(f"{key} 必须是布尔值")
    sizes = profile.get("heading_sizes_pt")
    if not isinstance(sizes, dict) or any(float(value) <= 0 for value in sizes.values()):
        raise ValueError("heading_sizes_pt 必须是正数映射")
    spacing = profile.get("heading_spacing_pt")
    if not isinstance(spacing, dict):
        raise ValueError("heading_spacing_pt 必须是映射")
    for level in range(1, 9):
        values = spacing.get(str(level))
        if (
            not isinstance(values, list)
            or len(values) != 2
            or any(float(value) < 0 for value in values)
        ):
            raise ValueError(f"heading_spacing_pt.{level} 必须是两个非负数的列表")


def require_docx(path: Path) -> None:
    if path.suffix.lower() != ".docx":
        raise ValueError(f"仅支持 .docx 文件: {path}")
    if not path.is_file():
        raise FileNotFoundError(path)


def heading_level(paragraph: Any) -> int | None:
    style_name = paragraph.style.name if paragraph.style is not None else ""
    if style_name in HEADING_ALIASES:
        return HEADING_ALIASES[style_name]
    lowered = style_name.lower()
    if lowered.startswith("heading "):
        suffix = lowered.removeprefix("heading ").strip()
        if suffix.isdigit() and 1 <= int(suffix) <= 8:
            return int(suffix)
    if lowered.startswith("h") and lowered[1:].isdigit():
        level = int(lowered[1:])
        if 1 <= level <= 8:
            return level
    return None


def set_run_font(run: Any, font_name: str, size_pt: float, bold: bool | None = None) -> None:
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    if bold is not None:
        run.font.bold = bold
    rpr = run._element.get_or_add_rPr()
    fonts = rpr.rFonts
    if fonts is None:
        fonts = OxmlElement("w:rFonts")
        rpr.insert(0, fonts)
    for attr in ("ascii", "hAnsi", "eastAsia", "cs"):
        fonts.set(qn(f"w:{attr}"), font_name)


def set_run_color(run: Any, color_hex: str = "000000") -> None:
    run.font.color.rgb = RGBColor.from_string(color_hex)


def set_style_font(style: Any, font_name: str, size_pt: float, bold: bool = False) -> None:
    style.font.name = font_name
    style.font.size = Pt(size_pt)
    style.font.bold = bold
    style.font.color.rgb = RGBColor(0, 0, 0)
    rpr = style.element.get_or_add_rPr()
    fonts = rpr.rFonts
    if fonts is None:
        fonts = OxmlElement("w:rFonts")
        rpr.insert(0, fonts)
    for attr in ("ascii", "hAnsi", "eastAsia", "cs"):
        fonts.set(qn(f"w:{attr}"), font_name)


def set_child_value(parent: Any, tag: str, value: str) -> Any:
    element = parent.find(qn(tag))
    if element is None:
        element = OxmlElement(tag)
        parent.append(element)
    element.set(qn("w:val"), value)
    return element


def remove_paragraph_borders(element: Any) -> None:
    ppr = element.get_or_add_pPr()
    borders = ppr.find(qn("w:pBdr"))
    if borders is not None:
        ppr.remove(borders)


def next_numbering_id(numbering: Any, tag: str, attr: str, default: int) -> int:
    values = [
        int(element.get(qn(attr)))
        for element in numbering.findall(qn(tag))
        if element.get(qn(attr)) is not None
    ]
    return max(values, default=default) + 1


def add_multilevel_numbering(document: Any, levels: int, profile: dict[str, Any]) -> int:
    numbering = document.part.numbering_part.element
    abstract_id = next_numbering_id(numbering, "w:abstractNum", "w:abstractNumId", -1)
    num_id = next_numbering_id(numbering, "w:num", "w:numId", 0)

    abstract = OxmlElement("w:abstractNum")
    abstract.set(qn("w:abstractNumId"), str(abstract_id))
    set_child_value(abstract, "w:multiLevelType", "multilevel")
    nsid = set_child_value(abstract, "w:nsid", f"5753{levels:04X}")
    nsid.set(qn("w:val"), f"5753{levels:04X}")

    for level_index in range(levels):
        level_number = level_index + 1
        lvl = OxmlElement("w:lvl")
        lvl.set(qn("w:ilvl"), str(level_index))
        set_child_value(lvl, "w:start", "1")
        set_child_value(lvl, "w:numFmt", "decimal")
        set_child_value(lvl, "w:pStyle", f"H{level_number}")
        set_child_value(
            lvl,
            "w:lvlText",
            ".".join(f"%{index}" for index in range(1, level_number + 1)),
        )
        set_child_value(lvl, "w:suff", "space")
        set_child_value(lvl, "w:lvlJc", "left")

        ppr = OxmlElement("w:pPr")
        indent = OxmlElement("w:ind")
        indent.set(qn("w:left"), "0")
        indent.set(qn("w:hanging"), "0")
        ppr.append(indent)
        lvl.append(ppr)

        rpr = OxmlElement("w:rPr")
        fonts = OxmlElement("w:rFonts")
        for attr in ("ascii", "hAnsi", "eastAsia", "cs"):
            fonts.set(qn(f"w:{attr}"), str(profile["heading_font"]))
        rpr.append(fonts)
        rpr.append(OxmlElement("w:b"))
        size = OxmlElement("w:sz")
        size.set(
            qn("w:val"),
            str(round(float(profile["heading_sizes_pt"].get(str(level_number), profile["body_size_pt"])) * 2)),
        )
        rpr.append(size)
        lvl.append(rpr)
        abstract.append(lvl)

    numbering.append(abstract)
    num = OxmlElement("w:num")
    num.set(qn("w:numId"), str(num_id))
    set_child_value(num, "w:abstractNumId", str(abstract_id))
    numbering.append(num)
    return num_id


def configure_h_styles(
    document: Any,
    levels: int,
    num_id: int,
    profile: dict[str, Any],
    h1_page_break: bool,
) -> None:
    normal = document.styles["Normal"]
    for level in range(1, levels + 1):
        style_name = f"H{level}"
        style = (
            document.styles[style_name]
            if style_name in document.styles
            else document.styles.add_style(style_name, WD_STYLE_TYPE.PARAGRAPH)
        )
        style.base_style = normal
        style.next_paragraph_style = normal
        set_style_font(
            style,
            str(profile["heading_font"]),
            float(profile["heading_sizes_pt"].get(str(level), profile["body_size_pt"])),
            True,
        )
        fmt = style.paragraph_format
        before, after = heading_spacing(profile, level)
        fmt.left_indent = Pt(0)
        fmt.first_line_indent = Pt(0)
        fmt.space_before = Pt(before)
        fmt.space_after = Pt(after)
        fmt.line_spacing = float(profile["line_spacing"])
        fmt.keep_with_next = True
        fmt.page_break_before = bool(h1_page_break and level == 1)

        ppr = style.element.get_or_add_pPr()
        num_pr = ppr.find(qn("w:numPr"))
        if num_pr is not None:
            ppr.remove(num_pr)
        num_pr = OxmlElement("w:numPr")
        set_child_value(num_pr, "w:ilvl", str(level - 1))
        set_child_value(num_pr, "w:numId", str(num_id))
        ppr.append(num_pr)
        set_child_value(ppr, "w:outlineLvl", str(level - 1))
        if style.element.find(qn("w:qFormat")) is None:
            style.element.append(OxmlElement("w:qFormat"))


def map_legacy_heading_styles(document: Any, levels: int) -> int:
    mapped = 0
    for paragraph in document.paragraphs:
        style_name = paragraph.style.name if paragraph.style is not None else ""
        if style_name.startswith("H") and style_name[1:].isdigit():
            continue
        level = heading_level(paragraph)
        if level and level <= levels:
            paragraph.style = document.styles[f"H{level}"]
            mapped += 1
    return mapped


def bind_heading_paragraphs(document: Any, levels: int, num_id: int) -> int:
    bound = 0
    for paragraph in document.paragraphs:
        level = heading_level(paragraph)
        if not level or level > levels:
            continue
        ppr = paragraph._p.get_or_add_pPr()
        existing = ppr.find(qn("w:numPr"))
        if existing is not None:
            ppr.remove(existing)
        num_pr = OxmlElement("w:numPr")
        set_child_value(num_pr, "w:ilvl", str(level - 1))
        set_child_value(num_pr, "w:numId", str(num_id))
        ppr.append(num_pr)
        bound += 1
    return bound


def configure_toc_styles(document: Any, levels: int, profile: dict[str, Any]) -> None:
    usable_width = Inches(
        8.27 - float(profile["margin_left_in"]) - float(profile["margin_right_in"])
    )
    for level in range(1, levels + 1):
        name = f"TOC {level}"
        style = (
            document.styles[name]
            if name in document.styles
            else document.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        )
        set_style_font(style, str(profile["body_font"]), float(profile["body_size_pt"]), level == 1)
        left_indent = Inches((level - 1) * 0.25)
        style.paragraph_format.left_indent = left_indent
        style.paragraph_format.first_line_indent = Pt(0)
        style.paragraph_format.space_before = Pt(2 if level == 1 else 0)
        style.paragraph_format.space_after = Pt(0)
        style.paragraph_format.line_spacing = float(profile["line_spacing"])
        style.paragraph_format.tab_stops.add_tab_stop(
            usable_width - left_indent,
            WD_TAB_ALIGNMENT.RIGHT,
            WD_TAB_LEADER.DOTS,
        )


def enable_field_updates(document: Any) -> None:
    settings = document.settings.element
    update = settings.find(qn("w:updateFields"))
    if update is None:
        update = OxmlElement("w:updateFields")
        settings.append(update)
    update.set(qn("w:val"), "true")


def has_toc_field(document: Any) -> bool:
    instructions = document._element.xpath(".//w:instrText")
    return any((element.text or "").strip().startswith("TOC ") for element in instructions)


def has_builtin_toc_container(document: Any) -> bool:
    for sdt in document._element.xpath(".//w:sdt"):
        instructions = sdt.iter(qn("w:instrText"))
        if not any((element.text or "").strip().startswith("TOC ") for element in instructions):
            continue
        galleries = sdt.iter(qn("w:docPartGallery"))
        if any(
            (gallery.get(qn("w:val")) or "").strip().lower()
            in {"table of contents", "目录"}
            for gallery in galleries
        ):
            return True
    return False


def materialize_word_auto_toc(path: Path, levels: int) -> None:
    script = Path(__file__).with_name("insert_word_auto_toc.ps1")
    if not script.exists():
        raise FileNotFoundError(f"缺少 Word 自动目录脚本: {script}")
    powershell = os.environ.get(
        "WORD_STANDARDIZER_POWERSHELL",
        r"C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe",
    )
    command = [
        powershell,
        "-NoProfile",
        "-ExecutionPolicy",
        "Bypass",
        "-File",
        str(script),
        "-Path",
        str(path.resolve()),
        "-Levels",
        str(levels),
    ]
    completed = subprocess.run(
        command,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=120,
        check=False,
    )
    if completed.returncode != 0:
        detail = (completed.stderr or completed.stdout).strip()
        raise RuntimeError(
            "无法通过 Microsoft Word 插入内置“自动目录 1”。"
            f"请确认桌面版 Word 可用。{detail}"
        )
    if completed.stdout.strip():
        LOGGER.info("%s", completed.stdout.strip())


def insert_custom_toc(document: Any, levels: int, profile: dict[str, Any]) -> bool:
    configure_toc_styles(document, levels, profile)
    enable_field_updates(document)
    if has_toc_field(document):
        return False

    placeholder = next(
        (paragraph for paragraph in document.paragraphs if paragraph.text.strip() == "[[TOC]]"),
        None,
    )
    if placeholder is not None:
        toc_title = placeholder
        toc_title.text = "目录"
    else:
        toc_title = document.add_paragraph("目录")
    toc_title_style = (
        document.styles["TOC Title"]
        if "TOC Title" in document.styles
        else document.styles.add_style("TOC Title", WD_STYLE_TYPE.PARAGRAPH)
    )
    set_style_font(toc_title_style, str(profile["heading_font"]), 16.0, True)
    toc_title.style = toc_title_style

    toc_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    toc_title.paragraph_format.space_before = Pt(8)
    toc_title.paragraph_format.space_after = Pt(8)
    for run in toc_title.runs:
        set_run_font(run, str(profile["heading_font"]), 16.0, True)

    field_paragraph = document.add_paragraph()
    begin_run = field_paragraph.add_run()
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    begin.set(qn("w:dirty"), "true")
    begin_run._r.append(begin)

    instruction_run = field_paragraph.add_run()
    instruction = OxmlElement("w:instrText")
    instruction.set(qn("xml:space"), "preserve")
    style_map = ",".join(f"H{level},{level}" for level in range(1, levels + 1))
    instruction.text = f' TOC \\t "{style_map}" \\h \\z '
    instruction_run._r.append(instruction)

    separate_run = field_paragraph.add_run()
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    separate_run._r.append(separate)
    placeholder_run = field_paragraph.add_run("在 Word 中更新域以生成目录")
    set_run_font(placeholder_run, str(profile["body_font"]), float(profile["body_size_pt"]))
    end_run = field_paragraph.add_run()
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    end_run._r.append(end)

    if placeholder is not None:
        toc_title._p.addnext(field_paragraph._p)
    else:
        title_anchor = next(
            (
                paragraph
                for paragraph in document.paragraphs
                if paragraph is not toc_title
                and paragraph.style is not None
                and paragraph.style.name == "Title"
            ),
            None,
        )
        if title_anchor is not None:
            title_anchor._p.addnext(field_paragraph._p)
            title_anchor._p.addnext(toc_title._p)
        else:
            body = document._body._element
            body.insert(0, field_paragraph._p)
            body.insert(0, toc_title._p)
    return True


def apply_multilevel_headings(
    document: Any,
    levels: int,
    toc_levels: int,
    profile: dict[str, Any],
    h1_page_break: bool,
) -> dict[str, int]:
    if not 1 <= levels <= 8:
        raise ValueError("多级标题层级必须在 1 到 8 之间")
    if not 0 <= toc_levels <= levels:
        raise ValueError("目录层级必须在 0 到多级标题层级之间")
    num_id = add_multilevel_numbering(document, levels, profile)
    configure_h_styles(document, levels, num_id, profile, h1_page_break)
    mapped = map_legacy_heading_styles(document, levels)
    bound = bind_heading_paragraphs(document, levels, num_id)
    toc_inserted = insert_custom_toc(document, toc_levels, profile) if toc_levels else False
    return {
        "heading_levels_configured": levels,
        "heading_paragraphs_mapped": mapped,
        "heading_paragraphs_numbered": bound,
        "toc_levels_configured": toc_levels,
        "toc_inserted": int(toc_inserted),
    }


def iter_table_paragraphs(table: Any) -> Iterable[Any]:
    for row in table.rows:
        for cell in row.cells:
            yield from cell.paragraphs
            for nested in cell.tables:
                yield from iter_table_paragraphs(nested)


def iter_all_paragraphs(document: Any) -> Iterable[Any]:
    yield from document.paragraphs
    for table in document.tables:
        yield from iter_table_paragraphs(table)
    for section in document.sections:
        for part in (section.header, section.footer):
            yield from part.paragraphs
            for table in part.tables:
                yield from iter_table_paragraphs(table)


def iter_all_tables(document: Any) -> Iterable[Any]:
    def descend(table: Any) -> Iterable[Any]:
        yield table
        for row in table.rows:
            for cell in row.cells:
                for nested in cell.tables:
                    yield from descend(nested)

    for table in document.tables:
        yield from descend(table)
    for section in document.sections:
        for part in (section.header, section.footer):
            for table in part.tables:
                yield from descend(table)


def set_paragraph_format(paragraph: Any, profile: dict[str, Any]) -> None:
    fmt = paragraph.paragraph_format
    fmt.space_before = Pt(float(profile["space_before_pt"]))
    fmt.space_after = Pt(float(profile["space_after_pt"]))
    fmt.line_spacing = float(profile["line_spacing"])


def heading_spacing(profile: dict[str, Any], level: int) -> tuple[float, float]:
    values = profile["heading_spacing_pt"].get(str(level), [0.0, 0.0])
    return float(values[0]), float(values[1])


def paragraph_role(paragraph: Any) -> str:
    style_name = paragraph.style.name if paragraph.style is not None else ""
    if style_name in {"Title", "标题"}:
        return "title"
    if style_name == "TOC Title":
        return "toc-title"
    if style_name in COVER_INFO_STYLE_NAMES:
        return "cover-info"
    if style_name in CAPTION_STYLE_NAMES:
        return "caption"
    return "body"


def set_paragraph_keep_lines(paragraph: Any, keep_together: bool = True) -> None:
    paragraph.paragraph_format.widow_control = True
    paragraph.paragraph_format.keep_together = keep_together


def apply_body_alignment(paragraph: Any, profile: dict[str, Any]) -> None:
    parent_tag = paragraph._p.getparent().tag
    if parent_tag == qn("w:tc"):
        paragraph.paragraph_format.first_line_indent = Pt(0)
        return
    if parent_tag != qn("w:body"):
        return
    alignment = profile["body_alignment"]
    if alignment == "left":
        paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
    elif alignment == "center":
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif alignment == "right":
        paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    elif alignment == "justify":
        paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    style_name = paragraph.style.name if paragraph.style is not None else ""
    if style_name in BODY_STYLE_NAMES:
        indent_chars = float(profile["body_first_line_indent_chars"])
        paragraph.paragraph_format.first_line_indent = Pt(
            float(profile["body_size_pt"]) * indent_chars
        )


def toc_style_level(paragraph: Any) -> int | None:
    style_name = paragraph.style.name if paragraph.style is not None else ""
    match = re.fullmatch(r"(?:toc|目录)\s*(\d+)", style_name.strip(), flags=re.IGNORECASE)
    if not match:
        return None
    level = int(match.group(1))
    return level if 1 <= level <= 9 else None


def cover_block(document: Any) -> tuple[Any | None, list[Any]]:
    paragraphs = document.paragraphs
    title_index = next(
        (
            index
            for index, paragraph in enumerate(paragraphs)
            if paragraph_role(paragraph) == "title" and paragraph.text.strip()
        ),
        None,
    )
    if title_index is None:
        return None, []
    info: list[Any] = []
    for paragraph in paragraphs[title_index + 1:]:
        role = paragraph_role(paragraph)
        if role == "cover-info":
            info.append(paragraph)
            continue
        if not paragraph.text.strip():
            continue
        break
    return paragraphs[title_index], info


def has_page_break(paragraph: Any) -> bool:
    explicit_break = any(
        element.get(qn("w:type")) == "page"
        for element in paragraph._p.iter(qn("w:br"))
    )
    if explicit_break:
        return True
    ppr = paragraph._p.pPr
    sect_pr = ppr.find(qn("w:sectPr")) if ppr is not None else None
    section_type = sect_pr.find(qn("w:type")) if sect_pr is not None else None
    if sect_pr is None:
        return False
    # OOXML 省略 w:type 时，节起始类型默认是 nextPage。
    return section_type is None or section_type.get(qn("w:val")) in {
        "nextPage", "oddPage", "evenPage",
    }


def cover_has_page_break(document: Any, title: Any, info: list[Any]) -> bool:
    """接受封面信息段或其后的空段落承载分页/分节符。"""
    anchor = info[-1] if info else title
    paragraphs = document.paragraphs
    try:
        anchor_index = next(
            index for index, paragraph in enumerate(paragraphs)
            if paragraph._p is anchor._p
        )
    except StopIteration:
        return has_page_break(anchor)
    for paragraph in paragraphs[anchor_index:]:
        if has_page_break(paragraph):
            return True
        if paragraph is not anchor and paragraph.text.strip():
            break
    return False


def apply_cover_layout(document: Any) -> dict[str, int]:
    title, info = cover_block(document)
    if title is None:
        raise ValueError("未找到非空 Title/标题样式段落，无法生成封面")
    anchor = info[-1] if info else title
    inserted = 0
    if not cover_has_page_break(document, title, info):
        anchor.add_run().add_break(WD_BREAK.PAGE)
        inserted = 1
    return {
        "cover_titles_formatted": 1,
        "cover_info_paragraphs_formatted": len(info),
        "cover_page_breaks_added": inserted,
    }


def apply_paragraph(paragraph: Any, profile: dict[str, Any]) -> None:
    level = heading_level(paragraph)
    if level:
        before, after = heading_spacing(profile, level)
        paragraph.paragraph_format.left_indent = Pt(0)
        paragraph.paragraph_format.first_line_indent = Pt(0)
        paragraph.paragraph_format.space_before = Pt(before)
        paragraph.paragraph_format.space_after = Pt(after)
        paragraph.paragraph_format.line_spacing = float(profile["line_spacing"])
        paragraph.paragraph_format.keep_with_next = True
        font_name = str(profile["heading_font"])
        size = float(profile["heading_sizes_pt"].get(str(level), profile["body_size_pt"]))
        for run in paragraph.runs:
            set_run_font(run, font_name, size, True)
            set_run_color(run)
        return
    role = paragraph_role(paragraph)
    if role == "title":
        remove_paragraph_borders(paragraph._p)
        if paragraph.style is not None:
            remove_paragraph_borders(paragraph.style.element)
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        paragraph.paragraph_format.space_before = Pt(float(profile["title_space_before_pt"]))
        paragraph.paragraph_format.space_after = Pt(float(profile["title_space_after_pt"]))
        paragraph.paragraph_format.line_spacing = float(profile["line_spacing"])
        paragraph.paragraph_format.keep_with_next = True
        set_paragraph_keep_lines(paragraph)
        for run in paragraph.runs:
            set_run_font(
                run,
                str(profile["title_font"]),
                float(profile["title_size_pt"]),
                bool(profile["title_bold"]),
            )
            set_run_color(run)
        return
    if role == "toc-title":
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        paragraph.paragraph_format.space_before = Pt(8)
        paragraph.paragraph_format.space_after = Pt(8)
        paragraph.paragraph_format.line_spacing = float(profile["line_spacing"])
        paragraph.paragraph_format.keep_with_next = True
        set_paragraph_keep_lines(paragraph)
        for run in paragraph.runs:
            set_run_font(run, str(profile["heading_font"]), 16.0, True)
            set_run_color(run)
        return
    if role == "cover-info":
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        paragraph.paragraph_format.first_line_indent = Pt(0)
        paragraph.paragraph_format.space_before = Pt(float(profile["cover_info_space_before_pt"]))
        paragraph.paragraph_format.space_after = Pt(float(profile["cover_info_space_after_pt"]))
        paragraph.paragraph_format.line_spacing = float(profile["line_spacing"])
        set_paragraph_keep_lines(paragraph)
        for run in paragraph.runs:
            set_run_font(
                run,
                str(profile["cover_info_font"]),
                float(profile["cover_info_size_pt"]),
                False,
            )
            set_run_color(run)
        return
    if role == "caption":
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        paragraph.paragraph_format.first_line_indent = Pt(0)
        paragraph.paragraph_format.space_before = Pt(float(profile["caption_space_before_pt"]))
        paragraph.paragraph_format.space_after = Pt(float(profile["caption_space_after_pt"]))
        paragraph.paragraph_format.line_spacing = 1.0
        paragraph.paragraph_format.keep_with_next = True
        set_paragraph_keep_lines(paragraph)
        for run in paragraph.runs:
            set_run_font(
                run,
                str(profile["caption_font"]),
                float(profile["caption_size_pt"]),
                False,
            )
            set_run_color(run)
        return
    set_paragraph_format(paragraph, profile)
    apply_body_alignment(paragraph, profile)
    set_paragraph_keep_lines(paragraph, False)
    for run in paragraph.runs:
        set_run_font(run, str(profile["body_font"]), float(profile["body_size_pt"]))


def set_table_borders(table: Any, width_pt: float, prevent_row_split: bool) -> None:
    tbl_pr = table._tbl.tblPr
    borders = tbl_pr.find(qn("w:tblBorders"))
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        tbl_pr.append(borders)
    size_eighth_points = str(max(2, round(width_pt * 8)))
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        tag = qn(f"w:{edge}")
        element = borders.find(tag)
        if element is None:
            element = OxmlElement(f"w:{edge}")
            borders.append(element)
        element.set(qn("w:val"), "single")
        element.set(qn("w:sz"), size_eighth_points)
        element.set(qn("w:space"), "0")
        element.set(qn("w:color"), "000000")
    layout = tbl_pr.find(qn("w:tblLayout"))
    if layout is None:
        layout = OxmlElement("w:tblLayout")
        tbl_pr.append(layout)
    layout.set(qn("w:type"), "autofit")
    width = tbl_pr.find(qn("w:tblW"))
    if width is None:
        width = OxmlElement("w:tblW")
        tbl_pr.append(width)
    width.set(qn("w:type"), "pct")
    width.set(qn("w:w"), "5000")
    table.autofit = True
    if prevent_row_split:
        for row in table.rows:
            tr_pr = row._tr.get_or_add_trPr()
            cant_split = tr_pr.find(qn("w:cantSplit"))
            if cant_split is None:
                tr_pr.append(OxmlElement("w:cantSplit"))


def set_margins(document: Any, profile: dict[str, Any]) -> None:
    for section in document.sections:
        section.top_margin = Inches(float(profile["margin_top_in"]))
        section.bottom_margin = Inches(float(profile["margin_bottom_in"]))
        section.left_margin = Inches(float(profile["margin_left_in"]))
        section.right_margin = Inches(float(profile["margin_right_in"]))


def add_page_field(paragraph: Any) -> None:
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = paragraph.add_run()
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instruction = OxmlElement("w:instrText")
    instruction.set(qn("xml:space"), "preserve")
    instruction.text = " PAGE "
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    text = OxmlElement("w:t")
    text.text = "1"
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    for element in (begin, instruction, separate, text, end):
        run._r.append(element)


def has_page_field(part: Any) -> bool:
    xml = part._element.xml
    return "PAGE" in xml and "instrText" in xml


def ensure_page_numbers(document: Any, profile: dict[str, Any]) -> int:
    changed = 0
    for section in document.sections:
        footer = section.footer
        if has_page_field(footer):
            continue
        paragraph = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
        add_page_field(paragraph)
        for run in paragraph.runs:
            set_run_font(run, str(profile["body_font"]), float(profile["body_size_pt"]))
        changed += 1
    return changed


def apply_standard(document: Any, profile: dict[str, Any], page_number_mode: str) -> dict[str, int]:
    paragraphs = list(iter_all_paragraphs(document))
    tables = list(iter_all_tables(document))
    for paragraph in paragraphs:
        apply_paragraph(paragraph, profile)
    for table in tables:
        set_table_borders(
            table,
            float(profile["table_border_pt"]),
            bool(profile["prevent_table_row_split"]),
        )
    set_margins(document, profile)
    add_numbers = profile["page_number"] if page_number_mode == "auto" else page_number_mode == "on"
    numbered_sections = ensure_page_numbers(document, profile) if add_numbers else 0
    return {
        "paragraphs_processed": len(paragraphs),
        "tables_processed": len(tables),
        "sections_processed": len(document.sections),
        "page_number_sections_added": numbered_sections,
    }


def effective_font_name(run: Any, paragraph: Any | None = None) -> str | None:
    rpr = run._element.rPr
    if rpr is not None and rpr.rFonts is not None:
        for attr in ("eastAsia", "ascii", "hAnsi"):
            value = rpr.rFonts.get(qn(f"w:{attr}"))
            if value:
                return value
    if run.font.name:
        return run.font.name
    style = paragraph.style if paragraph is not None else None
    while style is not None:
        style_rpr = style.element.rPr
        if style_rpr is not None and style_rpr.rFonts is not None:
            for attr in ("eastAsia", "ascii", "hAnsi"):
                value = style_rpr.rFonts.get(qn(f"w:{attr}"))
                if value:
                    return value
        if style.font.name:
            return style.font.name
        style = style.base_style
    return None


def effective_font_size(run: Any, paragraph: Any) -> float | None:
    direct = points(run.font.size)
    if direct is not None:
        return direct
    style = paragraph.style
    while style is not None:
        size = points(style.font.size)
        if size is not None:
            return size
        style = style.base_style
    return None


def effective_paragraph_points(paragraph: Any, attribute: str) -> float | None:
    direct = getattr(paragraph.paragraph_format, attribute)
    if direct is not None:
        return points(direct)
    style = paragraph.style
    while style is not None:
        value = points(getattr(style.paragraph_format, attribute))
        if value is not None:
            return value
        style = style.base_style
    return 0.0


def effective_line_spacing(paragraph: Any) -> float | None:
    direct = paragraph.paragraph_format.line_spacing
    style = paragraph.style
    while direct is None and style is not None:
        direct = style.paragraph_format.line_spacing
        style = style.base_style
    return float(direct) if isinstance(direct, (int, float)) else None


def points(value: Any) -> float | None:
    return round(float(value.pt), 2) if value is not None else None


def near(actual: float | None, expected: float, tolerance: float = 0.02) -> bool:
    return actual is not None and abs(actual - expected) <= tolerance


def inspect_heading_system(
    document: Any,
    profile: dict[str, Any],
    required_levels: int,
    required_toc_levels: int,
) -> tuple[dict[str, int], list[dict[str, Any]]]:
    counts: Counter[str] = Counter()
    violations: list[dict[str, Any]] = []
    previous_level = 0

    for index, paragraph in enumerate(document.paragraphs):
        level = heading_level(paragraph)
        if not level:
            continue
        style_name = paragraph.style.name if paragraph.style is not None else ""
        counts[style_name] += 1
        if required_levels and level <= required_levels and style_name != f"H{level}":
            violations.append(
                {
                    "kind": "legacy_heading_style",
                    "paragraph": index,
                    "actual": style_name,
                    "expected": f"H{level}",
                    "text": paragraph.text[:80],
                }
            )
        if required_levels and level <= required_levels:
            for attribute, kind in (
                ("left_indent", "heading_paragraph_left_indent"),
                ("first_line_indent", "heading_paragraph_first_line_indent"),
            ):
                actual = effective_paragraph_points(paragraph, attribute)
                if not near(actual, 0.0):
                    violations.append(
                        {
                            "kind": kind,
                            "paragraph": index,
                            "actual": actual,
                            "expected": 0.0,
                            "text": paragraph.text[:80],
                        }
                    )
        if previous_level and level > previous_level + 1:
            violations.append(
                {
                    "kind": "heading_level_jump",
                    "paragraph": index,
                    "previous_level": previous_level,
                    "actual_level": level,
                    "text": paragraph.text[:80],
                }
            )
        previous_level = level

    for level in range(1, required_levels + 1):
        name = f"H{level}"
        if name not in document.styles:
            violations.append({"kind": "heading_style_missing", "style": name})
            continue
        style = document.styles[name]
        ppr = style.element.pPr
        outline = ppr.find(qn("w:outlineLvl")) if ppr is not None else None
        outline_level = outline.get(qn("w:val")) if outline is not None else None
        if outline_level != str(level - 1):
            violations.append({"kind": "heading_outline_level", "style": name})
        expected_before, expected_after = heading_spacing(profile, level)
        for attribute, kind, expected in (
            ("left_indent", "heading_left_indent", 0.0),
            ("first_line_indent", "heading_first_line_indent", 0.0),
            ("space_before", "heading_space_before", expected_before),
            ("space_after", "heading_space_after", expected_after),
        ):
            actual = None
            inherited_style = style
            while inherited_style is not None and actual is None:
                actual = points(getattr(inherited_style.paragraph_format, attribute))
                inherited_style = inherited_style.base_style
            if actual is None:
                actual = 0.0
            if not near(actual, expected):
                violations.append(
                    {"kind": kind, "style": name, "actual": actual, "expected": expected}
                )

    if required_levels:
        numbering = document.part.numbering_part.element
        matching_definition = False
        for abstract in numbering.findall(qn("w:abstractNum")):
            level_nodes = {
                int(node.get(qn("w:ilvl"))): node
                for node in abstract.findall(qn("w:lvl"))
                if node.get(qn("w:ilvl")) is not None
            }
            matches = True
            for level in range(1, required_levels + 1):
                node = level_nodes.get(level - 1)
                pstyle = node.find(qn("w:pStyle")) if node is not None else None
                level_text = node.find(qn("w:lvlText")) if node is not None else None
                ppr = node.find(qn("w:pPr")) if node is not None else None
                indent = ppr.find(qn("w:ind")) if ppr is not None else None
                expected_text = ".".join(f"%{index}" for index in range(1, level + 1))
                if (
                    pstyle is None
                    or pstyle.get(qn("w:val")) != f"H{level}"
                    or level_text is None
                    or level_text.get(qn("w:val")) != expected_text
                    or indent is None
                    or indent.get(qn("w:left")) not in {None, "0"}
                    or indent.get(qn("w:hanging")) not in {None, "0"}
                ):
                    matches = False
                    break
            if matches:
                matching_definition = True
                break
        if not matching_definition:
            violations.append(
                {
                    "kind": "heading_multilevel_definition_missing",
                    "required_levels": required_levels,
                }
            )

    if required_toc_levels:
        instructions = " ".join(
            (element.text or "") for element in document._element.xpath(".//w:instrText")
        )
        if "TOC " not in instructions:
            violations.append({"kind": "toc_field_missing"})
        else:
            for level in range(1, required_toc_levels + 1):
                if f"H{level},{level}" not in instructions:
                    violations.append({"kind": "toc_style_mapping_missing", "style": f"H{level}"})
        if not has_builtin_toc_container(document):
            violations.append({"kind": "toc_not_builtin_automatic_table"})

    return dict(counts), violations


def inspect_document(
    document: Any,
    profile: dict[str, Any],
    required_heading_levels: int = 0,
    required_toc_levels: int = 0,
    require_cover_layout: bool = False,
) -> dict[str, Any]:
    paragraphs = list(iter_all_paragraphs(document))
    tables = list(iter_all_tables(document))
    fonts: Counter[str] = Counter()
    sizes: Counter[str] = Counter()
    violations: list[dict[str, Any]] = []
    nonempty_count = 0

    for index, paragraph in enumerate(paragraphs):
        if paragraph.text.strip():
            nonempty_count += 1
        level = heading_level(paragraph)
        role = paragraph_role(paragraph)
        style_name = paragraph.style.name if paragraph.style is not None else ""
        toc_level = toc_style_level(paragraph)
        if level:
            expected_font = str(profile["heading_font"])
            expected_size = float(
                profile["heading_sizes_pt"].get(str(level), profile["body_size_pt"])
            )
            expected_before, expected_after = heading_spacing(profile, level)
        elif role == "title":
            expected_font = str(profile["title_font"])
            expected_size = float(profile["title_size_pt"])
            expected_before = float(profile["title_space_before_pt"])
            expected_after = float(profile["title_space_after_pt"])
        elif role == "toc-title":
            expected_font = str(profile["heading_font"])
            expected_size, expected_before, expected_after = 16.0, 8.0, 8.0
        elif role == "cover-info":
            expected_font = str(profile["cover_info_font"])
            expected_size = float(profile["cover_info_size_pt"])
            expected_before = float(profile["cover_info_space_before_pt"])
            expected_after = float(profile["cover_info_space_after_pt"])
        elif role == "caption":
            expected_font = str(profile["caption_font"])
            expected_size = float(profile["caption_size_pt"])
            expected_before = float(profile["caption_space_before_pt"])
            expected_after = float(profile["caption_space_after_pt"])
        elif toc_level:
            expected_font = str(profile["body_font"])
            expected_size = float(profile["body_size_pt"])
            expected_before = 2.0 if toc_level == 1 else 0.0
            expected_after = 0.0
        else:
            expected_font = str(profile["body_font"])
            expected_size = float(profile["body_size_pt"])
            expected_before = float(profile["space_before_pt"])
            expected_after = float(profile["space_after_pt"])
        skip_spacing_validation = bool(toc_level)
        if paragraph.text.strip() and not skip_spacing_validation:
            if not near(effective_paragraph_points(paragraph, "space_before"), expected_before):
                violations.append({"kind": "space_before", "paragraph": index, "text": paragraph.text[:80]})
            if not near(effective_paragraph_points(paragraph, "space_after"), expected_after):
                violations.append({"kind": "space_after", "paragraph": index, "text": paragraph.text[:80]})
            spacing = effective_line_spacing(paragraph)
            expected_line_spacing = 1.0 if role == "caption" else float(profile["line_spacing"])
            if not near(spacing, expected_line_spacing):
                violations.append({"kind": "line_spacing", "paragraph": index, "text": paragraph.text[:80]})
            if role in {"title", "cover-info", "caption"} and paragraph.alignment != WD_ALIGN_PARAGRAPH.CENTER:
                violations.append(
                    {"kind": f"{role}_alignment", "paragraph": index, "expected": "center"}
                )
            if (
                role == "body"
                and style_name in BODY_STYLE_NAMES
                and paragraph._p.getparent().tag == qn("w:body")
            ):
                expected_indent = float(profile["body_size_pt"]) * float(
                    profile["body_first_line_indent_chars"]
                )
                actual_indent = effective_paragraph_points(paragraph, "first_line_indent")
                if not near(actual_indent, expected_indent):
                    violations.append(
                        {
                            "kind": "body_first_line_indent",
                            "paragraph": index,
                            "actual": actual_indent,
                            "expected": expected_indent,
                            "text": paragraph.text[:80],
                        }
                    )
                if (
                    profile["body_alignment"] == "justify"
                    and paragraph.alignment != WD_ALIGN_PARAGRAPH.JUSTIFY
                ):
                    violations.append(
                        {"kind": "body_alignment", "paragraph": index, "expected": "justify"}
                    )
        for run in paragraph.runs:
            if not run.text:
                continue
            font = effective_font_name(run, paragraph)
            size = effective_font_size(run, paragraph)
            fonts[str(font or "(继承/未显式设置)")] += len(run.text)
            sizes[str(size if size is not None else "(继承/未显式设置)")] += len(run.text)
            if font != expected_font:
                violations.append({"kind": "font", "paragraph": index, "actual": font, "expected": expected_font, "text": run.text[:40]})
            if not near(size, expected_size):
                violations.append({"kind": "font_size", "paragraph": index, "actual": size, "expected": expected_size, "text": run.text[:40]})

    for index, section in enumerate(document.sections):
        margin_values = {
            "margin_top": (section.top_margin.inches if section.top_margin else None, float(profile["margin_top_in"])),
            "margin_bottom": (section.bottom_margin.inches if section.bottom_margin else None, float(profile["margin_bottom_in"])),
            "margin_left": (section.left_margin.inches if section.left_margin else None, float(profile["margin_left_in"])),
            "margin_right": (section.right_margin.inches if section.right_margin else None, float(profile["margin_right_in"])),
        }
        for kind, (actual, expected) in margin_values.items():
            if not near(actual, expected):
                violations.append({"kind": kind, "section": index, "actual": actual, "expected": expected})
        if profile["page_number"] and not has_page_field(section.footer):
            violations.append({"kind": "page_number_missing", "section": index})

    expected_border_size = str(max(2, round(float(profile["table_border_pt"]) * 8)))
    for index, table in enumerate(tables):
        tbl_pr = table._tbl.tblPr
        borders = tbl_pr.find(qn("w:tblBorders"))
        border_ok = borders is not None
        if border_ok:
            for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
                element = borders.find(qn(f"w:{edge}"))
                if (
                    element is None
                    or element.get(qn("w:val")) != "single"
                    or element.get(qn("w:sz")) != expected_border_size
                    or element.get(qn("w:color")) != "000000"
                ):
                    border_ok = False
                    break
        if not border_ok:
            violations.append({"kind": "table_border", "table": index})
        layout = tbl_pr.find(qn("w:tblLayout"))
        if layout is None or layout.get(qn("w:type")) != "autofit":
            violations.append({"kind": "table_layout", "table": index})
        width = tbl_pr.find(qn("w:tblW"))
        if width is None or width.get(qn("w:type")) != "pct" or width.get(qn("w:w")) != "5000":
            violations.append({"kind": "table_width", "table": index})
        if profile["prevent_table_row_split"]:
            for row_index, row in enumerate(table.rows):
                tr_pr = row._tr.trPr
                if tr_pr is None or tr_pr.find(qn("w:cantSplit")) is None:
                    violations.append(
                        {"kind": "table_row_split", "table": index, "row": row_index}
                    )

    heading_counts, heading_violations = inspect_heading_system(
        document,
        profile,
        required_heading_levels,
        required_toc_levels,
    )
    violations.extend(heading_violations)
    title, cover_info = cover_block(document)
    if require_cover_layout:
        if title is None:
            violations.append({"kind": "cover_title_missing"})
        else:
            if title.alignment != WD_ALIGN_PARAGRAPH.CENTER:
                violations.append({"kind": "cover_title_alignment", "expected": "center"})
            if len(cover_info) < 3:
                violations.append(
                    {
                        "kind": "cover_info_incomplete",
                        "actual": len(cover_info),
                        "expected_minimum": 3,
                    }
                )
            if not cover_has_page_break(document, title, cover_info):
                violations.append({"kind": "cover_page_break_missing"})
    comments_present = "comments.xml" in {part.partname.split("/")[-1] for part in document.part.package.parts}
    revisions_present = any(
        document._element.xpath(f".//w:{tag}")
        for tag in ("ins", "del", "moveFrom", "moveTo")
    )
    kind_counts = Counter(item["kind"] for item in violations)
    return {
        "summary": {
            "paragraphs": len(paragraphs),
            "nonempty_paragraphs": nonempty_count,
            "tables": len(tables),
            "sections": len(document.sections),
            "styles": len(document.styles),
            "violations": len(violations),
        },
        "observed": {
            "fonts_by_character_count": dict(fonts.most_common()),
            "sizes_by_character_count": dict(sizes.most_common()),
            "heading_style_counts": heading_counts,
            "cover_title_present": title is not None,
            "cover_info_paragraphs": len(cover_info),
            "comments_present": comments_present,
            "revisions_present": revisions_present,
        },
        "violation_counts": dict(kind_counts),
        "violations": violations,
        "manual_review": [
            "渲染并检查封面标题、单位/编写人/日期的位置与留白",
            "检查分页、孤行、图片、文本框、公式和复杂表格",
            "更新并核对自动目录域",
            "确认页眉页脚和多级编号符合具体项目要求",
        ],
    }


def write_reports(report: dict[str, Any], json_path: Path | None, md_path: Path | None) -> None:
    if json_path:
        json_path.parent.mkdir(parents=True, exist_ok=True)
        json_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
        LOGGER.info("JSON 报告: %s", json_path)
    if md_path:
        md_path.parent.mkdir(parents=True, exist_ok=True)
        summary = report["inspection"]["summary"]
        lines = [
            "# Word 格式检查报告",
            "",
            f"- 操作：{report['operation']}",
            f"- 预设：{report['preset']}",
            f"- 文件：{report['file']}",
            f"- 段落：{summary['paragraphs']}",
            f"- 表格：{summary['tables']}",
            f"- 分节：{summary['sections']}",
            f"- 格式偏差：{summary['violations']}",
            f"- 验证结果：{'通过' if report['passed'] else '未通过'}",
            "",
            "## 偏差分类",
            "",
        ]
        counts = report["inspection"]["violation_counts"]
        lines.extend([f"- {key}: {value}" for key, value in counts.items()] or ["- 无"])
        lines.extend(["", "## 待人工复核", ""])
        lines.extend(f"- {item}" for item in report["inspection"]["manual_review"])
        md_path.write_text("\n".join(lines) + "\n", encoding="utf-8")
        LOGGER.info("Markdown 报告: %s", md_path)


def build_report(operation: str, preset: str, path: Path, profile: dict[str, Any], inspection: dict[str, Any], changes: dict[str, int] | None = None) -> dict[str, Any]:
    return {
        "operation": operation,
        "preset": preset,
        "file": str(path.resolve()),
        "profile": profile,
        "passed": inspection["summary"]["violations"] == 0,
        "changes": changes or {},
        "inspection": inspection,
    }


def resolve_output(input_path: Path, output_path: Path | None, in_place: bool, force: bool) -> Path:
    if in_place and output_path:
        raise ValueError("--in-place 与 --output 不能同时使用")
    if not in_place and output_path is None:
        raise ValueError("标准化必须指定 --output；只有明确覆盖时才使用 --in-place")
    target = input_path if in_place else output_path
    assert target is not None
    if not in_place and target.resolve() == input_path.resolve():
        raise ValueError("输出路径不能与输入相同；明确覆盖原件时请使用 --in-place")
    if target.exists() and target.resolve() != input_path.resolve() and not force:
        raise FileExistsError(f"输出已存在，使用 --force 或更换路径: {target}")
    target.parent.mkdir(parents=True, exist_ok=True)
    return target


def run_inspect(args: argparse.Namespace, operation: str = "inspect") -> int:
    input_path = Path(args.input)
    require_docx(input_path)
    profile = load_profile(args.preset, Path(args.config) if args.config else None)
    document = Document(str(input_path))
    inspection = inspect_document(
        document,
        profile,
        args.require_heading_levels,
        args.require_toc_levels,
        args.require_cover_layout,
    )
    report = build_report(operation, args.preset, input_path, profile, inspection)
    write_reports(report, Path(args.report) if args.report else None, Path(args.report_md) if args.report_md else None)
    print(json.dumps(report["inspection"]["summary"], ensure_ascii=False))
    return 0


def run_apply(args: argparse.Namespace) -> int:
    input_path = Path(args.input)
    require_docx(input_path)
    output_path = resolve_output(input_path, Path(args.output) if args.output else None, args.in_place, args.force)
    profile = load_profile(args.preset, Path(args.config) if args.config else None)
    document = Document(str(input_path))
    heading_levels = max(args.heading_levels, args.toc_levels)
    heading_changes: dict[str, int] = {}
    if heading_levels:
        heading_changes = apply_multilevel_headings(
            document,
            heading_levels,
            args.toc_levels,
            profile,
            args.h1_page_break,
        )
    changes = apply_standard(document, profile, args.page_number)
    if args.cover_layout:
        changes.update(apply_cover_layout(document))
    changes.update(heading_changes)
    document.save(str(output_path))
    if args.toc_levels:
        materialize_word_auto_toc(output_path, args.toc_levels)
    verified = Document(str(output_path))
    if args.toc_levels:
        # Word 更新目录时可能重写表格布局等兼容属性；再次应用确定性版式，
        # 同时保留已生成的内置目录内容控件。
        reconcile_changes = apply_standard(verified, profile, args.page_number)
        changes.update(
            {f"post_toc_{key}": value for key, value in reconcile_changes.items()}
        )
        verified.save(str(output_path))
        verified = Document(str(output_path))
    inspection = inspect_document(
        verified,
        profile,
        heading_levels,
        args.toc_levels,
        args.cover_layout,
    )
    report = build_report("apply", args.preset, output_path, profile, inspection, changes)
    write_reports(report, Path(args.report) if args.report else None, Path(args.report_md) if args.report_md else None)
    LOGGER.info("标准化文档: %s", output_path)
    print(json.dumps({"output": str(output_path), "passed": report["passed"], **changes}, ensure_ascii=False))
    return 0 if report["passed"] else 2


def run_validate(args: argparse.Namespace) -> int:
    input_path = Path(args.input)
    require_docx(input_path)
    profile = load_profile(args.preset, Path(args.config) if args.config else None)
    document = Document(str(input_path))
    inspection = inspect_document(
        document,
        profile,
        args.require_heading_levels,
        args.require_toc_levels,
        args.require_cover_layout,
    )
    report = build_report("validate", args.preset, input_path, profile, inspection)
    write_reports(report, Path(args.report) if args.report else None, Path(args.report_md) if args.report_md else None)
    print(json.dumps({"passed": report["passed"], **inspection["summary"]}, ensure_ascii=False))
    return 0 if report["passed"] else 1


def add_common_arguments(parser: argparse.ArgumentParser) -> None:
    parser.add_argument("input", help="输入 DOCX")
    parser.add_argument("--preset", choices=sorted(PRESETS), default="enterprise-technical", help="格式预设")
    parser.add_argument("--config", help="UTF-8 JSON 自定义覆盖")
    parser.add_argument("--report", help="JSON 报告路径")
    parser.add_argument("--report-md", help="Markdown 报告路径")
    parser.add_argument(
        "--require-heading-levels",
        type=int,
        choices=range(0, 9),
        default=0,
        metavar="0-8",
        help="验收 H1-HN 样式、编号绑定和层级连续性",
    )
    parser.add_argument(
        "--require-toc-levels",
        type=int,
        choices=range(0, 9),
        default=0,
        metavar="0-8",
        help="验收自动目录包含 H1-HN 映射",
    )
    parser.add_argument(
        "--require-cover-layout",
        action="store_true",
        help="验收封面标题、至少三项封面信息及封面分页",
    )
    parser.add_argument("-v", "--verbose", action="store_true", help="详细日志")


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="检查、标准化并验证 DOCX 格式")
    subparsers = parser.add_subparsers(dest="command", required=True)

    inspect_parser = subparsers.add_parser("inspect", help="只读检查")
    add_common_arguments(inspect_parser)
    inspect_parser.set_defaults(handler=run_inspect)

    apply_parser = subparsers.add_parser("apply", help="执行标准化")
    add_common_arguments(apply_parser)
    apply_parser.add_argument("-o", "--output", help="输出 DOCX")
    apply_parser.add_argument("--in-place", action="store_true", help="原地覆盖；必须由用户明确授权")
    apply_parser.add_argument("--force", action="store_true", help="覆盖已存在的输出文件")
    apply_parser.add_argument("--page-number", choices=("auto", "on", "keep"), default="auto", help="页码策略")
    apply_parser.add_argument(
        "--heading-levels",
        type=int,
        choices=range(0, 9),
        default=0,
        metavar="0-8",
        help="创建 H1-HN 样式并绑定多级自动编号；0 表示不处理",
    )
    apply_parser.add_argument(
        "--toc-levels",
        type=int,
        choices=range(0, 9),
        default=0,
        metavar="0-8",
        help="插入包含 H1-HN 的自动目录；0 表示不插入",
    )
    apply_parser.add_argument(
        "--h1-page-break",
        action="store_true",
        help="让 H1 一级标题从新页开始",
    )
    apply_parser.add_argument(
        "--cover-layout",
        action="store_true",
        help="格式化 Title/Author/Date/封面信息样式并在封面块后分页",
    )
    apply_parser.set_defaults(handler=run_apply)

    validate_parser = subparsers.add_parser("validate", help="验证格式")
    add_common_arguments(validate_parser)
    validate_parser.set_defaults(handler=run_validate)

    list_parser = subparsers.add_parser("list-presets", help="列出预设")
    list_parser.add_argument("-v", "--verbose", action="store_true", help="详细日志")
    list_parser.set_defaults(handler=lambda _args: print(json.dumps(PRESETS, ensure_ascii=False, indent=2)) or 0)
    return parser


def main() -> int:
    parser = build_parser()
    args = parser.parse_args()
    configure_logging(getattr(args, "verbose", False))
    try:
        return int(args.handler(args))
    except (OSError, ValueError, KeyError, json.JSONDecodeError) as exc:
        LOGGER.error("%s", exc)
        return 3
    except Exception as exc:  # Defensive boundary for corrupt/unsupported DOCX packages.
        LOGGER.exception("处理失败: %s", exc)
        return 4


if __name__ == "__main__":
    sys.exit(main())
