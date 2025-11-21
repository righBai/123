#!/usr/bin/env python3
"""Utility script for generating PowerPoint presentations from a JSON spec."""
from __future__ import annotations

import argparse
import copy
import json
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional

from pptx import Presentation
from pptx.enum.shapes import PP_PLACEHOLDER


DEFAULT_CONFIG: Dict[str, Any] = {
    "title": "生成式 AI 项目汇报",
    "subtitle": "2024 Q4 规划",
    "author": "Solutions Team",
    "slides": [
        {
            "layout": "title_slide",
        },
        {
            "layout": "section_header",
            "title": "项目背景与目标",
            "subtitle": "为什么需要现在推进 AI 战略",
        },
        {
            "layout": "title_and_content",
            "title": "团队面临的痛点",
            "bullets": [
                "业务线对 AI 能力的期望差异较大，缺乏统一规划",
                "数据资产分散，模型难以快速上线",
                "缺少标准化落地路径，导致试点项目耗时",
            ],
        },
        {
            "layout": "title_and_content",
            "title": "解决方案蓝图",
            "bullets": [
                "搭建统一的 Prompt & 模型服务，支撑多团队调用",
                "构建高价值的先导场景：智能客服、销售助理、知识检索",
                "建立评测闭环，持续监控成本、质量与安全",
            ],
        },
        {
            "layout": "two_content",
            "title": "阶段性计划",
            "left_title": "近 30 天",
            "left_bullets": [
                "完成数据分层梳理",
                "确定首批可交付场景",
                "组建跨团队工作小组",
            ],
            "right_title": "60-90 天",
            "right_bullets": [
                "上线统一模型服务",
                "完成 2 个业务场景闭环",
                "建立安全审计与回溯机制",
            ],
        },
        {
            "layout": "quote",
            "title": "客户反馈",
            "quote": "有了语义检索与自动摘要，我们的团队查找资料的时间缩短了 70%",
            "attribution": "Beta 客户 · 运营总监",
        },
        {
            "layout": "title_and_content",
            "title": "Call To Action",
            "bullets": [
                "锁定试点团队并完成需求文档",
                "确认预算与基础设施依赖",
                "下周例会上同步进度，共享风险",
            ],
        },
    ],
}


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Generate a PowerPoint deck from a structured JSON configuration."
    )
    parser.add_argument(
        "--config",
        type=Path,
        help="Path to a JSON file that describes the presentation (slides, bullets, etc.)",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=Path("output/generated_presentation.pptx"),
        help="Where to save the generated .pptx file (default: output/generated_presentation.pptx)",
    )
    parser.add_argument("--title", help="Override the deck title", default=None)
    parser.add_argument("--subtitle", help="Override the deck subtitle", default=None)
    parser.add_argument("--author", help="Override the author/owner info", default=None)
    return parser.parse_args()


def load_config(config_path: Optional[Path]) -> Dict[str, Any]:
    if config_path is None:
        return copy.deepcopy(DEFAULT_CONFIG)
    if not config_path.exists():
        raise FileNotFoundError(f"Config file not found: {config_path}")
    with config_path.open("r", encoding="utf-8") as fp:
        data = json.load(fp)
    if "slides" not in data:
        raise ValueError("Config JSON must contain a 'slides' field")
    return data


def apply_overrides(config: Dict[str, Any], args: argparse.Namespace) -> None:
    for field in ("title", "subtitle", "author"):
        value = getattr(args, field)
        if value:
            config[field] = value


def build_presentation(config: Dict[str, Any], output_path: Path) -> Path:
    slides = config.get("slides")
    if not isinstance(slides, list) or not slides:
        raise ValueError("Configuration must include at least one slide")

    presentation = Presentation()
    context = {
        "title": config.get("title", ""),
        "subtitle": config.get("subtitle", ""),
        "author": config.get("author", ""),
    }

    for slide_data in slides:
        layout_name = slide_data.get("layout", "title_and_content")
        builder = SLIDE_BUILDERS.get(layout_name)
        if builder is None:
            available = ", ".join(sorted(SLIDE_BUILDERS))
            raise ValueError(
                f"Unknown layout '{layout_name}'. Available layouts: {available}"
            )
        builder(presentation, slide_data, context)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    presentation.save(output_path)
    return output_path


def _get_placeholder(slide, placeholder_type: PP_PLACEHOLDER, occurrence: int = 0):
    matches = [
        shape
        for shape in slide.placeholders
        if shape.placeholder_format.type == placeholder_type
    ]
    if len(matches) <= occurrence:
        return None
    return matches[occurrence]


def _set_title(slide, title: Optional[str]) -> None:
    if not title:
        return
    title_shape = slide.shapes.title
    if title_shape is not None:
        title_shape.text = title


def _set_subtitle(slide, subtitle: Optional[str]) -> None:
    if not subtitle:
        return
    placeholder = _get_placeholder(slide, PP_PLACEHOLDER.SUBTITLE)
    if placeholder is not None:
        placeholder.text = subtitle


def _fill_text_frame(text_frame, lines: Iterable[str]) -> None:
    clean_lines = [line for line in lines if line]
    if not clean_lines:
        return
    text_frame.clear()
    for idx, line in enumerate(clean_lines):
        paragraph = text_frame.paragraphs[0] if idx == 0 else text_frame.add_paragraph()
        paragraph.text = line
        paragraph.level = 0


def _fill_two_column_placeholder(placeholder, title: Optional[str], bullets: Any) -> None:
    bullet_items: List[str] = []
    if isinstance(bullets, list):
        bullet_items = [item for item in bullets if item]

    text_frame = placeholder.text_frame
    text_frame.clear()
    first_paragraph = text_frame.paragraphs[0]

    if title:
        first_paragraph.text = title
        first_paragraph.level = 0
    elif bullet_items:
        first_paragraph.text = bullet_items[0]
        first_paragraph.level = 0
        bullet_items = bullet_items[1:]
    else:
        first_paragraph.text = ""

    bullet_level = 1 if title else 0
    for bullet in bullet_items:
        paragraph = text_frame.add_paragraph()
        paragraph.text = bullet
        paragraph.level = bullet_level


def add_title_slide(presentation: Presentation, slide_data: Dict[str, Any], context):
    slide = presentation.slides.add_slide(presentation.slide_layouts[0])
    title_text = slide_data.get("title") or context.get("title") or "新主题"
    _set_title(slide, title_text)

    subtitle = slide_data.get("subtitle")
    if not subtitle:
        subtitle_parts: List[str] = []
        if context.get("subtitle"):
            subtitle_parts.append(context["subtitle"])
        if context.get("author"):
            subtitle_parts.append(context["author"])
        subtitle = "\n".join(subtitle_parts)
    _set_subtitle(slide, subtitle)


def add_section_header(presentation: Presentation, slide_data: Dict[str, Any], context):
    slide = presentation.slides.add_slide(presentation.slide_layouts[2])
    _set_title(slide, slide_data.get("title"))
    _set_subtitle(slide, slide_data.get("subtitle"))


def add_title_and_content(presentation: Presentation, slide_data: Dict[str, Any], context):
    slide = presentation.slides.add_slide(presentation.slide_layouts[1])
    _set_title(slide, slide_data.get("title"))
    body_placeholder = _get_placeholder(slide, PP_PLACEHOLDER.BODY)
    if body_placeholder is None:
        return
    text_frame = body_placeholder.text_frame
    bullets = slide_data.get("bullets")
    if isinstance(bullets, list):
        _fill_text_frame(text_frame, bullets)
    else:
        body_text = slide_data.get("body")
        if body_text:
            text_frame.text = body_text


def add_two_content(presentation: Presentation, slide_data: Dict[str, Any], context):
    slide = presentation.slides.add_slide(presentation.slide_layouts[3])
    _set_title(slide, slide_data.get("title"))

    body_placeholders = [
        placeholder
        for placeholder in slide.placeholders
        if placeholder.placeholder_format.type == PP_PLACEHOLDER.BODY
    ]
    if len(body_placeholders) < 2:
        return

    left_placeholder, right_placeholder = body_placeholders[:2]

    left_title = slide_data.get("left_title")
    right_title = slide_data.get("right_title")
    left_bullets = slide_data.get("left_bullets")
    right_bullets = slide_data.get("right_bullets")

    _fill_two_column_placeholder(left_placeholder, left_title, left_bullets)
    _fill_two_column_placeholder(right_placeholder, right_title, right_bullets)


def add_quote_slide(presentation: Presentation, slide_data: Dict[str, Any], context):
    slide = presentation.slides.add_slide(presentation.slide_layouts[1])
    _set_title(slide, slide_data.get("title"))

    body = slide_data.get("quote") or slide_data.get("body")
    attribution = slide_data.get("attribution")

    body_placeholder = _get_placeholder(slide, PP_PLACEHOLDER.BODY)
    if body_placeholder is None or not body:
        return

    text_frame = body_placeholder.text_frame
    text_frame.clear()
    paragraph = text_frame.paragraphs[0]
    paragraph.text = f"“{body}”"
    paragraph.font.italic = True

    if attribution:
        attribution_paragraph = text_frame.add_paragraph()
        attribution_paragraph.text = f"— {attribution}"
        attribution_paragraph.level = 1


SLIDE_BUILDERS = {
    "title_slide": add_title_slide,
    "section_header": add_section_header,
    "title_and_content": add_title_and_content,
    "two_content": add_two_content,
    "quote": add_quote_slide,
}


def main() -> None:
    args = parse_args()
    config = load_config(args.config)
    apply_overrides(config, args)
    output_path = args.output
    generated_file = build_presentation(config, output_path)
    print(f"✅ Presentation created at {generated_file.resolve()}")


if __name__ == "__main__":
    main()
