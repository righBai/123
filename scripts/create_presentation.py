from __future__ import annotations

import argparse
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

FONT_NAME = "Microsoft YaHei"
ACCENT_COLOR = RGBColor(34, 102, 141)


def _format_paragraph(paragraph, bold=False):
    paragraph.font.name = FONT_NAME
    paragraph.font.size = Pt(20)
    paragraph.font.bold = bold
    paragraph.font.color.rgb = ACCENT_COLOR


def add_title_slide(prs: Presentation, title: str, subtitle: str) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    slide.shapes.title.text = title
    slide.placeholders[1].text = subtitle

    for shape in slide.shapes:
        if not hasattr(shape, "text_frame"):
            continue
        for paragraph in shape.text_frame.paragraphs:
            _format_paragraph(paragraph, bold=shape.placeholder_format.idx == 0)


def add_bullet_slide(
    prs: Presentation, title: str, bullet_items: list[tuple[str, int] | str]
) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    slide.shapes.title.text = title

    text_frame = slide.shapes.placeholders[1].text_frame
    text_frame.clear()

    for idx, item in enumerate(bullet_items):
        if isinstance(item, tuple):
            text, level = item
        else:
            text, level = item, 0

        paragraph = text_frame.paragraphs[0] if idx == 0 else text_frame.add_paragraph()
        paragraph.text = text
        paragraph.level = level
        _format_paragraph(paragraph)


def add_table_slide(
    prs: Presentation,
    title: str,
    headers: list[str],
    rows: list[list[str]],
) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[5])
    slide.shapes.title.text = title

    rows_count = len(rows) + 1
    cols_count = len(headers)
    table_shape = slide.shapes.add_table(
        rows_count,
        cols_count,
        left=Inches(0.6),
        top=Inches(1.6),
        width=Inches(8.8),
        height=Inches(3.0),
    )
    table = table_shape.table

    for col, header in enumerate(headers):
        cell = table.cell(0, col)
        cell.text = header
        paragraph = cell.text_frame.paragraphs[0]
        paragraph.font.name = FONT_NAME
        paragraph.font.size = Pt(18)
        paragraph.font.bold = True
        paragraph.font.color.rgb = RGBColor(255, 255, 255)
        cell.fill.solid()
        cell.fill.fore_color.rgb = ACCENT_COLOR
        cell.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE

    for row_idx, row in enumerate(rows, start=1):
        for col_idx, value in enumerate(row):
            cell = table.cell(row_idx, col_idx)
            cell.text = value
            text_frame = cell.text_frame
            text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
            paragraph = text_frame.paragraphs[0]
            _format_paragraph(paragraph)
            paragraph.font.size = Pt(16)


def build_presentation(output: Path) -> None:
    prs = Presentation()

    add_title_slide(prs, "智能化业务升级方案", "AI赋能 · 数据驱动 · 高效增长")

    add_bullet_slide(
        prs,
        "项目愿景与目标",
        [
            "构建端到端的智能业务中台，支撑全年 KPI", 
            "通过自动化流程将人工投入减少 30%",
            "建立可复用的数据资产与决策体系",
        ],
    )

    add_bullet_slide(
        prs,
        "核心功能模块",
        [
            "智能洞察：实时监控业务健康度，生成预警与洞察",
            "流程自动化：标准任务自动指派，沉淀最佳实践",
            "客户体验：AI 助手 7x24 小时响应，提高满意度",
            ("治理与安全：统一权限、审计与合规策略", 0),
        ],
    )

    add_table_slide(
        prs,
        "实施计划（12 周）",
        ["阶段", "时间", "关键成果"],
        [
            ["调研与对齐", "第 1-2 周", "业务流程盘点、指标闭环定义"],
            ["方案设计", "第 3-4 周", "技术架构与数据模型评审"],
            ["核心开发", "第 5-8 周", "功能迭代、自动化测试"],
            ["试点与优化", "第 9-10 周", "试点验证、体验打磨"],
            ["全面上线", "第 11-12 周", "培训推广、SOP 建立"],
        ],
    )

    add_bullet_slide(
        prs,
        "成功衡量指标",
        [
            "运营效率：关键流程平均耗时下降 35%",
            "业务增长：重点产品周转率提升 20%",
            "客户体验：NPS 提升 ≥ 10 分",
            "团队协作：跨部门需求交付周期缩短 40%",
        ],
    )

    add_bullet_slide(
        prs,
        "资源与分工",
        [
            "产品负责人：业务需求澄清与节奏管理",
            "技术团队：数据、算法、平台三大小组协作",
            "运营团队：试点选择、反馈收集与推广",
            "治理小组：安全合规、质量与风险控制",
        ],
    )

    add_bullet_slide(
        prs,
        "下一步行动",
        [
            "锁定首批试点业务场景，完成价值评估",
            "确认数据接入清单与权限策略",
            "组建作战团队，排定 12 周冲刺计划",
            "准备高层汇报材料，争取资源与预算",
        ],
    )

    output.parent.mkdir(parents=True, exist_ok=True)
    prs.save(output)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Generate AI solution PPT")
    parser.add_argument(
        "-o",
        "--output",
        type=Path,
        default=Path("deliverables/AI_智能化业务升级方案.pptx"),
        help="Where to save the generated presentation",
    )
    args = parser.parse_args()
    build_presentation(args.output)
