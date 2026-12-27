#!/usr/bin/env python3
"""Generate simulated target/source DOCX files for the MVP demo."""
from __future__ import annotations

import argparse
from pathlib import Path
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt
from PIL import Image, ImageDraw


def make_demo_image(path: Path) -> None:
    image = Image.new("RGB", (640, 240), "#e8f3ff")
    draw = ImageDraw.Draw(image)
    draw.rectangle((20, 20, 620, 220), outline="#1f5f99", width=4)
    draw.line((70, 150, 230, 150), fill="#1f5f99", width=5)
    draw.polygon([(230, 150), (210, 138), (210, 162)], fill="#1f5f99")
    draw.line((250, 150, 410, 150), fill="#1f5f99", width=5)
    draw.polygon([(410, 150), (390, 138), (390, 162)], fill="#1f5f99")
    # Use ASCII labels so the synthetic image renders consistently without
    # depending on a Chinese font on the test machine.
    draw.text((70, 70), "Water flow demo", fill="#17324d")
    draw.text((275, 170), "Water section", fill="#17324d")
    image.save(path)


def make_source(path: Path, image_path: Path) -> None:
    doc = Document()
    doc.add_heading("给排水专题（源文件 B）", level=1)
    doc.add_paragraph("[[EIA_SOURCE_START]]")
    doc.add_heading("3.1 用水量", level=2)
    p = doc.add_paragraph("源文件唯一文字：本项目新鲜水用量为 1200 m³/a，回用水量为 300 m³/a。")
    p.runs[0].bold = True
    table = doc.add_table(rows=1, cols=3)
    table.style = "Table Grid"
    for cell, text in zip(table.rows[0].cells, ["类别", "用水量(m³/a)", "来源"]):
        cell.text = text
    for values in [("生产用水", "900", "园区管网"), ("生活用水", "300", "园区管网")]:
        cells = table.add_row().cells
        for cell, text in zip(cells, values):
            cell.text = text
    doc.add_picture(str(image_path), width=Inches(4.8))
    doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph("图 3-1 模拟给排水流程图")
    doc.add_paragraph("[[EIA_SOURCE_END]]")
    doc.add_heading("源文件中不应装配的附录", level=2)
    doc.add_paragraph("这是部分装配测试的排除内容 EXCLUDED_SOURCE_TEXT。")
    doc.save(path)


def make_target(path: Path) -> None:
    doc = Document()
    doc.add_heading("示例环评报告书（目标模板 A）", level=1)
    doc.add_paragraph("目标模板原有文字：项目概况、评价范围和结论均由模板保留。")
    doc.add_heading("3 给排水工程", level=1)
    doc.add_paragraph("[[EIA_INSERT:WATER_SECTION]]")
    doc.add_paragraph("目标模板原有文字：本段之后还有其他专题内容。")
    doc.add_heading("4 大气环境影响分析", level=1)
    bookmarked = doc.add_paragraph()
    bookmarked.add_run("目标模板书签内容 BOOKMARK_KEEP。")
    # Simulate an existing template bookmark. The assembler must preserve it
    # and must not create new bookmarks while importing source content.
    run = bookmarked.runs[0]._r
    start = OxmlElement("w:bookmarkStart")
    start.set(qn("w:id"), "42")
    start.set(qn("w:name"), "ExistingTemplateBookmark")
    end = OxmlElement("w:bookmarkEnd")
    end.set(qn("w:id"), "42")
    run.addprevious(start)
    run.addnext(end)
    doc.add_paragraph("目标模板结尾文字 BLACK_KEEP。")
    doc.save(path)


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--outdir", default=str(Path(__file__).parent / "demo_data"))
    args = parser.parse_args()
    out = Path(args.outdir)
    out.mkdir(parents=True, exist_ok=True)
    image_path = out / "source_flow.png"
    make_demo_image(image_path)
    make_source(out / "source_B.docx", image_path)
    make_target(out / "target_A.docx")
    print(f"模拟输入已生成：{out}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
