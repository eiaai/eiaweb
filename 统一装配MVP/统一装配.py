#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""统一装配 MVP。一个程序完成模拟案例、全文/部分装配和端到端测试。"""
#!/usr/bin/env python3

from __future__ import annotations

import argparse
import copy
import json
import sys
import zipfile
from io import BytesIO
from pathlib import Path
from typing import Iterable, Iterator

from docx import Document
from docx.document import Document as _Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.table import Table, _Cell
from docx.text.paragraph import Paragraph

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS = {"w": W_NS, "a": A_NS, "r": R_NS}


def iter_body_blocks(document: _Document) -> Iterator[Paragraph | Table]:
    """Yield top-level body paragraphs/tables in source order."""
    body = document.element.body
    for child in body.iterchildren():
        if child.tag == qn("w:p"):
            yield Paragraph(child, document)
        elif child.tag == qn("w:tbl"):
            yield Table(child, document)


def block_text(block: Paragraph | Table) -> str:
    if isinstance(block, Paragraph):
        return block.text
    return "\n".join(cell.text for row in block.rows for cell in row.cells)


def select_source_blocks(
    source: _Document,
    start_marker: str | None,
    end_marker: str | None,
) -> list[Paragraph | Table]:
    """Select all body blocks or blocks between two paragraph markers.

    Markers are expected to be in their own paragraphs for this MVP. Marker
    paragraphs themselves are excluded from the inserted content.
    """
    blocks = list(iter_body_blocks(source))
    if (start_marker is None) != (end_marker is None):
        raise ValueError("--source-start and --source-end must be supplied together")
    if start_marker is None:
        # Control paragraphs are metadata, not report content.
        return [
            block
            for block in blocks
            if block_text(block).strip() not in {"[[EIA_SOURCE_START]]", "[[EIA_SOURCE_END]]"}
        ]

    selected: list[Paragraph | Table] = []
    active = False
    found_start = False
    found_end = False
    for block in blocks:
        text = block_text(block)
        if not active and start_marker in text:
            active = True
            found_start = True
            continue
        if active and end_marker in text:
            found_end = True
            break
        if active:
            selected.append(block)
    if not found_start:
        raise ValueError(f"source start marker not found: {start_marker}")
    if not found_end:
        raise ValueError(f"source end marker not found: {end_marker}")
    return selected


def _mark_runs(root, hex_color: str = "FF0000") -> int:
    """Set all text run colors below an inserted block to the audit color."""
    count = 0
    for run in root.iter(qn("w:r")):
        rpr = run.find(qn("w:rPr"))
        if rpr is None:
            rpr = OxmlElement("w:rPr")
            run.insert(0, rpr)
        color_node = rpr.find(qn("w:color"))
        if color_node is None:
            color_node = OxmlElement("w:color")
            rpr.append(color_node)
        color_node.set(qn("w:val"), hex_color)
        count += 1
    return count


def _remap_images(cloned_root, source_part, target_part) -> int:
    """Copy image relationships used by cloned OOXML into target document."""
    remapped = 0
    for blip in cloned_root.iter(qn("a:blip")):
        old_rid = blip.get(qn("r:embed"))
        if not old_rid:
            continue
        rel = source_part.rels.get(old_rid)
        if rel is None or not rel.is_external:
            if rel is None:
                continue
            try:
                new_rid, _ = target_part.get_or_add_image(BytesIO(rel.target_part.blob))
            except Exception as exc:  # pragma: no cover - unusual non-image relationship
                raise ValueError(f"image relationship copy failed for {old_rid}: {exc}") from exc
            blip.set(qn("r:embed"), new_rid)
            remapped += 1
    return remapped


def _clone_block(block: Paragraph | Table, source_doc: _Document, target_doc: _Document, color: str):
    cloned = copy.deepcopy(block._element)
    image_count = _remap_images(cloned, source_doc.part, target_doc.part)
    marked_run_count = _mark_runs(cloned, color)
    # Source bookmarks can collide with target bookmark IDs. The MVP keeps
    # target bookmarks untouched and removes source bookmark wrappers.
    for node in list(cloned.iter()):
        if node.tag in {qn("w:bookmarkStart"), qn("w:bookmarkEnd")}:
            parent = node.getparent()
            if parent is not None:
                parent.remove(node)
    return cloned, image_count, marked_run_count


def _find_anchor_paragraph(target: _Document, anchor: str) -> Paragraph:
    for block in iter_body_blocks(target):
        if isinstance(block, Paragraph) and anchor in block.text:
            return block
    raise ValueError(f"target anchor not found: {anchor}")


def assemble(
    source_path: str | Path,
    target_path: str | Path,
    output_path: str | Path,
    anchor: str,
    source_start: str | None = None,
    source_end: str | None = None,
    color: str = "FF0000",
    report_path: str | Path | None = None,
) -> dict:
    """Insert source content into target at ``anchor`` and save output/report."""
    source_path = Path(source_path)
    target_path = Path(target_path)
    output_path = Path(output_path)
    source_doc = Document(str(source_path))
    target_doc = Document(str(target_path))
    source_blocks = select_source_blocks(source_doc, source_start, source_end)
    anchor_paragraph = _find_anchor_paragraph(target_doc, anchor)
    anchor_element = anchor_paragraph._element
    parent = anchor_element.getparent()

    copied_blocks = []
    image_count = 0
    red_run_count = 0
    for block in source_blocks:
        element, images, marked_runs = _clone_block(block, source_doc, target_doc, color)
        copied_blocks.append(element)
        image_count += images
        red_run_count += marked_runs
    insertion_index = parent.index(anchor_element)
    for offset, element in enumerate(copied_blocks):
        parent.insert(insertion_index + offset, element)
    parent.remove(anchor_element)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    target_doc.save(str(output_path))
    report = {
        "source": str(source_path),
        "target": str(target_path),
        "output": str(output_path),
        "anchor": anchor,
        "mode": "partial" if source_start is not None else "all",
        "source_start": source_start,
        "source_end": source_end,
        "inserted_block_count": len(source_blocks),
        "inserted_image_relationship_count": image_count,
        "inserted_colored_run_count": red_run_count,
        "insert_color": color,
        "anchor_removed": True,
        "engine": "python-docx + OOXML deep-copy (Aspose insert_document style MVP)",
    }
    if report_path:
        report_path = Path(report_path)
        report_path.parent.mkdir(parents=True, exist_ok=True)
        report_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    return report



from PIL import Image, ImageDraw
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches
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




BASE_DIR = Path(__file__).resolve().parent
CASE_DIR = BASE_DIR / "测试案例"
RESULT_DIR = BASE_DIR / "成果"
ARCHIVE_DIR = BASE_DIR / "其他（归档）"
ANCHOR = "[[EIA_INSERT:WATER_SECTION]]"
START_MARKER = "[[EIA_SOURCE_START]]"
END_MARKER = "[[EIA_SOURCE_END]]"


def ensure_demo_case() -> tuple[Path, Path]:
    CASE_DIR.mkdir(parents=True, exist_ok=True)
    ARCHIVE_DIR.mkdir(parents=True, exist_ok=True)
    source = CASE_DIR / "源专题B.docx"
    target = CASE_DIR / "目标模板A.docx"
    image = ARCHIVE_DIR / "模拟流程图.png"
    if not source.exists() or not target.exists():
        make_demo_image(image)
        make_source(source, image)
        make_target(target)
    return source, target


def run_demo() -> dict:
    source, target = ensure_demo_case()
    RESULT_DIR.mkdir(parents=True, exist_ok=True)
    check = assemble(source, target, RESULT_DIR / "检查版.docx", ANCHOR, report_path=RESULT_DIR / "检查版校核.json")
    partial = assemble(
        source, target, RESULT_DIR / "部分装配检查版.docx", ANCHOR,
        source_start=START_MARKER, source_end=END_MARKER,
        report_path=RESULT_DIR / "部分装配校核.json",
    )
    formal = assemble(source, target, RESULT_DIR / "正式版.docx", ANCHOR, color="000000", report_path=RESULT_DIR / "正式版校核.json")
    return {"check": check, "partial": partial, "formal": formal}


def _all_text(doc: Document) -> str:
    parts = [p.text for p in doc.paragraphs]
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                parts.append(cell.text)
    return "\n".join(parts)


def _has_red(doc: Document) -> bool:
    for p in doc.paragraphs:
        for r in p.runs:
            if r.font.color.rgb is not None and str(r.font.color.rgb).upper() == "FF0000":
                return True
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    for r in p.runs:
                        if r.font.color.rgb is not None and str(r.font.color.rgb).upper() == "FF0000":
                            return True
    return False


def _bookmark_count(path: Path, token: bytes) -> int:
    with zipfile.ZipFile(path) as zf:
        return zf.read("word/document.xml").count(token)


def run_tests() -> dict:
    source, target = ensure_demo_case()
    result = run_demo()
    check_path = RESULT_DIR / "检查版.docx"
    partial_path = RESULT_DIR / "部分装配检查版.docx"
    formal_path = RESULT_DIR / "正式版.docx"
    check_doc = Document(check_path)
    partial_doc = Document(partial_path)
    formal_doc = Document(formal_path)
    check_text = _all_text(check_doc)
    partial_text = _all_text(partial_doc)
    assert "目标模板原有文字" in check_text
    assert "生产用水" in check_text and "EXCLUDED_SOURCE_TEXT" in check_text
    assert ANCHOR not in check_text
    assert _has_red(check_doc)
    assert "EXCLUDED_SOURCE_TEXT" not in partial_text
    assert START_MARKER not in partial_text and END_MARKER not in partial_text
    assert not _has_red(formal_doc)
    assert _bookmark_count(target, b"w:bookmarkStart") == _bookmark_count(check_path, b"w:bookmarkStart")
    with zipfile.ZipFile(check_path) as zf:
        assert zf.testzip() is None
    # 模拟人工修改源文件后再次装配
    edited_source = ARCHIVE_DIR / "人工修改后的源专题B.docx"
    edited = Document(source)
    for p in edited.paragraphs:
        for r in p.runs:
            if "1200" in r.text:
                r.text = r.text.replace("1200", "1500")
    edited.save(edited_source)
    edited_output = RESULT_DIR / "人工修改后检查版.docx"
    assemble(edited_source, target, edited_output, ANCHOR, report_path=RESULT_DIR / "人工修改后校核.json")
    edited_text = _all_text(Document(edited_output))
    assert "1500" in edited_text and "1200" not in edited_text
    report = {
        "status": "PASS",
        "说明": "统一装配程序内置端到端测试",
        "测试项目": [
            "全文装配",
            "起止标记部分装配",
            "段落、表格、图片关系复制",
            "检查版红色新增内容",
            "正式版黑色新增内容",
            "目标模板既有书签数量保持",
            "DOCX ZIP 完整性",
            "人工修改源文件后再次装配",
        ],
        "全文插入块数": result["check"]["inserted_block_count"],
        "部分插入块数": result["partial"]["inserted_block_count"],
        "插入图片关系": result["check"]["inserted_image_relationship_count"],
    }
    RESULT_DIR.mkdir(parents=True, exist_ok=True)
    (RESULT_DIR / "测试报告.json").write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    return report


def print_usage() -> None:
    print("统一装配 MVP")
    print("1. 直接运行本程序，自动生成测试案例、检查版、正式版并执行测试")
    print("2. 全文装配：python 统一装配.py --source B.docx --target A.docx --output 成果/检查版.docx --anchor '[[EIA_INSERT:WATER_SECTION]]'")
    print("3. 部分装配：增加 --source-start 和 --source-end")


def main() -> int:
    parser = argparse.ArgumentParser(description="Word 全文/部分内容统一装配")
    parser.add_argument("--demo", action="store_true", help="生成模拟案例和检查版/正式版")
    parser.add_argument("--test", action="store_true", help="运行端到端测试并生成成果/测试报告.json")
    parser.add_argument("--source", type=Path, help="源 Word B")
    parser.add_argument("--target", type=Path, help="目标 Word A")
    parser.add_argument("--output", type=Path, help="输出 Word")
    parser.add_argument("--anchor", default=ANCHOR, help="目标锚点")
    parser.add_argument("--source-start", help="部分内容起始标记")
    parser.add_argument("--source-end", help="部分内容结束标记")
    parser.add_argument("--color", default="FF0000", help="新增内容颜色，检查版 FF0000，正式版 000000")
    args = parser.parse_args()
    try:
        if not any([args.demo, args.test, args.source]):
            run_demo()
            report = run_tests()
            print_usage()
            print(json.dumps(report, ensure_ascii=False, indent=2))
            return 0
        if args.demo:
            print(json.dumps(run_demo(), ensure_ascii=False, indent=2))
        if args.test:
            print(json.dumps(run_tests(), ensure_ascii=False, indent=2))
        if args.source:
            if not args.target or not args.output:
                parser.error("--source 必须同时提供 --target 和 --output")
            report = assemble(args.source, args.target, args.output, args.anchor, args.source_start, args.source_end, args.color)
            print(json.dumps(report, ensure_ascii=False, indent=2))
        return 0
    except Exception as exc:
        print(f"运行失败：{exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
