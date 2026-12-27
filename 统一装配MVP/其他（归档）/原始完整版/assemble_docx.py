#!/usr/bin/env python3
"""MVP for inserting all or a selected part of a source DOCX into a target DOCX.

The implementation follows the same document-builder idea as Aspose Words
DocumentBuilder.insert_document: locate a destination insertion point, copy block
content, and preserve the destination document as the outer document. It uses the
open-source python-docx package and low-level OOXML cloning for paragraphs/tables.
"""
from __future__ import annotations

import argparse
import copy
import json
import sys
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


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="把源 DOCX 全部或部分内容插入目标 DOCX 锚点位置")
    parser.add_argument("--source", required=True, help="源文档 B.docx")
    parser.add_argument("--target", required=True, help="目标模板 A.docx")
    parser.add_argument("--output", required=True, help="输出装配后的 DOCX")
    parser.add_argument("--anchor", required=True, help="目标文档中的定位文本，例如 [[EIA_INSERT:WATER]]")
    parser.add_argument("--source-start", help="部分装配的源起始标记")
    parser.add_argument("--source-end", help="部分装配的源结束标记")
    parser.add_argument("--color", default="FF0000", help="插入内容颜色，检查版默认 FF0000，正式版可用 000000")
    parser.add_argument("--report", help="写入 JSON 校核报告")
    return parser


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    try:
        report = assemble(
            args.source,
            args.target,
            args.output,
            args.anchor,
            args.source_start,
            args.source_end,
            args.color,
            args.report,
        )
    except Exception as exc:
        print(f"装配失败: {exc}", file=sys.stderr)
        return 2
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
