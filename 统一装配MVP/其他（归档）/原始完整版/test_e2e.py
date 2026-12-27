#!/usr/bin/env python3
"""End-to-end regression tests for all-content and partial-content assembly."""
from __future__ import annotations

import json
import shutil
import sys
import zipfile
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT))
from assemble_docx import assemble  # noqa: E402
from create_demo import make_demo_image, make_source, make_target  # noqa: E402


def all_paragraph_text(doc: Document) -> str:
    chunks = [p.text for p in doc.paragraphs]
    chunks.extend(cell.text for table in doc.tables for row in table.rows for cell in row.cells)
    return "\n".join(chunks)


def has_red_run(doc: Document) -> bool:
    for p in doc.paragraphs:
        for run in p.runs:
            color = run.font.color.rgb
            if color is not None and str(color).upper() == "FF0000":
                return True
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    for run in p.runs:
                        color = run.font.color.rgb
                        if color is not None and str(color).upper() == "FF0000":
                            return True
    return False


def has_color(doc: Document, rgb: str) -> bool:
    for p in doc.paragraphs:
        for run in p.runs:
            if run.font.color.rgb is not None and str(run.font.color.rgb).upper() == rgb:
                return True
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    for run in p.runs:
                        if run.font.color.rgb is not None and str(run.font.color.rgb).upper() == rgb:
                            return True
    return False


def count_inline_images(docx_path: Path) -> int:
    with zipfile.ZipFile(docx_path) as zf:
        return len([n for n in zf.namelist() if n.startswith("word/media/")])


def count_xml_token(docx_path: Path, token: bytes) -> int:
    with zipfile.ZipFile(docx_path) as zf:
        return zf.read("word/document.xml").count(token)


def zip_is_valid(docx_path: Path) -> bool:
    with zipfile.ZipFile(docx_path) as zf:
        return zf.testzip() is None


def test_case(work: Path, mode: str) -> dict:
    data = work / "data"
    data.mkdir(parents=True, exist_ok=True)
    image = data / "source_flow.png"
    make_demo_image(image)
    source = data / "source_B.docx"
    target = data / "target_A.docx"
    make_source(source, image)
    make_target(target)
    output = work / f"assembled_{mode}.docx"
    report_path = work / f"report_{mode}.json"
    kwargs = {}
    if mode == "partial":
        kwargs = {"source_start": "[[EIA_SOURCE_START]]", "source_end": "[[EIA_SOURCE_END]]"}
    report = assemble(source, target, output, "[[EIA_INSERT:WATER_SECTION]]", report_path=report_path, **kwargs)
    assert output.exists()
    assert zip_is_valid(output)
    result = Document(output)
    text = all_paragraph_text(result)
    assert "目标模板原有文字" in text
    assert "BOOKMARK_KEEP" in text
    assert "源文件唯一文字" in text
    assert "类别" in text and "生产用水" in text
    assert "[[EIA_INSERT:WATER_SECTION]]" not in text
    if mode == "all":
        assert "[[EIA_SOURCE_START]]" not in text
        assert "[[EIA_SOURCE_END]]" not in text
    assert has_red_run(result), "插入文字应为红色"
    assert count_inline_images(output) >= 1, "插入图片应保留"
    if mode == "partial":
        assert "EXCLUDED_SOURCE_TEXT" not in text
        assert report["mode"] == "partial"
    else:
        assert "EXCLUDED_SOURCE_TEXT" in text
        assert report["mode"] == "all"
    assert report["inserted_block_count"] >= 3
    assert count_xml_token(target, b"w:bookmarkStart") == count_xml_token(output, b"w:bookmarkStart")
    assert count_xml_token(target, b"w:bookmarkEnd") == count_xml_token(output, b"w:bookmarkEnd")
    loaded_report = json.loads(report_path.read_text(encoding="utf-8"))
    assert loaded_report["anchor_removed"] is True
    return report


def main() -> int:
    work = ROOT / "test_output"
    if work.exists():
        shutil.rmtree(work)
    work.mkdir()
    reports = {mode: test_case(work / mode, mode) for mode in ("all", "partial")}
    formal_dir = work / "formal"
    formal_dir.mkdir(parents=True, exist_ok=True)
    formal_source = formal_dir / "source_B.docx"
    formal_target = formal_dir / "target_A.docx"
    formal_image = formal_dir / "source_flow.png"
    make_demo_image(formal_image)
    make_source(formal_source, formal_image)
    make_target(formal_target)
    formal_output = formal_dir / "assembled_formal.docx"
    formal_report_path = formal_dir / "report_formal.json"
    formal_report = assemble(
        formal_source,
        formal_target,
        formal_output,
        "[[EIA_INSERT:WATER_SECTION]]",
        color="000000",
        report_path=formal_report_path,
    )
    formal_doc = Document(formal_output)
    assert zip_is_valid(formal_output)
    assert has_color(formal_doc, "000000")
    assert not has_red_run(formal_doc)
    reports["formal"] = formal_report

    # Simulate the user editing the source Word and pressing the same command
    # again. The new value must flow through without changing the template.
    modified_dir = work / "modified_source"
    modified_dir.mkdir(parents=True, exist_ok=True)
    modified_source = modified_dir / "source_B_edited.docx"
    edited = Document(reports["all"]["source"])
    for paragraph in edited.paragraphs:
        for run in paragraph.runs:
            if "1200" in run.text:
                run.text = run.text.replace("1200", "1500")
    edited.save(modified_source)
    modified_output = modified_dir / "assembled_after_manual_edit.docx"
    modified_report = assemble(
        modified_source,
        Path(reports["all"]["target"]),
        modified_output,
        "[[EIA_INSERT:WATER_SECTION]]",
        report_path=modified_dir / "report.json",
    )
    modified_text = all_paragraph_text(Document(modified_output))
    assert "1500" in modified_text and "1200" not in modified_text
    reports["manual_edit_rerun"] = modified_report
    summary = {
        "status": "PASS",
        "cases": reports,
        "checks": [
            "目标文档原有文字保留",
            "目标锚点替换",
            "源文档段落和表格插入",
            "源文档模拟图片关系复制",
            "程序新增文字红色",
            "全部装配与部分装配分别验证",
            "JSON 校核报告可读取",
            "目标模板既有书签开始/结束节点数量保持不变",
            "输出 DOCX ZIP 完整性通过",
            "正式版参数将新增内容改为黑色，并且不再存在红色新增运行",
            "人工修改源文档数字后再次运行，输出反映 1500 而不是旧值 1200",
        ],
    }
    (work / "test_report.json").write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
