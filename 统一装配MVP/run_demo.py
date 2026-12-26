#!/usr/bin/env python3
from pathlib import Path
from create_demo import main as create_demo_main
from assemble_docx import assemble

ROOT = Path(__file__).resolve().parent
DATA = ROOT / "demo_data"

if __name__ == "__main__":
    create_demo_main()
    # 检查版保留红色，给环评师定位程序新增内容。
    assemble(DATA / "source_B.docx", DATA / "target_A.docx", DATA / "assembled_all.docx", "[[EIA_INSERT:WATER_SECTION]]", report_path=DATA / "assembled_all.json")
    assemble(DATA / "source_B.docx", DATA / "target_A.docx", DATA / "assembled_partial.docx", "[[EIA_INSERT:WATER_SECTION]]", source_start="[[EIA_SOURCE_START]]", source_end="[[EIA_SOURCE_END]]", report_path=DATA / "assembled_partial.json")
    # 正式版仅在人工核对检查版后生成。MVP 通过参数将新增文字改为黑色。
    assemble(DATA / "source_B.docx", DATA / "target_A.docx", DATA / "assembled_all_formal.docx", "[[EIA_INSERT:WATER_SECTION]]", color="000000", report_path=DATA / "assembled_all_formal.json")
    assemble(DATA / "source_B.docx", DATA / "target_A.docx", DATA / "assembled_partial_formal.docx", "[[EIA_INSERT:WATER_SECTION]]", source_start="[[EIA_SOURCE_START]]", source_end="[[EIA_SOURCE_END]]", color="000000", report_path=DATA / "assembled_partial_formal.json")
    print(f"演示输出：{DATA}")
