# Windows Word 人工验收清单

自动化测试已在当前环境完成，以下步骤用于在 Windows 上用桌面 Word 做最终视觉验收。每一步应勾选并保存截图或记录。

1. 双击 `demo_data/target_A.docx`，确认原有黑色文字和 `[[EIA_INSERT:WATER_SECTION]]` 定位文本存在。
2. 双击或在命令行运行 `run_demo.py`，确认生成检查版 `assembled_all.docx`、`assembled_partial.docx` 以及待人工确认后使用的 `*_formal.docx`。
3. 打开 `assembled_all.docx`，确认目标模板原有段落仍在锚点前后，源文件标题、文字、表格和流程图出现在锚点位置。
4. 检查源内容文字为红色，目标模板原有文字为黑色。
5. 打开 `assembled_partial.docx`，确认 `EXCLUDED_SOURCE_TEXT` 未出现，起止标记本身也未出现。
6. 在 `source_B.docx` 中把 `1200 m³/a` 修改为 `1500 m³/a`，再次运行部分装配命令，确认输出中显示 `1500 m³/a` 且为红色。
7. 在目标模板中检查现有书签、REF、XML 映射和交叉引用是否仍可更新。MVP 没有新增书签，生产接入必须以真实模板执行这一项。
8. 将 `test_output/test_report.json` 与 Word 视觉检查结果一并归档。

当前环境已完成脚本回归和 LibreOffice PDF 渲染目视检查。Windows Word 中的域更新、打印和真实模板关系校核仍需在实际电脑执行，不能用本清单替代。
