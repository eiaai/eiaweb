# 统一装配 MVP（DOCX 全部/部分内容插入）

这是一个可运行的最小版本，用于把源 Word 文件 B 的全部内容或指定起止标记之间的内容，插入目标报告模板 A 的指定锚点位置。

实现思路参照 Aspose Words `DocumentBuilder.insert_document` 的工作方式，由目标文档作为外层文档，在定位点复制源文档的段落、表格和图片关系。当前实现采用开源 `python-docx` 加 OOXML 深拷贝，不依赖 Aspose 商业许可证。

## 运行环境

- Windows 或 Linux
- Python 3.10+
- `pip install -r requirements.txt`

## 文件

- `assemble_docx.py` 装配主程序
- `create_demo.py` 生成模拟 A/B Word、图片和数据
- `test_e2e.py` 端到端自动回归测试
- `run_demo.py` 一次生成检查版和正式版演示成果
- `运行统一装配MVP.bat` Windows 双击入口
- `运行端到端测试.bat` Windows 双击测试入口
- `demo_data/` 模拟输入输出目录（运行后生成）
- `test_output/` 测试输出与 JSON 校核报告

## 最小操作流程

Windows 用户先双击 `运行统一装配MVP.bat`。程序会使用 `demo_data` 中的模拟 A/B 文件，输出检查版、正式版和 JSON 校核报告。需要命令行时再使用下面的 Python 命令。

```bash
python create_demo.py
python assemble_docx.py \
  --source demo_data/source_B.docx \
  --target demo_data/target_A.docx \
  --output demo_data/assembled_all.docx \
  --anchor "[[EIA_INSERT:WATER_SECTION]]" \
  --report demo_data/assembled_all.json
```

上面的命令装配 B 文件全部正文。目标 A 中必须存在一个独立的定位文本 `[[EIA_INSERT:WATER_SECTION]]`，程序会删除定位文本并把内容插入同一位置。

部分装配使用源文件中的起止标记，标记段落不会被写入目标文档：

```bash
python assemble_docx.py \
  --source demo_data/source_B.docx \
  --target demo_data/target_A.docx \
  --output demo_data/assembled_partial.docx \
  --anchor "[[EIA_INSERT:WATER_SECTION]]" \
  --source-start "[[EIA_SOURCE_START]]" \
  --source-end "[[EIA_SOURCE_END]]" \
  --report demo_data/assembled_partial.json
```

## 测试

```bash
python test_e2e.py
```

测试验证目标原有文字保留、锚点替换、段落、表格、图片、红色新增文字、全部装配、部分装配和 JSON 报告。测试输出目录中有 `test_report.json`。

## 颜色规则

复制的源内容中的文字运行设置为红色 `FF0000`，以便检查版识别新增内容。目标模板原有内容不由程序改色。`run_demo.py` 另外生成 `*_formal.docx`，仅在人工核对检查版后使用，新增内容改为黑色。正式项目仍应按环评师审核规则决定是否纳入报批版。

## 设计核查结论

开发前已核查 `eiaai/eiaweb` 根目录、给排水专题、XML 管理器及相关说明。现有库没有通用的 Word 全文/部分内容装配引擎，已有给排水程序采用 lxml 正文 XML 和结构校验，可作为本 MVP 的安全边界。公开实现对比了 `docxcompose`、`python-docx-template`、`python-docx` 和 Aspose 官方 `NodeImporter` 示例。

本 MVP 选择块级文本锚点、逐块深拷贝和图片关系重映射。这个过程对应 Aspose `DocumentBuilder.insert_document` 的“在当前光标位置插入源文档并保留源格式”语义，具体参考 [Aspose 官方方法说明](https://reference.aspose.com/words/python-net/aspose.words/documentbuilder/insert_document/)。不新增目标书签，源文档书签在导入时剥离以避免与模板书签 ID 冲突。

## MVP 边界

- 当前复制正文中的段落、表格和常见内嵌图片。
- 当前不处理页眉页脚、批注、修订、复杂浮动形状、目录域更新和跨文档编号定义。
- 锚点采用显式文本，避免新增大量书签。生产接入前应在两个真实模板上做 Word 桌面验收，并检查原有书签、REF、XML 映射和交叉引用。
- 当前的“人工验收”是可执行清单，自动化部分已经在本环境完成，Windows Word 的点击、更新域、打印和真实模板 XML 映射仍需在用户电脑完成。
