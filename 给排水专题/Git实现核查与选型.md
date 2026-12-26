# Git 实现核查与选型记录

当前修订版本为 V3.2.1 三色变量版。

本版本开发前核查了中英文 GitHub 中的 Excel→Word、docxtpl、python-docx、DOCX 组合和报告生成实现。

| 参考项目 | 观察到的实现 | 本专题采用情况 |
|---|---|---|
| `rmboot/auto-excel-to-word` | Excel 行读取为字典，再循环填充 Word 模板，流程简单 | 采用“Excel→结构化行→Word”的主链路 |
| `NoCLin/docxtpl-excel-demo` | Excel 行注入 `rows`，使用 Jinja2 循环生成表格 | 采用可变行思想，不直接采用 Jinja 替换，避免破坏原书签和关系 |
| `elapouya/python-docx-template` | 复杂 Word 母版中插入模板标签，再用上下文变量批量生成 | 作为模板设计参考。当前专用母版用 XML 段落克隆，保留原 XML 部件 |
| `4teamwork/docxcompose` | Word 组合时以主文档样式为准，并使用黑箱 fixture 比较完整输出 | 采用主模板优先和完整 ZIP、书签、XML 回归校验 |
| `python-openxml/python-docx` | 提供 Word 文档读写基础能力 | 只作为 Word 结构参考，核心输出使用 lxml 处理 XML，避免重写非正文部件 |
| `0x4d-sh/security-report-generator-excel-to-docx` | 使用 `core`、`template`、`assessment`、配置和主程序分层 | 采用清晰的模板、程序、验收分工，所有内容仍保留在一个可直接运行包内 |

## 选型结论

给排水专题的约束是原始报告存在书签、引用关系、customXml、媒体和嵌入对象，同时类别数量变化。最终采用“Excel 精简输入 + Python 计算校核 + Word 专用母版 + lxml 正文 XML 写入 + 非正文部件逐字节保留”的组合。

不采用全文模板替换、批量新增书签或把大量项目开关暴露给用户。颜色采用三类语义，人工维护变量为红色，Python 自动计算或推导结果为蓝色，模板固定内容为黑色，便于人工复核。
