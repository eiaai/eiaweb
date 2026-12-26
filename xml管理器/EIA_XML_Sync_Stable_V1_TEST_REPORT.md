# 稳定版V1.0测试报告

测试日期 2026-12-26

## 自动测试

```text
5 tests passed
```

覆盖内容

- 文本字段迁移、Excel审核、XML写入、全文控件更新
- 固定Word表格单元格标量字段迁移和更新
- 检查版着色、正式版无本次颜色、原始Word哈希保持不变
- Excel基线冲突时整批停止，不生成新的正式版
- Word受控字段手工修改后进入Excel `Word手改待审` 状态
- 已有XML工作副本直接导入，不重复迁移，不产生重复逻辑字段
- 外部XML快照导出和导入Excel待审核区

## 演示输出

`demo/sample_project/项目演示` 包含以下文件

- `工作副本.docx`
- `字段审核.xlsx`
- `迁移审计.xlsx`
- `检查版.docx`
- `正式版.docx`
- `工作副本_应用前_*.docx`
- `changes_*.json`
- `对象风险清单.json`
- `verification.json`

## 当前范围

已稳定支持XML标量文本和固定Word表格单元格文本。复杂书签、图片、OLE、Visio和动态增行表格进入保留或风险提示路径。Windows Word COM、VSTO加载项和真实环评模板的打印效果仍需要在Windows实机验收。
