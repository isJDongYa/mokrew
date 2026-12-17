# XLSX · 从工作簿定位到单元格

`document_read` 的选择器为 `xlsx`，结果取 `content.xlsx`。先读 `{"id":"DOC","xlsx":{"scope":"overview"}}`。从 items 按名称找到工作表，取其字符串 id 作为 sheetId。不要用工作表名、序号或摘要内的数字 sheetId 代替。用 `sheet` 加 sheetId 核对区域、状态和保护。

## 示例 · 更改输入并检查重算

用 document_read 获取实际值、公式、样式、保护和本代定位条件。

```json
{"id":"DOC","xlsx":{"scope":"cell","sheetId":"SHEET","cell":"A1","locator":true}}
```

判断 cell.present、valueKind、value、formattedValue、formula 和 calculationIssue。如果该格是待覆盖的公式、合并从格、溢出成员或受保护，先处理适用限制。必要时查 `availability`，例如传 sheetId、`commandKind:"sheet.setCell"` 和 `parameters:{"cell":"A1"}`。requires-command-check 仍须 Editor 进行最终校验。

若确认 A1 是待改的普通输入且读数是 417，用 document_edit 提交。单格命令字段是 sheet。将本次返回的 precondition 对象完整替换示例对象，不能拼造 locator。

```json
{"id":"DOC","revision":0,"command":{"kind":"sheet.setCell","sheet":"SHEET","cell":"A1","value":4172,"preconditions":[{"sheetId":"SHEET","cell":"A1","locator":"LOCATOR"}]}}
```

按 id 重读 A1 和受影响公式，再保存。按 path 重读时去掉 locator，重新取工作表 ID。对比公式文本、值、显示格式、依赖及诊断。计算问题单独说明。

## 有界读取

- `range` 指定 sheetId 和 range，如 A1:C20、B:B。`search` 指定 query，可加 sheetId、target 为 value、formula 或 both。`details` 用 sheetId 和 cell 查复杂值。避免整列或整册无界展开。
- 列表 limit 最多 100。用 scanLimit、maxBytes 和 includeCost 控制开销。即使 items 为空，只要有 nextCursor 就继续，将其传入 xlsx.cursor，其他条件不变。跨查询带 snapshot，非零 offset 需要 snapshot，不与 cursor 同用。修改或切换来源后重新建立快照。

[编辑、批处理与撤销](edit.md) · [公式和诊断](review.md) · [字段](fields.md) · [命令参数](commands.md) · [保存](../common/workflow.md)
