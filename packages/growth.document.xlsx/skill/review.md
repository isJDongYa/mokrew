# XLSX · 公式、对象与变更核对

## 公式与计算

1. 对目标执行 cell，读取 formula.text 和实际值。`syntax`、`precedents`、`dependents`、`impact` 均带 sheetId 和 cell，用于语法树、上游来源、下游依赖和影响范围。`references` 查工作簿引用，`dependencies` 盘点依赖。跨表、名称、结构化引用与外部链接要保留来源。无结果时检查扫描范围和续页。
2. `functions` 核实函数支持，`capabilities` 识别可读写范围，`calculation` 检查当前计算状态。需要随输入变化的值写公式，不能用计算好的常量替代。例 `{"kind":"sheet.setCell","sheet":"S","cell":"B5","value":null,"formula":{"kind":"normal","text":"SUM(B2:B4)"}}`。text 填公式正文，省略开头等号。区分绝对和相对引用，核对复制后偏移及区域端点。
3. 共享、数组或溢出公式先找主格和覆盖范围，不能单独覆盖从格。提交后按 id 检查目标、直接下游和关键末端格。出现循环引用、未支持函数、外部依赖、旧缓存或 calculationIssue 时报告具体状态和受影响地址。保存后用 path 独立核对表达式和结果，不能把缓存当作已重算证明。

## 其他对象与来源

- `names` 配合可选 sheetId 或 query 查名称及作用域，`field` 用 query 回传名称节点 ID。`tables` 和 `objects` 传 sheetId，`object` 再用 query 传返回的对象 ID。核对图表锚点、数据源、透视缓存和筛选。仅需查看图像外观时，用返回的资源标识调 document_render。
- `package` 列部件，part 取返回的路径。`extensions`、`compatibility`、`diagnostics` 分别查扩展、兼容风险和异常。仅通过这些 AST 范围读取保留结构，外部来源不可擅自刷新。预览正常不代表嵌入数据已更新。
- `changes` 用 section 选择 nodes、parts、references、imports、structural。`changeLog` 用 since 传此前的 AST 发布代次，超出保留范围时重新读取。只在活动会话使用这两项与 locator。generation、document.revision、磁盘 version 分属不同用途，不能相互替代。

[指南](guide.md) · [字段](fields.md) · [写入](edit.md)
