# PPTX · 对象、模板和预检

先通过 `capabilities` 查目标对象或图表点的可用操作及限制。将命令放在 document_edit.command。编辑同一组对象时可用 `{"kind":"document.batch","commands":[…]}`，整批执行前先 dryRun。保持原生结构，避免把文字、图表或表格替换为栅格图。

## 文字、批注和备注

- `text` 加 slideId、shapeId，必要时加 cellId。detail:true 显示直接属性、effective、sources 和 placeholderSources。range 的 start 含起点，end 不含末端，按整框或单元格的 UTF-16 码元计，段间换行占一位。与按段的搜索偏移分开。
- `{"kind":"presentation.formatTextRange","slideId":"S","shapeId":"H","range":{"start":0,"end":2},"style":{"fontSize":24,"bold":true}}`。字号用磅，fontSize:null 恢复字号继承。仅提交需改变的样式。整页替换用 presentation.replaceText 加 slideId、search、replacement，先确认作用范围内所有命中均需修改。
- `notes` 核对备注原文。`{"kind":"presentation.setNotesText","slideId":"S","expectedParagraphTexts":["旧说明"],"paragraphTexts":["新说明"]}`。`comments` 按页和 detail 查批注，按返回的 commentId 或节点标识读回复。保留作者、锚点和已解决状态，区分普通批注与现代讨论串。

## 结构化内容

- `table` 获取行列、合并及单元格地址。位置 id 会随插删变化，跨操作优先将 cellKey 作为 cellId，合并区域用 ownerCellKey。修改后检查行高、边框、表头和续页。`math` 用返回的 address 取子式，setMathSlot 需原样回传 expected。
- `chart` 按 plotIndex、seriesIndex、pointIndex 或 cacheLevel 定位，序号从 0 开始。address 可指向嵌入工作表单元格。区分源数据、缓存和外部链接。`diagram` 按 nodeId 查节点关系，`model3d` 查模型和兼容形状，`shape` 的 pathIndex 读取指定几何。资源可读不代表可编辑。
- `master` 按 masterPartPath 或 layoutPartPath 查母版、版式、槽位及引用页。`auxiliary-master` 查辅助母版。处理单页例外时避免更改全局主题。`template` 核对占位符匹配，`styles` 检查字体、字号和颜色的使用分布。

## 获取候选方案

`plan` 需要活动文稿的 snapshot。仅在返回可提交 command 后才可用当前 revision 预检。冲突时先修正绑定或约束。

- fill-template 选模板页，为 pages 每页提供 bindings。按 shapeId 或唯一 slotIndex 绑定 text 或当前 imageResourceId。可传 requiredShapeIds 和 constraints 的 minFontSize、minScale、maxLines、maxHeight。
- split-table 选表格，rowsPerPage 包含 headerRows，maxHeight 用 EMU。split-text 选文字框并指定 maxLines，注意段落和列表边界。
- title-styles 或 role-styles 按角色统一样式。role 可选 title、subtitle、body、text-box，用 exceptions 列出要保留的 slideId 与 shapeId。核对隐藏页和分节范围。

[指南](guide.md) · [字段](fields.md) · [命令索引](commands.md)
