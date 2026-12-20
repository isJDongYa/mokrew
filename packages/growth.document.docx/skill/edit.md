# DOCX · 编辑配方

以下对象放入 `document_edit.command`。外层传活动 id 和当前 revision，先读范围再提交。ID 来自当前文档。每次提交后重读，结构变动可能令旧节点失效。

## 文字与排版

- `{"kind":"word.editTextSelection","paragraphId":"P","startOffset":3,"endOffset":3,"text":"补充"}` 在折叠位置插入。替换用非空范围，删除用空字符串。只修改目标片段，避免用整段覆盖混排的 runs。已知完整正文段落时可带同次 paragraph 返回的 nodeRef。
- `{"kind":"word.setRunFormat","paragraphId":"P","startOffset":0,"endOffset":2,"format":{"bold":true,"italic":true}}` 仅传要改的属性。用 `paragraph` 的 explainFormat 复核直接格式与继承来源。跨多段分别计算边界。
- `{"kind":"word.setParagraphFormat","paragraphId":"P","paragraphFormat":{"alignment":"right"}}` 修改段落对齐。先查 `styles` 区分修改局部段落与整个样式，主题或样式变更后核对所有使用者。
- `{"kind":"word.insertParagraph","afterParagraphId":"P","text":"下一段"}` 插入正文。用 body 定位新段。分页符、分节、页眉继承和段落分页属性分别处理，不能靠重复换行模拟。
- `{"kind":"word.setPhoneticGuide","paragraphId":"P","startOffset":0,"endOffset":2,"guide":"yín háng","alignment":"distributeSpace","fontSize":9,"language":"zh-CN"}` 为“银行”添加或修改注音。范围按基字计算。先读 `paragraph` 的 `runs[].ruby.annotation`，修改时选全一组基字。仅清除该组注音时使用相同范围与 `"remove":true`，省略读音字段。向注音前后插入正文时，用刚读取的段落文本长度填写 `word.editTextSelection` 的 `expectedLength`。
- 用 `word.transformText` 的 `action:"enclose"`、`symbol:"◇"`、`fontSize:17.5` 给一至两个汉字、字母或数字加外圈。字号为可选项，外圈可选 ○、□、△、◇。每次提交带段落 id、起止偏移和当前段落全文 `expected`。去圈使用 `action:"uncover"`，基字仍可编辑。
- 在 `word.setRunFormat` 中使用 `"format":{"eastAsianLayout":{"combine":true,"combineBrackets":"square"}}` 将同一段落的选区排成两行。一次提交覆盖整组选区，自动生成同一 `id` 以便保留不同字号。用 `runs[].eastAsianLayout` 和 `search` 检查基字。恢复单行时使用 `combine:false`、`combineBrackets:"none"`。

## 表格和批处理

1. `{"kind":"word.insertTable","rows":2,"columns":3,"afterParagraphId":"P"}`。复读 body 取 tableId。`{"scope":"table","id":"T","column":2,"limit":20}` 可查与指定逻辑列相交的行，column 从 1 开始。用 `cell` 加单元格 id 读段落和嵌套结构。
   - 画表或指定尺寸时，可用 `{"kind":"word.insertTable","rows":1,"columns":1,"afterParagraphId":"P","tableSizing":"fixed","columnWidth":315,"rowHeight":75,"indent":10.5}`，尺寸单位为磅，行高为最小高度。用 `{"kind":"word.splitTableCell","tableId":"T","cellId":"C","rows":1,"columns":2,"columnRatio":0.4}` 在未合并的格内按左右宽度 4 比 6 拆分。复读 `table` 确认新单元格标识与列宽。
   - 用 `design` 创建带颜色的新表，例如 `{"kind":"word.insertTable","rows":5,"columns":4,"design":{"pattern":"bands","accent":"#852A65"},"afterParagraphId":"P"}`。颜色取六位 RGB。图案可用 `outline`、`rules`、`column`、`columns`、`header`、`bands`、`stripes`、`matrix`、`light`、`lightBands`、`lightColumn` 或 `ledger`。
   - 加 `contentTemplate` 可插入本地示例内容，行列数随模板指定。活动流程 `schedule` 与渠道计划 `campaign` 均为 4×4，会议纪要 `minutes` 为 4×3，费用明细 `expenses` 为 5×4，里程碑 `startup`、物资登记 `stock` 均为 4×4。模板自带样式，不能同时给 `design`。用 `table` 的 `explainFormat:true` 和对应的 `cell` 复读底纹、段落及内容。
2. 调 `word.setTableCellProperties` 传 tableId、cellId、`properties:{"verticalAlign":"center"}`。改单元格内文字用所属段落和真实选区，先核对行、单元格及合并范围。
3. `{"kind":"word.mergeTableCells","tableId":"T","startCellId":"A","endCellId":"B"}` 只在确认内容处理方式后执行。重读表格的 column、colSpan、跨行关系和主单元格。不能继续写已合并掉的 ID。
4. 多个独立变更可用 `{"kind":"document.batch","commands":[…]}`。逐项传完整命令。同段多次改字注意偏移变化，优先用一次 replaceFoundRanges。不要猜测前一操作将生成的节点 ID。提交后核对 change、实际 revision 和每个目标。

## 文首封面

在文首插入或替换内置封面可用 `{"kind":"word.insertCoverPage","template":"lattice"}`。商务模板有 `lattice`、`checks`、`sunrise`、`blocks` 和 `standard`。简历模板有 `minimal`、`monochrome` 和 `note`。使用当前文件的封面部件时改传 `entryId`，从文档开头移除封面时单独传 `remove:true`。插入后重读文首内容控件及正文首段。编辑标题时只对封面内的段落或文本框提交命令。

## 原生图形

用 `{"kind":"word.insertShape","afterParagraphId":"P","geometry":"triangle","placement":"floating","width":129,"height":87}` 插入浮动三角形，尺寸单位为磅。用 `drawings` 读取图形、手柄及轮廓。选中具有填充区域的原生图形，提交 `{"kind":"word.setImageProperties","drawingId":"2","shapeFill":"#973451"}`，再核对颜色及轮廓未被改动的部分。

在 `canEditShapeText` 为真的图形内输入单行文字，可用 `{"kind":"word.setImageProperties","drawingId":"2","shapeText":"检查"}`。复读 `shapeLabel`、`text` 与 `geometryDetail`。链接故事或复杂段落请使用文本框编辑命令。

画带箭头直线可用 `{"kind":"word.insertShape","afterParagraphId":"P","placement":"floating","geometry":"line","tailEnd":"triangle","width":100,"height":50,"horizontalOffset":50,"verticalOffset":40,"flipH":true}`。直线和连接符预设的端点可通过 `word.setImageProperties` 修改尺寸、锚点偏移和 `flipH`、`flipV`，随后复读 `geometryDetail` 及 `tailEnd`。编辑已绑定目标的自定义连接线时保留原连接引用。

## 组内对象

从 `drawings` 详情读取外组的 `drawingId`。在 `group.items` 中沿子组读取 `modelId`，仅选择同一父组下的成员。例 `{"kind":"word.transformGroupMembers","drawingId":"75","parentIds":["102"],"drawingIds":["103"],"operation":"move","deltaX":11,"deltaY":-20}`。位移是父组 `padding` 坐标系的整数单位。直接成员用 `parentIds:[]`。重读坐标、父级和同级节点，确认外层锚点及相邻内容未变。

[指南](guide.md) · [原生命令字段](../common/command.md) · [命令索引](commands.md)

## 艺术字

通过 `{"kind":"word.insertWordArt","afterParagraphId":"P","text":"北湾","preset":"textArchUp","color":"#155982","effect":"reflection"}` 插入艺术字。变形可选 `textArchUp`、`textArchDown`、`textWave1`，效果可选 `plain`、`outline`、`reflection`、`outlineShadow`、`shadow`、`glow`。浮动对象另传 `placement:"floating"`、宽高和页面偏移，单位为磅。

从 `drawings` 复读对象的 `box.wordArtPreset`、`box.paragraphs[0].runs[0]`。在 `box.simple` 为真且允许编辑时，使用 `{"kind":"word.setTextBoxText","drawingId":"1","text":"北湾记录","preset":"textWave1","color":"#18416D"}` 修改。颜色和变形可以省略，空心样式改色只调整轮廓。
