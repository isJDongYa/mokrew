# DOCX · 图形与艺术字

先用 `document_read` 读取当前版本的 `drawings` 和锚点段落。以下操作均通过 `document_edit.command` 修改 AST。保存后再读相同对象，核对锚点、文字、样式和组内层级。

## 原生图形

用 `{"kind":"word.insertShape","afterParagraphId":"P","geometry":"triangle","placement":"floating","width":129,"height":87,"horizontalOffset":90,"verticalOffset":160}` 插入浮动三角形，尺寸和相对页面左上角的偏移量均以磅为单位。用 `drawings` 读取图形、手柄及轮廓。选中具有填充区域的原生图形，提交 `{"kind":"word.setImageProperties","drawingId":"2","shapeFill":"#973451"}`，再核对颜色及轮廓未被改动的部分。

在 `canEditShapeText` 为真的图形内输入单行文字，可用 `{"kind":"word.setImageProperties","drawingId":"2","shapeText":"检查"}`。复读 `shapeLabel`、`text` 与 `geometryDetail`。链接故事或复杂段落请使用文本框编辑命令。

画带箭头直线可用 `{"kind":"word.insertShape","afterParagraphId":"P","placement":"floating","geometry":"line","tailEnd":"triangle","width":100,"height":50,"horizontalOffset":50,"verticalOffset":40,"flipH":true}`。直线和连接符预设的端点可通过 `word.setImageProperties` 修改尺寸、锚点偏移和 `flipH`、`flipV`，随后复读 `geometryDetail` 及 `tailEnd`。编辑已绑定目标的自定义连接线时保留原连接引用。

## 组内对象

从 `drawings` 详情读取外组的 `drawingId`。在 `group.items` 中沿子组读取 `modelId`，仅选择同一父组下的成员。例 `{"kind":"word.transformGroupMembers","drawingId":"75","parentIds":["102"],"drawingIds":["103"],"operation":"move","deltaX":11,"deltaY":-20}`。位移是父组 `padding` 坐标系的整数单位。直接成员用 `parentIds:[]`。重读坐标、父级和同级节点，确认外层锚点及相邻内容未变。

## 艺术字

通过 `{"kind":"word.insertWordArt","afterParagraphId":"P","text":"北湾","preset":"textArchUp","color":"#155982","effect":"reflection"}` 插入艺术字。变形可选 `textArchUp`、`textArchDown`、`textWave1`，效果可选 `plain`、`outline`、`reflection`、`outlineShadow`、`shadow`、`glow`。浮动对象另传 `placement:"floating"`、宽高和页面偏移，单位为磅。

从 `drawings` 复读对象的 `box.wordArtPreset`、`box.paragraphs[0].runs[0]`。在 `box.simple` 为真且允许编辑时，使用 `{"kind":"word.setTextBoxText","drawingId":"1","text":"北湾记录","preset":"textWave1","color":"#18416D"}` 修改。颜色和变形可以省略，空心样式改色只调整轮廓。

[文字、表格与封面](edit.md) · [命令索引](commands.md)
