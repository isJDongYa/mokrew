# PPTX · 定位、预检和编辑

`document_read` 的选择器是 `pptx`。数据在 `content.pptx`，快照在 `content.snapshot`，提交版本是 `document.revision`。page 从 1 开始，slideId 和 shapeId 是字符串，形状 ID 与具体幻灯片配对使用。新建空稿可用 pptxInitialSlides=0，然后 `{"kind":"presentation.addSlide","name":"概览"}`。

## 示例 · 修改一处幻灯片文字

用 document_read 读单页。从 slide.slideId 与 shapes.items 找到标题对象，并按 `shape` 加 slideId、shapeId、snapshot 和 detail:true 核对类型及原文。

```json
{"id":"DOC","pptx":{"scope":"slide","page":1}}
```

用 `{"scope":"search","query":"417"}` 检查 matches.items 的位置和数量。区分 shape、表格和 notes，命中的 shape 对应 shapeId，避免把母版继承内容当作当前页对象。以下 document_edit 示例只替换指定段中的 “417”。paragraph 从零开始，offset 和 length 按该段 UTF-16 码元计算。

```json
{"id":"DOC","revision":0,"enterEdit":true,"command":{"kind":"presentation.replaceTextMatch","slideId":"SLIDE","shapeId":"SHAPE","paragraph":0,"offset":6,"length":3,"search":"417","replacement":"4172"}}
```

先在同一输入增加 dryRun 和 checkQuality 为 true，预检时不带 requestId。检查 preflight 中实际影响和新增问题，遇不完整测量不能推断已通过。确认后去掉预检字段，用未变化的 revision 正式提交。阅读模式需显式 enterEdit，仍受保护限制。按 id 重读 shape、notes 和邻页，按需渲染，保存后按 path 获取新快照再核验。

## 大文稿

用 `overview` 看结构，`slides` 配 indexOnly:true 分页取页目录，或 detail:true 查看分节、放映顺序和计时。不要同时传两者。指定 customShowId 读取自定义放映时保留重复、隐藏和未解析条目，区分 position 与原稿 page。续页保持相同条件，沿用 snapshot 和 nextOffset，limit 至多 100。内容变化后重新定位。

[模板和编辑](edit.md) · [布局、放映与交付](review.md) · [字段](fields.md) · [命令索引](commands.md) · [保存](../common/workflow.md)
