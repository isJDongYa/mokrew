# PPTX · 渲染、放映和交付

1. `quality` 检查整稿或一页的结构与几何。文字框相交不等于字形相交。用 `layout` 检查行框、表格行高、溢出及限制。指定形状或单元格后用 characterOffset 和 characterLimit 读取字符多边形，续页保留原快照。tablePolicy 可选 fixed、grow、manual，grow 返回的命令仍需预检。compareSaved 可对照保存稿。
2. 用 `document_render({"id":"DOC","slideId":"S","snapshot":"SNAP","width":1280})` 取本机整页 PNG。省略 resource，或给具体图像资源 ID 取嵌入图片。宽高各不超过 4096。活动稿 compareSaved:true 可生成同页差异图，expectedRegion 填期望变更区域。关注字体回退、主题、外部资源和渲染限制。只能以 AST 确认内容。
3. `region` 传 snapshot、slideId 和 region，如 `{"x":0,"y":0,"width":914400,"height":914400}`。原点为页面左上，默认 EMU。像素坐标需同时传整页 pixelWidth 和 pixelHeight。按层级核实组、旋转、裁剪和合并主格。detail:true 可测量文字范围，注意 limitations。
4. `resources` 查资源和关系。`timing` 查作者定义的时序，用 detail 分页查节点。`playback` 使用当前 snapshot、页面、timeMs 与完整 history。时间从本次进入该页算起并扣除暂停。无操作传 []，否则按顺序提供 click、shapeClick 或 mediaBookmark 的 atMs 及相应 shapeId、bookmark。静态布局与播放状态分别报告。
5. `comparison` 默认对比最近保存稿，或通过 against 的 id 或 path 指定授权对照稿。续页带两侧 snapshot 和 baselineSnapshot，保留条件与 offset。需要样式核对时不能开启 ignoreStyles。
6. `delivery` 汇总交付问题，按 issueKind 细查字体、外部依赖、可访问性、包格式等。package-format 的 not-validated 表示未验证。保存后从 path 重读受影响页面、批注、母版引用、图表和备注，抽查无关页面。必要时重新渲染报出差异和未测项。

[指南](guide.md) · [字段](fields.md) · [工具参数](../common/tools.md)
