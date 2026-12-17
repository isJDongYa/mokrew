# PDF · 坐标、内容与渲染

## 定位

- `page` 读页面几何，space 为 page 时坐标相对于裁切、旋转后的页面，左下角为原点，单位 pt。user 为原生用户空间。用 coordinates.userToPage、pageToUser 对齐。measurePath 传 x、y 对，measureKind 可取 distance、perimeter、area。无标定时只报告纸面值。
- `{"scope":"selection","page":1,"point":[120,500],"intent":"text","space":"page"}` 查询点选候选。intent 必填，从 read、text、annotate、fill、design 选择其一。无需执行文件中嵌入的动作。按模式、层叠和裁剪核实实际目标。
- `paragraphs` 传 page 和 lastPage 查跨页语义，regions 为 body 时排除重复边栏，grouping 选 flow 或 lines。`tables` 用 tableId、tableRow、tableColumn 查物理表格，combineContinuations 可跨页关联。续表和阅读顺序属于派生结果，修改须回到原生目标。
- `layers` 查图层。text、objects 显式使用 layerMode 或 layerVisibility 时是只读查询。区分隐藏绘制和可见内容。`outline`、`attachments` 查书签和附件。`node` 支持 nodeId 或原样回传 handle。`object` 通过 objectNumber 和 generationNumber 查询，`content-stream` 可在 page 下用零起始的 streamIndex 区分重复引用。仅在 AST 查询内用 path 数组展开节点。修改后丢弃旧句柄。

## 视觉核对

`document_render({"id":"DOC","page":1,"imageMode":"page","snapshot":"SNAP","dpi":144,"background":"white"})`。指定 imageMode 或 resource 时回传同一来源的 content.snapshot。page 模式可用 rect 指定显示页上的 [左,下,右,上]。图像模式 encoded、decoded、placement 均从 objects 取 resourceId 传作 resource，placement 还要 occurrenceId。原编码、固有尺寸解码和包含周边内容的实例区域各有用途。不要用图像或像素推断文件中的文本、字段值或脱敏状态。

[指南](guide.md) · [选择器](fields.md) · [渲染字段](../common/tools.md)
