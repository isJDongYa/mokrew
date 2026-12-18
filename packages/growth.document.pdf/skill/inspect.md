# PDF · 坐标、内容与渲染

## 定位

- `page` 读页面几何，space 为 page 时坐标相对于裁切、旋转后的页面，左下角为原点，单位 pt。user 为原生用户空间。用 coordinates.userToPage、pageToUser 对齐。measurePath 传 x、y 对，measureKind 可取 distance、perimeter、area。无标定时只报告纸面值。工程测量读取 calibrated 和 coordinates。测绘视口读取 geospatial 中的坐标系、范围和各点，地理坐标按纬度、经度给出角度，投影坐标按东、北值给出。跨视口或标定无效时查看 reason，不能用纸面距离代替地面距离。
- `{"scope":"selection","page":1,"point":[120,500],"intent":"text","space":"page"}` 查询点选候选。intent 必填，从 read、text、annotate、fill、design 选择其一。无需执行文件中嵌入的动作。按模式、层叠和裁剪核实实际目标。
- `paragraphs` 传 page 和 lastPage 查跨页语义，regions 为 body 时排除重复边栏，grouping 选 flow 或 lines。`tables` 用 tableId、tableRow、tableColumn 查物理表格，combineContinuations 可跨页关联。续表和阅读顺序属于派生结果，修改须回到原生目标。
- `layers` 查图层。text、objects 显式使用 layerMode 或 layerVisibility 时是只读查询。区分隐藏绘制和可见内容。`outline`、`attachments` 查书签和附件。`node` 支持 nodeId 或原样回传 handle。`object` 通过 objectNumber 和 generationNumber 查询，`content-stream` 可在 page 下用零起始的 streamIndex 区分重复引用。仅在 AST 查询内用 path 数组展开节点。修改后丢弃旧句柄。

## 视觉核对

`document_render({"id":"DOC","page":1,"imageMode":"page","snapshot":"SNAP","dpi":144,"background":"white"})`。指定 imageMode 或 resource 时回传同一来源的 content.snapshot。page 模式可用 rect 指定显示页上的 [左,下,右,上]。图像模式 encoded、decoded、placement 均从 objects 取 resourceId 传作 resource，placement 还要 occurrenceId。原编码、固有尺寸解码和包含周边内容的实例区域各有用途。不要用图像或像素推断文件中的文本、字段值或脱敏状态。

按工作台“当前页转图片”设置导出单页 PNG 时，在上述 page 请求中加 `"pdfPageOutput":{"color":"gray","turn":90,"crop":[5,0,5,0],"printForms":true,"printComments":false}`，不传 rect、resource 或 occurrenceId。此时 dpi 为 36 到 600 的整数，默认 144。background 选 white（默认）或 transparent。对象内各项均可省略。color 选 sRGB（默认）或 gray，turn 按顺时针 0、90、180、270 度，crop 为转向前按左、上、右、下裁掉的点数，默认不旋转、不裁剪。表单外观和真实批注默认都输出。参数只影响本次导出。

要导出 JPEG 时，在同一个 pdfPageOutput 对象中加 `"imageFormat":"jpeg","quality":92`。JPEG 仅支持白色背景，品质取 1 到 100 的整数，默认 92。省略 imageFormat 即输出 PNG，此时不传 quality。

[指南](guide.md) · [选择器](fields.md) · [渲染字段](../common/tools.md)
