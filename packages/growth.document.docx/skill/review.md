# DOCX · 审阅、对象与交付

## 内容区域和审阅

- `stories` 枚举正文之外的文字区域。页眉、页脚、脚注、尾注、文本框分别使用返回的 storyId 读段或检索。先看 section 的继承和首页、奇偶页关系，勿把共用页眉当每页独立内容。
- `comments` 列举批注，指定 id 和 commentText 获取需要的正文。添加示例为 `{"kind":"word.addComment","startParagraphId":"P","startOffset":0,"endParagraphId":"P","endOffset":2,"text":"请复核","author":"审阅人"}`。使用真实获准的署名。复读锚点、回复链和解决状态。不要误把解决当删除。
- `revisions` 查修订。先对照 markup、original、final，区分已存在的更改和新更改。尊重跟踪状态。接受、拒绝、作者匿名化或比较合并先确认具体范围。引擎不允许跟踪时的操作应报告限制。不可自行关闭跟踪或写入内部比较计划。
- `bookmarks` 和 `fields` 核对引用目标、域代码和显示缓存。目录、交叉引用、页码、题注要在结构调整后检查。未刷新或外部依赖未解析时说明。`controls` 核对内容控件锁定和绑定，不能直接改显示文本来伪造底层值。

- `bibliography` 列出当前文档的书目样式与来源。按唯一来源标签传入 id，核对题名、机构或逐人读取作者。遇到 ambiguous 标记时不能按这个标签修改来源。用 `fields` 的 dependencies.sources 复核引文与书目依赖，分别检查已锁定和未锁定的缓存。

## 图文及交付检查

- `drawings` 定位浮动或行内对象，`resources` 获取图像资源 ID。`document_render({"id":"DOC","resource":"IMAGE"})` 仅核对该图。`charts` 支持按返回 ID 和从零开始的 plotIndex、seriesIndex 分析图表。`diagrams` 核对层级与关系，`equations` 查公式结构。保留无法安全编辑的嵌入内容。
- `fonts` 查字体，`digest` 比较文本、格式、结构、关系和语义。`page` 配合 page 页号和 `selection` 依赖当前桌面已经排版的正文。拿不到布局时不能声称页数或外观正确。普通段落查询无法代替版面验收。
- `package` 查看标准和部件，按 id 检查保留节点，dependencies 可列出外部依赖。仅通过该 AST 视图查结构。保存后按 path 重读正文目标、表格、必要的其他 story、引用、批注和资源。单独报告未测量的版式与未验证的外部资源。

[指南](guide.md) · [选择器参数](fields.md)
