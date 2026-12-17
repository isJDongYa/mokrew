# PDF · 从原生文字到编辑

选择器为 `pdf`，结果直接在 `content`。省略选择器先看 overview。活动稿用 document.id 和 document.revision 调用工具，content.documentId、content.revision、nodeId 和 handle 属于内层 AST，不要互换。物理 page 从 1 开始。也可用 pageId 或唯一 label 定位。先查 capabilities、权限和签名状态。

## 示例 · 修改一行原生文字

示例目标在第一页首条文字。用 document_read 小批读取文字和编辑建议。目标未知时先 search，按页和命中范围缩小查询，按需续页。

```json
{"id":"DOC","pdf":{"scope":"text","page":1,"limit":1,"editHints":true}}
```

在 content.items 逐项核对 text、style、位置和可写性。选 editing.actions 中允许的操作，保留 edit 及嵌套 target 的全部字段，补齐 required。无合法目标时停止。下面用 document_edit 将完整的 “ALPHA 417” 改为 “ALPHA 4172”。TARGET 占位对象须整体换成本次命中的 editTarget，不能仅挑 operatorIndex 或重建目标。

```json
{"id":"DOC","revision":0,"edit":{"operation":"replaceText","pageNumber":1,"target":{"nodeId":"TARGET"},"text":"ALPHA 4172"}}
```

先在外层加 previewOnly:true，检查 content.canCompile、affectedPages、changes、blockers 和警告。需要候选页图像才另传 previewPage:1。含图结果可能转为完整结果资源，截断的预览不可当成完整 JSON。确认后去掉预演字段，以同一未变的 revision 正式提交。按 id 读回相邻字形、颜色和文字位置，渲染核对遮挡与对比度，保存后按 path 重查。预演不会保存。

## 扩大查询

`search` 加 query，支持大小写、整词和 normalize。默认全文。逐一核对 parts，部分字簇命中以 selection、selectionText 与 selectionAdjusted 识别完整引用。命中范围不能直接当编辑目标。通过 `text-sources` 区分原生、不可见、轮廓、图片和识别文本。保留 snapshot，带 nextCursor 作为 cursor 继续原查询，不能自增 offset。观察 unreadable、errors、coverage、emptyPages、complete，缺失结果不能推断内容不存在。

[文字、图片和页面](edit.md) · [批注、表单与输出](review.md) · [内容和对象](inspect.md) · [字段](fields.md) · [操作索引](commands.md) · [保存](../common/workflow.md)
