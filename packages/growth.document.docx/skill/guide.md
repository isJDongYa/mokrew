# DOCX · 定位与修改正文

`document_read` 的选择器叫 `word`。读 `content.word`。省略 word 先看有限概览、标题和首批正文，`firstEditablePosition` 只提示起点，不代表完整正文。用 `overview` 列出节和版式，用 `outline` 找章节，`body` 读段落及表格块，`section` 加 id 看节属性。需要连续阅读、表头关联、链接和注释用 `readingOrder`。preview 可能截断，用 `paragraph` 加 id 获取全文、runs 和精确位置。

## 示例 · 只改指定命中

用 document_read 在活动稿搜索。query 是忽略大小写的字面文本。先核对 storyId、段前后文、表格位置和命中数量。

```json
{"id":"DOC","word":{"scope":"search","query":"417","limit":10}}
```

从 `content.word.items` 选 replacementCandidate 与 editableBoundary 均允许的命中，再按 paragraphId 复读原段。startOffset 含起点，endOffset 不含末端，单位是 UTF-16 码元。不要用字节、字素数或页内坐标。保留返回的 expectedText，若有 target 要一同核对。以段落 “ALPHA 417” 中的命中为例，用 document_edit 提交。

```json
{"id":"DOC","revision":0,"command":{"kind":"word.replaceFoundRanges","ranges":[{"paragraphId":"PARA","startOffset":6,"endOffset":9,"expectedText":"417","target":{"kind":"paragraph","storyId":"word:story:body"}}],"replacement":"4172"}}
```

读回该段与相邻段，核对文本、混合字体、链接和修订，保存后按路径重新搜索。多处替换只传确认过的非重叠范围。跨段、域、受保护位置及复杂对象先检查边界。

## 分页和身份

- 普通列表每次最多 100 项，paragraph 每次最多 8000 个 UTF-16 码元。优先沿用返回的 continuation 或 nextCursor，原查询保持不变。cursor 与 offset 互斥。仅有 nextOffset 时用该值续读，不能切开代理对。遇超时或超限可缩小 limit 和范围。
- storyId 限定同一文字区域。搜索全部区域可设 "*"。reviewMode 默认 markup，original 和 final 的坐标只用于对应视图。编辑回到 markup 重新定位。正文按 ID 读段得到的 nodeRef 只在同一文档和版本有效。

[编辑配方](edit.md) · [版式与审阅](review.md) · [全部字段](fields.md) · [命令索引](commands.md) · [保存](../common/workflow.md)
