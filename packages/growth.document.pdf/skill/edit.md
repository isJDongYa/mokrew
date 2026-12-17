# PDF · 页内编辑和页面组织

`document_edit.edit` 只用 operation，不再并传 kind 或 command。以下都要传外层 id、revision。保留同版 target 的原始引用和偏移。必要时用 `{"operation":"batch","edits":[…]}` 提交 1 至 1000 条非嵌套操作，先预演整批。使用 command 时才用 pdf. 前缀，PDF 编辑预演只支持 edit。

## 文字和 OCR

- text 可加 glyphDetails、fontDiagnostics。按字形簇、文字操作数、字体编码及 editing.constraints.legalOffsets 判断能否拆分，避免切断连字。字节偏移、UTF-16 偏移、页面坐标不可混用。旋转、透明、暗底白字、图片底和混合样式都应检查局部图与前后文本。
- replaceText 的 flow 可用 inline 续排或 preserve-position 保留后续字形位置。目标来自当前 AST。超出宽度、字体缺字、跨流、共享表单实例或裁剪时先看引擎限制。setTextStyle、clearTextStyle、replaceTextWithFont、reflowTextBlock、setTextBlockGeometry 仅用于支持的目标。不能用白块覆盖后叠字冒充原文替换。
- `ocr-candidates` 分页查看本机候选，candidateId 指向该轮建议。无可靠文字层时说明识别范围和不确定性。经核对后按引擎允许的页面、候选和位置写 writeOcrTextLayer 或 writeOcrEditableBlocks。editOcrBlock 需要 pageNumber、blockRef、text。重查 text-sources、search 和版面，区分隐藏文本层与可编辑块。不能用截图转写替代 AST，候选未写入前不计入正文。

## 图像、对象和页面

- `objects` 按页检查绘制次序、资源、实例、formPath 和可用操作。只改单次放置用 replaceImageOccurrence。修改共享定义前必须确认所有出现位置，收集同版 documentId、revision、objectNumber、generationNumber 和全部 instanceKey 组成 expectedInstances。影响范围不全时不可用 replaceImageDefinition。
- 单页旋转示例 `{"operation":"setPageGeometry","pageNumber":1,"rotationDelta":90}`。rotation 和 rotationDelta 互斥。裁切框和媒体框影响显示区域。transformPageContent 使用正 scale、默认页面坐标 dx、dy，连同批注、表单及本地目的地变换，页面框保持原值。
- `{"operation":"duplicatePage","pageNumber":1,"position":2}`。批处理中优先按稳定 pageId 跟踪页面。导入时 source 指向同一授权会话中的另一份 PDF，活动稿传 id、kind 为 active 及 revision，保存稿传 id、kind 为 saved 及 version。复读页序、标签、目录、链接、字段和引用。删除及仅保留选页需确认内容损失。

[指南](guide.md) · [编辑字段](../common/edit.md) · [操作索引](commands.md)
