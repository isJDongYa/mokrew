# 从文件到可核验的编辑

## 选来源

1. 已有文档引用时沿用授权会话中的 id。活动稿可能尚未保存。只查保存稿时直接 `document_read({"path":"材料.docx"})`。不可把路径和 id 一起传。只有 path 时的查询不会取得可编辑的活动会话。目标检查使用 path。
2. 新建用 `document_create({"path":"报告.pptx","pptxInitialSlides":1})`。扩展名决定引擎，不覆盖。PPTX 可指定 0 页，其他格式省略 pptxInitialSlides。PDF 模板和恢复见 [PDF](../pdf/guide.md)。创建返回 path 和 version，需要编辑时再打开。
3. `document_open({"path":"报告.pptx"})` 或 `document_open({"resource":"资源ID"})`。保留返回的 id、format、path、version、mode。资源无本地路径时，保存须指定已授权的同格式新路径。不推测会话 ID，不把资源名当路径。
4. `document_read({"id":"活动ID"})` 先定位，再按格式缩小范围。用 document.id 和 document.revision 指向活动会话。content 是引擎的 AST 读视图。version 指向磁盘基线，snapshot、nodeRef、handle、cursor 与各自视图绑定。不要混用这些身份。缺失部分、截断、不可读和未计算要单独报告。若返回完整结果资源而非内联结果，优先用更小的范围重查。需要续读时只分页读取本次工具返回的 AST 结果资源，不要改读原始文档。

## 检查同一稿件的接收风险

DOCX、XLSX、PPTX 可用 `document_read({"id":"活动ID","review":{"stage":"save"}})` 查询当前 AST 的普通保存条件。只核磁盘稿时将 id 换成 path。检查请求不能同时带 word、xlsx、pptx、pdf、page 或 view。对照两份报告时先核 content.origin 的 source、binding、revision 和 version。换稿或换绑定后重新定位对象。

- 先看 content.targets 中由当前格式引擎给出的可选接收条件。将需要核对的条目原样放进 review.targets，可一次核对至多八个不同接收者。普通保存检查使用 purpose 为 `display` 的条件。未知版本、模拟结果、缺失字体和没有已知接收端的情况都不能推断为兼容。
- 单独检查可指定 stage 为 `inspect`、`display`、`calculate`、`print` 或 `copy`。前四种至多一个目标，副本检查恰好一个。打印目的用 `print`，副本目的用 `compatible-copy`，其他目的用 `display`。可按格式提供的 AST 对象引用传 review.object。viewId 只标识当前观察视图，不授予读取权限。
- 逐项核对 results 中的 local、recipient、checked、unchecked、issues 及 decisions。说明已查范围、未查范围和实际风险。即使本地写入安全，接收者再次保存仍可能有损失。工具不能替用户批准有损变换。检查自身不会生成副本或更新域、计算缓存与作者设置。

## 执行和核验

- 用最新节点和选择器复查目标。遵守只读、保护、加密、签名和会话授权。外部链接、宏、表单动作和嵌入对象不可自动执行。未经确认不覆盖其他文件、不移除保护或签名。没有调用权限时不转用终端、脚本或通用文件工具。
- `document_edit` 只选 command、edit、direction 之一，外层必须传 id 和最新 revision。Editor 修改 AST。多步相关操作在支持时使用单层批处理，一次核验整批。先验证范围、预期原文、受影响对象和依赖。PDF 用 previewOnly 预演 edit，PPTX 用 dryRun 预检 command。预演不会提交。
- 正式编辑可带非空 requestId，建议每次唯一且不超过 128 字符。只有同一会话、原 revision、同一操作的网络重试才复用。状态不明先按 id 复读。遇到版本、快照、引用、游标或预期值冲突，重新读内容、定位并重建变更，不能只换 revision。拒绝时检查错误字段、命令序号和权限，切勿绕过。
- 按 id 复读目标和应保持不变的相邻对象。检查公式、引用和样式，必要时再渲染。若需保存，用 `document_save({"id":"活动ID","revision":3,"path":"报告-修订.pptx"})`。写回原件只在用户授权时省略 path。出现外部修改冲突时保留活动稿并核对两版。不要用更换路径静默覆盖。
- 以实际返回的 path 单独调 document_read，重新取快照和节点，重复关键查询。比较内容、结构和相关依赖。需要时按保存稿渲染。说明保存位置、已核验范围、未保存或未验证部分。仅有内存回执、预览图或已有缓存时不能声称保存成功。

[返回](../SKILL.md) · [字段](tools.md)
