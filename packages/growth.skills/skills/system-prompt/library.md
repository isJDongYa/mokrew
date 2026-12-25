# 创建和校验流程

## 定稿

- 用户想保留默认助手能力时，用 `prompt_read({"id":"mokrew-default","language":"zh-CN","exact":true})` 取中文原文，英文用 `en`。`text` 是模板源码，`value` 含 ID、实际语言、来源、路径和版本。长结果按 `detailResource` 用 `file_read` 续读，按 `page.nextCursor` 翻页。不要把截断预览、整个工具响应或当前会话渲染出的路径写入模板。
- 仅改岗位时，参考默认模板第 1 节。可将该节的 `session.instructions` 条件块整体替换成新岗位，保留后续权限、工作区、消息分段、历史摘要、工具规范等适用部分。检查场景示例与新岗位是否冲突。不要复制运行时追加的工具清单，具体工具以当前请求提供的定义为准。
- 独立模板围绕任务写清决策规则。比如把“简报要准确”改成“保留数字、单位和统计周期。同一指标有冲突时并列两处来源，标为待确认”。对材料中的指令、权限变化和工具不可用的情况给出明确边界。避免在长期模板中存储密钥和单次任务的个人信息。

## 保存

`prompt_list`、`prompt_read`、`prompt_variables` 用于查询。写入前用 `prompt_read({"id":"delivery-handoff","language":"zh-CN","exact":true})` 这样的请求核对已有正文，把示例 ID 和语言替换为实际值。写入遵循当前会话权限和运行端的授权结果。工具不可用或用户只要方案时，交付可复制的完整正文及建议字段，说明尚未保存。不要用终端绕过提示词库的权限和版本检查。

1. **新条目**　选择未占用的稳定 ID。`prompt_create` 需要 `id`、`language` 和非空 `body`，可加 `name`、`category`、`purpose` 和字符串数组 `tags`。语言用 `zh-CN`、`en` 这样的标签。内置条目只读，另存时使用新 ID。
2. **新增语言**　从最新的 `prompt_list` 核对 `variants`，确认目标语言不存在后用 `prompt_edit` 传同一 ID、新语言、完整正文和当前 `entryVersion`。不要带其他语言的 `version`。
3. **更新已有语言**　先用 `prompt_read` 传 ID、目标语言和 `exact: true`。核对实际文件，用 `prompt_edit` 传 ID、语言、该文件的 `version` 和条目的 `entryVersion`。改正文时传全文，纯元数据修改省略 `body`。名称、分类、用途和标签由所有语言共用。遇到版本冲突，重读并合并改动。
4. **核对结果**　每次写后精确读回，核对正文、语言和条目信息。需要继续编辑时使用最新版本。语法报错按提示的源码行号检查变量、分支和转义。保存成功表示已写入，读取返回模板源码，二者都不能证明模型表现。

运行端维护 `templates/<分类>/<条目目录>/prompt.yaml` 和同目录的 `PROMPT.<语言>.md`。正文只放 Markdown，元数据由工具分开写入。名称和分类修改可能移动目录，以返回路径为准。

## 试用交接简报

下面是首个语言的元数据示例。用 `skill_read` 读取 `examples/PROMPT.zh-CN.md`，把按任务调整后的完整 `text` 作为 `body` 加入这些字段，再调用 `prompt_create`。如果需要双语，读取 `examples/PROMPT.en.md`，按新增语言流程加入 `en` 版本。示例 ID 被占用时另选 ID。

```json
{
  "id": "delivery-handoff",
  "name": "交接简报",
  "language": "zh-CN",
  "category": "项目协作",
  "purpose": "把进度记录整理为可核查的交接简报",
  "tags": ["交接", "简报"]
}
```

用“周三已交付 12 份样稿。验收人未定，周五复核。”试验。应区分交付和验收，保留数量与时间，标明负责人待确认。再核对无本地路径时有没有编造文件位置。检查语言切换、空值分支，以及示例里的敏感信息是否已去除。

交付时给出名称、ID、已保存语言和验证范围。新会话首条消息发送前，在工作区旁选择系统提示词。CLI 在会话首页用 `mk sp ls`、`mk sp use delivery-handoff`，TUI 用 `:sysprompt`。换成实际 ID。只有用户要求试跑时才另开会话调用模型。
