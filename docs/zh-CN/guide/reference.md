# 命令速查

用 `mk --help` 查看命令总览，`mk ss ct --help` 查看具体操作。全称和简写可以混用。请按自己的列表替换序号和 ID。

## 会话与执行结果

| 操作 | 完整命令 | 简写 |
| --- | --- | --- |
| 查看最后一轮 | `mokrew session content` | `mk ss ct` |
| 查看第一轮 | `mokrew session content 1` | `mk ss ct 1` |
| 搜索会话 | `mokrew session list 关键词` | `mk ss ls 关键词` |
| 查看会话树 | `mokrew session tree` | `mk ss tree` |
| 重命名会话 | `mokrew session rename 名称` | `mk ss rename 名称` |
| 更换空会话的工作区 | `mokrew session move 2` | `mk ss move 2` |
| 查看消息队列 | `mokrew session queue` | `mk ss queue` |
| 查看第一轮的完整记录 | `mokrew session content 1 --full --json` | `mk ss ct 1 --full --json` |
| 查看工具输出 | `mokrew session output <资源ID>` | `mk ss output <资源ID>` |
| 列出全部轮次 | `mokrew session content list` | `mk ss ct ls` |
| 查看当前会话状态 | `mokrew session status` | `mk ss st` |
| 切换到授权模式 | `mokrew session permission approval` | `mk ss perm ask` |

## 模型与提示词

| 操作 | 完整命令 | 简写 |
| --- | --- | --- |
| 列出提供商 | `mokrew provider list` | `mk prov ls` |
| 查看内置和已连接的提供商 | `mokrew provider list --all` | `mk prov ls --all` |
| 测试当前提供商 | `mokrew provider test` | `mk prov test` |
| 列出模型 | `mokrew session model list` | `mk ss mdl ls` |
| 列出思考档位 | `mokrew session thinking list` | `mk ss th ls` |
| 列出系统提示词 | `mokrew sysprompt list` | `mk sp ls` |
| 为新会话选择第二项 | `mokrew sysprompt use 2` | `mk sp use 2` |
| 查看当前系统提示词 | `mokrew sysprompt show` | `mk sp show` |
| 恢复默认系统提示词 | `mokrew sysprompt reset` | `mk sp reset` |

在会话首页运行 `mk sp ls` 查看列表，再用 `mk sp use 2` 选择第二项，也可以传名称或 ID。选择随当前终端和工作区的首页草稿保存。`mk sp reset` 恢复默认，保留草稿正文、引用和目标标记。`mk msg clear` 会清空整份草稿，包括系统提示词选择。

`mk sp show` 显示当前名称、语言和用途，`mk sp show --body` 查看变量替换前的原文。TUI 可在会话首页选择「系统提示词」，在「输入详情 → 系统提示词」查看原文。

首条消息发送成功后，会话绑定选定的系统提示词。已有会话只能查看，每轮继续读取绑定的提示词及其语言版本。要换用其他提示词，请用 `mk ss new` 返回首页，新草稿默认使用「默认助手」。如需创建或编辑系统提示词，可在会话中请 Agent 操作。

## 草稿、引用与目标

| 操作 | 完整命令 | 简写 |
| --- | --- | --- |
| 将上一条用户消息载入草稿 | `mokrew message edit` | `mk msg edit` |
| 把当前草稿加入队列，立即返回 | `mokrew message queue` | `mk msg queue` |
| 将草稿补充到运行中的轮次 | `mokrew message steer` | `mk msg steer` |
| 发送当前草稿 | `mokrew message send` | `mk msg send` |
| 移除第一条引用 | `mokrew reference remove 1` | `mk ref rm 1` |
| 列出待授权请求 | `mokrew approval pending` | `mk ap pend` |
| 回答提问 | `mokrew question answer` | `mk que ans` |
| 列出归档会话 | `mokrew archive list` | `mk arc ls` |
| 只读查看归档 | `mokrew archive show 1` | `mk arc show 1` |
| 查看会话工具输入 | `mokrew session input list` | `mk ss in ls` |

用 `mk msg edit` 载入上一条开轮消息和引用，再用 `mk msg 新正文` 修改。`mk msg send` 替换原轮次并重新执行，`mk msg clear` 取消编辑。任务运行期间，普通草稿可以用 `mk msg steer` 补充到当前轮次，用 `mk msg send` 排队等待下一轮。

`mk msg` 查看当前草稿，`mk ref ls` 查看引用，`mk sk ls` 列出可用技能。用 `mk ref sk 2` 或 `mk ref sk <技能ID>` 将技能加入草稿，作为发送后这一轮的必用技能。正文或文件名与子命令同名时，用 `--` 分隔。例如 `mk msg -- send` 将正文设为 `send`，`mk ref -- ls` 引用名为 `ls` 的文件。

`mk goal set` 给当前草稿加上 `^goal` 标记，可以先标记再写正文。发送前用 `mk goal unset` 取消标记，正文和引用都会保留。只有 `mk msg send` 才会提交目标，提交时需要正文。发送后 CLI 会跟随目标检查和自动续跑。可用 `mk goal show` 查看目标，`mk goal edit <目标>` 编辑，`mk goal clear` 清除已提交的目标。

## 队列与归档

用 `mk ss queue` 查看消息 ID，排序后 ID 保持不变。

| 操作 | 命令 |
| --- | --- |
| 修改正文，保留原位置和引用 | `mk ss queue edit Q2 检查剩余测试` |
| 移到队首 | `mk ss queue move Q2 1` |
| 改为补充当前轮次 | `mk ss queue steer Q2` |
| 撤回到 CLI 草稿 | `mk ss queue withdraw S3` |
| 移除一条消息 | `mk ss queue remove Q2` |
| 将未送达的补充重新排队 | `mk ss queue recover S3` |
| 暂停或继续普通队列 | `mk ss queue pause`、`mk ss queue resume` |
| 清空普通排队消息，保留补充、目标和协作请求 | `mk ss queue clear` |

`mk ss shelve` 归档当前会话，也可传入会话 ID 或 `mk ss ls` 显示的序号。`mk arc ls` 列出归档会话、所属工作区和归档时间。用 `mk arc restore <序号或ID>` 还原，`mk arc delete <序号或ID>` 永久删除。

## 回答提问

AI 可以用 `ask_user` 询问偏好，提问期间任务继续执行，也可以照常发送消息。每次提问是一组。组内每题都要回答或跳过，然后统一提交。不同组可以单独提交或整组跳过。整组跳过后不再提示，也不会触发新回复。任务进行中提交的回答会作为补充消息送入下一次模型请求，任务结束后提交则开始新一轮。提问不授予任何操作权限。

桌面和 Web 可以在输入框上方展开或收起提问，TUI 按 F7 打开、Esc 收起。切换提问组会保留已填写的内容。CLI 用 `mk que ls` 列出各组，用 `mk que ans` 开始作答。输入 `:g` 刷新列表，`:g 2` 切到第二组，`:s` 跳过单题，`:send` 提交整组，`:skip` 跳过整组，`:q` 退出并放弃未提交的内容。也可以直接用 `mk que skip 2` 跳过上次列表中的第二组。

脚本可以用 `mk que ls --json` 获取提问 ID，再用 `mk que ans <ID> --from answers.json` 按题目顺序一次提交整组。文件内容例如 `[{"selected":["研发团队"]},{"text":"包含下周计划"},null]`，其中 `null` 表示跳过该题。用 `--from -` 从标准输入读取。

授权和必填表单的处理见[数据与权限](permissions.md)。
