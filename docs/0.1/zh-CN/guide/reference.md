# 命令速查

`mokrew` 与 `mk` 通用，命令的全称和简写可以混用。输入 `mk --help` 查分类，`mk ss --help` 查会话命令，`mk ss ct --help` 查单个操作的参数。下表的数字和 ID 都是示例。

## 运行端、工作区与会话

| 要做的事 | 命令 |
| --- | --- |
| 查看版本、本机和当前连接 | `mk ver`、`mk st` |
| 常驻运行端、停止本机运行端 | `mk start`、`mk stop` |
| 登录、无浏览器登录、退出账号 | `mk login`、`mk login --no-browser`、`mk logout` |
| 连接 SSH、切回本机 | `mk conn devbox`、`mk disc` |
| 进入终端工作台 | `mk tui` |
| 添加当前目录、查看与切换工作区 | `mk ws add .`、`mk ws ls`、`mk ws use 1` |
| 回到会话首页、搜索和切换会话 | `mk ss new`、`mk ss ls 关键词`、`mk ss use 2` |
| 查看主从关系、当前会话状态 | `mk ss tree`、`mk ss st` |
| 重命名会话、移动空会话 | `mk ss rename 新名称`、`mk ss move 2` |
| 归档、列出归档、只读查看、还原 | `mk ss shelve`、`mk arc ls`、`mk arc show 1`、`mk arc restore 1` |

## 模型与提示词

| 要做的事 | 命令 |
| --- | --- |
| 查看已连接的提供商、列出所有预设 | `mk prov ls`、`mk prov ls --all` |
| 连接提供商、选择、测试 | `mk prov link 1 --key-stdin`、`mk prov use 1`、`mk prov test` |
| 查看模型、选择模型 | `mk ss mdl ls`、`mk ss mdl use 1` |
| 查看和设置思考档位 | `mk ss th ls`、`mk ss th use 1` |
| 列出提示词、在会话首页选择 | `mk sp ls`、`mk sp use 2` |
| 查看当前提示词、原文、恢复默认 | `mk sp show`、`mk sp show --body`、`mk sp reset` |

## 草稿、引用与目标

| 要做的事 | 命令 |
| --- | --- |
| 查看草稿、写入正文、从标准输入读取 | `mk msg`、`mk msg "正文"`、`mk msg --from-stdin` |
| 引用文件或文件夹 | `mk ref ./报告.pdf`、`mk ref ./资料` |
| 列出并引用技能 | `mk sk ls`、`mk ref sk document` |
| 查看引用、移除第一项 | `mk ref ls`、`mk ref rm 1` |
| 标记为目标、取消标记 | `mk goal set`、`mk goal unset` |
| 发送草稿并等待回复 | `mk msg send` |
| 查看、修改已提交目标 | `mk goal show`、`mk goal edit "新的完整要求"` |
| 暂停、继续、清除目标 | `mk goal pause`、`mk goal resume`、`mk goal clear` |
| 载入上一轮消息、清空草稿 | `mk msg edit`、`mk msg clear` |

文件名或正文恰好与子命令同名时，加 `--` 分隔。例如 `mk msg -- send` 只把正文设为单词 send，`mk ref -- ls` 引用名为 ls 的文件。

## Growth 扩展

| 要做的事 | 命令 |
| --- | --- |
| 在草稿中选用内置的扩展开发技能 | `mk ref sk growth` |
| 检查扩展目录、列出各版本的状态 | `mk growth inspect ./text.stats`、`mk growth list` |
| 调用文本统计示例的公开操作 | `mk growth invoke text.stats measure '{"text":"墨伴"}'` |

从[会话里创建扩展](../growth/create.md)开始。手动安装、核对变更和测试方法见[调试与分发](../growth/publish.md)。

## 排队、补充与停止

| 要做的事 | 命令 |
| --- | --- |
| 排队、补充当前轮次 | `mk msg queue "下一项"`、`mk msg steer "补充要求"` |
| 查看队列、把第二项移到队首 | `mk ss queue`、`mk ss queue move Q2 1` |
| 改正文、将排队消息改为本轮补充 | `mk ss queue edit Q2 新内容`、`mk ss queue steer Q2` |
| 撤回到草稿、重新排队未送达的补充 | `mk ss queue withdraw S3`、`mk ss queue recover S3` |
| 移除单项、清空普通排队消息 | `mk ss queue rm Q2`、`mk ss queue clear` |
| 暂停或继续普通队列 | `mk ss queue pause`、`mk ss queue resume` |
| 继续等待、停止当前轮次 | `mk ss wait`、`mk ss stop` |

队列命令使用消息 ID，调整位置后 ID 保持不变。`mk ss queue clear` 会保留补充、目标和协作请求。

## 执行记录与结果

| 要做的事 | 命令 |
| --- | --- |
| 最近一轮、指定轮次、全部轮次列表 | `mk ss ct`、`mk ss ct 1 3`、`mk ss ct ls` |
| 工具输出预览、完整记录 | `mk ss ct --tools --json`、`mk ss ct --full --json` |
| 读取指定工具输出 | `mk ss output <资源ID>` |
| 从可恢复的失败步骤继续 | `mk ss retry` |

## 权限、表单与提问

| 要做的事 | 命令 |
| --- | --- |
| 查询权限、切换只读或授权模式 | `mk ss perm`、`mk ss perm ro`、`mk ss perm ask` |
| 查看请求、允许或拒绝第一项 | `mk ap pend`、`mk ap allow 1`、`mk ap deny 1` |
| 列出和撤销会话授权 | `mk ap ls`、`mk ap revoke 1` |
| 查看工作区授权 | `mk ap ls --scope workspace` |
| 查看待填信息、提交表单、拒绝 | `mk ss in ls`、`mk ss in accept 1 --from form.json`、`mk ss in decline 1` |
| 查看、回答、跳过一组提问 | `mk que ls`、`mk que ans 1`、`mk que skip 1` |

回答时用 `:g` 刷新、`:g 2` 切组、`:s` 跳过单题、`:send` 提交、`:skip` 跳过整组、`:q` 放弃未提交的内容。脚本可以用 `mk que ls --json` 取提问 ID，再用 `mk que ans <ID> --from answers.json` 按顺序提交答案。
