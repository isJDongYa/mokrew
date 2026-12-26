# 管理任务与多会话

同一台机器上可以开多个系统终端，分别跟进不同的 Agent。每个终端会记住自己的工作区、当前会话和草稿。操作前用 `mk st` 查看当前环境。

## 找到主会话和子任务

```sh
mk ss ls
mk ss tree
mk ss use 2
mk ss st
mk ss ct ls
```

`mk ss tree` 按主会话与子任务列出当前工作区的会话。用树中实际序号替换 2。`mk ss ct 1 3` 查看第 1 和第 3 轮。需要使用另一个工作区时，先用 `mk ws use` 选定它。

开第二个普通会话时，在新终端选择工作区，使用 `mk ss new` 准备一份新草稿。要让主 Agent 分工，直接在主会话中说明[子任务要求](subagents.md)，发送后用 `mk ss tree` 确认实际产生的子会话。

## 设置目标

先确认选择的是主会话，当前没有需要保留的草稿。以下示例沿用[命令行入门](cli.md)的练习工作区。

```sh
mk msg "检查季度合计和增长率，逐项标出单元格依据，列出无法确认的数据。"
mk ref ./零售销售分析.xlsx
mk goal set
mk msg
```

看到 `^goal` 后，运行 `mk msg send` 提交，命令会跟随目标检查和自动续跑。发送前改变主意，用 `mk goal unset` 去掉标记。这条命令保留正文和引用。

| 已经提交后 | 命令 |
| --- | --- |
| 看目标、进度和原因 | `mk goal show` |
| 暂停 | `mk goal pause` |
| 修改已有目标 | `mk goal edit "只核对季度合计，返回公式和原值"` |
| 继续暂停或阻塞的目标 | `mk goal resume` |
| 清除已提交的目标 | `mk goal clear` |

暂停状态下编辑后可以先核对再继续。目标执行中要追踪后续结果，用 `mk ss wait`。清除目标前先查看状态，历史记录会保留，已完成的文件操作也会保留。

## 选择补充还是排队

需要回到命令提示符时，先按 Esc 退出等待，再用 `mk ss st` 确认任务还在运行。以下两条消息会在不同时间交给 Agent。

```sh
mk msg steer "补充一下，金额沿用表中的百万元单位。"
mk msg queue "核对结束后，把结果整理成三行摘要。"
mk ss queue
```

`steer` 补充到当前轮次，`queue` 将新任务排到队尾。直接带正文时保留现有草稿，省略正文时使用普通草稿和引用。两种操作都在提交后立即返回。目标草稿与替换草稿需要使用 `mk msg send`。

列表中出现 `Q2` 时，可用 `mk ss queue move Q2 1` 把它提到队首。更多操作见[队列速查](reference.md)。停止本轮后，检查普通队列是否暂停，需要时用 `mk ss queue resume` 继续。

## 处理授权与提问

交互等待时，授权提示可按 Y 允许、N 拒绝。有多个选项时，按 T 切换对象，按 S 切换适用范围。先核对文件、目录或操作，尤其注意授权是否会扩展到工作区。

| 等待事项 | 先查看 | 下一步 |
| --- | --- | --- |
| 操作授权 | `mk ap pend` | 确认第一项后用 `mk ap allow 1` 或 `mk ap deny 1`。 |
| 可选提问 | `mk que ls` | `mk que ans 1` 回答第一组，或用 `mk que skip 1` 跳过。 |
| 工具必填信息 | `mk ss in ls` | `mk ss in accept 1 --from form.json` 提交表单。要拒绝，用 `mk ss in decline 1`。 |

`mk ss in ls` 也包括子任务中等待处理的输入。网页操作确认类请求需要先在网页上完成，再执行 `mk ss in accept 1`。处理完后，用 `mk ss wait` 跟进。

## 在终端让 Agent 开发扩展

在关联了文件夹的工作区里新建会话。下面用内置的 `growth` 技能准备一份[文本统计扩展](../growth/create.md)的开发草稿。

```sh
mk ss perm ask
mk msg "按内置示例创建 text.stats，统计字符数和行数。遇到同名目录先问我。自测后申请安装并启用，再实际调用工具验证。"
mk ref sk growth
mk msg
```

检查草稿后用 `mk msg send` 发送。安装前请核对目录、摘要和权限，只授权本次操作。

如果提示扩展变更已保存（JSON 状态为 `waiting-restart`），请先保存工作，再从启动运行端的入口重启。原会话会继续验证，用 `mk ss wait` 跟进即可，无需重复发送。

## 中断后先看结果

若显示「发送未确认」，先用 `mk ss st` 和 `mk ss ct` 核对，避免把任务重复提交。若最后一次模型请求失败且状态允许恢复，使用 `mk ss retry` 继续生成。工具结果不确定时，先检查实际文件。
