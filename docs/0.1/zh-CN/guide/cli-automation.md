# 脚本与自动化

把 CLI 接入脚本时，先让脚本只做一件可检查的事，例如输出一份草稿。确认工作区、引用和模型无误后，再把发送步骤接进来。

## 给每个任务一个独立环境

每个终端会记住自己的选择。多个进程需要接续同一个任务时，设置相同的 `MOKREW_CLI_CONTEXT`。并行执行的不同任务请使用不同的值，避免切换到对方的草稿或会话。

以下命令适用于 Bash 或 Zsh。假设已按[入门指南](cli.md)添加「办公练习」并连接模型，工作区中有「零售销售分析.xlsx」。

```sh
export MOKREW_CLI_CONTEXT=quarter-report
mk ws use 办公练习
mk ss new
mk ss perm ro
mk msg --from-stdin <<'END'
核对季度销售额。
请列出原始数据的位置、合计和不一致的项目。
END
mk ref ./零售销售分析.xlsx
mk msg --json
```

最后一行会返回一份草稿。检查 `body` 是刚才的两行要求，`references` 中只有预期的工作簿。用 `mk prov ls --json` 找到提供商 ID，执行 `mk prov use <提供商ID>`。再用 `mk ss mdl ls --json` 查看该连接的模型，执行 `mk ss mdl use <模型ID>`。列表序号只适合当次查看后使用。

## 用脚本检查草稿

在上一步同一终端中运行下面的命令。它只检查草稿，没有模型请求。示例使用 Python 3 读取 JSON。

```sh
mk msg --json | python3 -c '
import json, sys
draft = json.load(sys.stdin)
files = [item["reference"] for item in draft.get("references", [])]
if len(files) != 1 or files[0].get("name") != "零售销售分析.xlsx":
    sys.exit("请核对引用")
print(draft["body"])
'
```

如果看到「请核对引用」，先用 `mk ref ls` 检查路径。对正式任务还应逐项核对主机、工作区和完整路径。

## 提交后核对状态

确认模型已选好，再执行 `mk msg send --json`。需要稍后处理普通任务时，也可选择 `mk msg queue --json` 提交到队尾。两种方式选一种即可。

管道或 JSON 模式下没有交互授权提示。先用 `mk ss st --json` 看状态。出现等待请求时，分别查看 `mk ap pend --json`、`mk ss in ls --json` 和 `mk que ls --json`。遇到需要判断的权限，交给人核对后再继续。

## 取出回答与工具输出

回到同一会话，等待完成后查看最后一轮。以下示例将第一条返回记录中的回答输出到终端，结果为空时提示检查任务。

```sh
mk ss ct --json | python3 -c '
import json, sys
turns = json.load(sys.stdin)
if not isinstance(turns, list) or not turns or not turns[0].get("reply"):
    sys.exit("尚未取得回答，请检查会话状态")
print(turns[0]["reply"])
'
```

只需工具预览时用 `mk ss ct --tools --json`。排查具体轮次时用 `mk ss ct 1 --full --json`。完整记录可能包含原文、路径和工具返回的数据，写入日志前先移除敏感内容。
