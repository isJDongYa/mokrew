# 在系统终端开始工作

在服务器、远程终端或脚本里，用 `mokrew`（简写 `mk`）可以完成一次完整的对话。这里从建立连接开始，先准备好一份能检查、能修改的草稿，再发给 Agent。

## 确认命令和运行端

在系统终端中执行以下命令。macOS 用户如果找不到 `mk`，先在墨伴的「工具」菜单安装命令行入口。Windows 和 Ubuntu 用户安装后重新打开终端。

```sh
mk ver
mk start
mk st
```

第一条离线显示版本。第二条让本机运行端常驻，已经在运行时会复用它。第三条查看当前连接和工作区。如果显示的是远端，请先确认任务确实要在那里执行。请妥善保管启动时显示的访问地址。

## 首次连接模型

用 `mk prov ls` 查看已保存的连接。已有可用连接可以跳到下一节。否则运行 `mk prov ls --all`，找到要连接的服务。以下示例适用于 Bash 和 Zsh，用自己列表中的序号替换 1。

```sh
printf '请输入模型服务的 API Key，完成后按回车\n'
read -rs MOKREW_KEY
printf '%s' "$MOKREW_KEY" | mk prov link 1 --key-stdin
unset MOKREW_KEY
```

这样密钥通过标准输入交给命令，无需把它写进脚本或命令历史。自定义服务的地址、协议和模型参数见 `mk prov link --help`。

## 选择工作区和模型

以「办公练习」为例。先进入存放文件的目录，运行 `mk ws ls`。如果尚未添加该目录，用 `mk ws add . --name 办公练习` 添加一次。

```sh
mk ws use 办公练习
mk ss new
mk prov ls
```

`mk ss new` 回到当前工作区的会话首页。以下示例假设要用第一项连接和第一项模型，运行时请按实际列表选择。

```sh
mk prov use 1
mk prov test
mk ss mdl ls
mk ss mdl use 1
mk ss perm ro
```

需要指定系统提示词时，在首次发送前运行 `mk sp ls`，然后用 `mk sp use 2` 选择第二项。已有会话只能查看绑定的提示词。可用 `mk ss th ls` 检查模型支持的思考档位。

## 准备草稿和引用

把[练习工作簿](../../assets/examples/zh-CN/retail-sales-performance.xlsx)放到该工作区，命名为「零售销售分析.xlsx」。如果使用自己的文件，请替换路径和要求。

```sh
mk msg "核对两个季度的销售额和增长率，列出计算依据。"
mk ref ./零售销售分析.xlsx
mk sk ls
mk ref sk document
mk msg
```

最后一条只查看草稿。应该能看到正文、一项 `file` 引用和一项 `skill` 引用。相对路径以选中的工作区为准。引用整个目录用 `mk ref ./资料`，如果路径包含空格就加引号。

用 `mk ref ls` 检查序号，`mk ref rm 1` 删去第一项引用。`mk msg "新的正文"` 保留引用，`mk msg clear` 会同时清空引用、目标标记和首页的提示词选择。

## 发送并取回结果

```sh
mk msg send
mk ss st
mk ss ct
```

首条消息提交成功后才会创建会话。`mk msg send` 会等候回答，`mk ss st` 显示会话进度，`mk ss ct` 取回最近一轮。核对练习表时，可以检查结果里是否有 1,740、2,000 和约 14.9%。

想持续推进一项任务，在发送前用 `mk goal set` 标记草稿。图中输入 `mk msg` 后可以看到 `^goal`，此时还没有提交。

![macOS 系统终端中查看草稿，正文上方已出现目标标记](../../assets/screenshots/zh-CN/cli.png)

## 离开与恢复

- Esc 或 Ctrl+C 退出等待，运行端仍会继续工作。`mk ss wait` 恢复等待，`mk ss stop` 停止本轮。
- 新终端里用 `mk ws ls`、`mk ws use`、`mk ss ls` 和 `mk ss use` 重新找到原会话。
- `mk stop` 会停止本机运行端并断开它持有的 SSH 连接。先确认其他会话和入口没有依赖它。

接着看[管理任务与多会话](cli-tasks.md)、[脚本与自动化](cli-automation.md)或[命令速查](reference.md)。
