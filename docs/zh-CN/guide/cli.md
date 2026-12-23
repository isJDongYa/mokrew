# CLI 命令行

在系统终端使用 `mokrew` 或简写 `mk`。CLI 适合脚本、自动化和没有图形桌面的服务器。需要键盘交互时，可打开 [TUI 终端工作台](tui.md)。

![macOS 系统终端中的墨伴 CLI](../../assets/screenshots/zh-CN/cli.png)

## 启动运行端

`mk ver` 可以离线运行。用 `mk start` 启动本机后台运行端，再用 `mk st` 确认当前目标和状态。浏览器可以打开启动时打印的地址，请妥善保管此地址。

用 `mk prov ls --all` 查看提供商。首次连接时，运行 `mk prov link <提供商> --key-stdin`，通过标准输入传入密钥。自定义连接还需要 `--url`、`--protocol` 和 `--model`。详细参数见 `mk prov link --help`。

## 发送草稿

请使用自己列表中的序号，并把 `./brief.md` 换成已有文件。第一条消息发送成功后才创建会话。

```sh
mk ws ls
mk ws use 1
mk ss new
mk prov ls
mk prov use 1
mk ss mdl ls
mk ss mdl use 1
mk msg "请总结这份资料"
mk ref ./brief.md
mk msg send
```

用 `mk ss ls` 查看已有会话，`mk ss use 2` 切到第二项。用 `mk ss th ls` 查看思考档位，`mk ss th use 1` 选择档位。每个终端独立记住工作区、提供商、会话、列表序号和草稿。需要跨进程共用时，可设置相同的 `MOKREW_CLI_CONTEXT`。

## 跟踪执行进度

- `mk msg send` 会等待回复。按 Esc 或 Ctrl+C 退出等待时，运行端继续执行。用 `mk ss wait` 恢复等待，`mk ss stop` 停止本轮。
- `mk msg queue` 排队发送，`mk msg steer` 补充到当前轮次。两者提交后立即返回。省略正文时使用草稿和引用，直接带正文时保留现有草稿。
- `mk ss ct` 查看最后一轮。`mk ss ct 1 3` 查看指定轮次。用 `mk ss ct --tools --json` 查看工具输出预览，`mk ss ct --full --json` 查看完整执行记录。

## 用于脚本

添加 `--json` 输出结构化结果。管道和 JSON 模式不会弹出交互授权，请用 `mk ap pend` 检查并[处理请求](permissions.md)。草稿、目标和队列操作见[命令速查](reference.md)。

选中会话后，`mk ss ct --json` 会保留回复原文。macOS 用户还可以用系统自带的 `plutil` 单独提取最后一轮回复。

```sh
mk ss ct --json | plutil -extract 0.reply raw -
```

显式执行 `mk start` 后，退出桌面或 TUI 时服务仍会常驻。`mk stop` 停止本机服务并断开它持有的 SSH 连接。停止前请确认其他入口已不再使用。
