# 创建第一个 Growth

创建一个第三方扩展，同时提供公开操作、Agent 工具和视图。脚手架生成的操作在本地运行，无需模型或网络请求。

## 生成项目

先完成[构建与运行](../development/build.md)。在仓库根目录操作，选择尚不存在的目录名。运行端需要可用的 Node 26 来启动受限进程。下文使用 POSIX Shell 和 `mk`。从源码运行时，可将 `mk` 换成 `node dist/cli.js`。

```sh
npm run growth -- create ./calendar
npm run growth -- verify ./calendar
npm run growth -- pack ./calendar ./calendar.growth
npm run growth -- verify ./calendar.growth
```

目录名会成为 ID。`entry.mjs` 实现 `greet`，`growth.json` 声明操作、工具和视图，`package.json` 指定版本和入口。两次校验应显示相同的制品摘要。

## 安装并调用

必要时先用 `mk start` 启动本机运行端。用 `mk st` 核对目标，再执行 `mk growth inspect ./calendar.growth`。将后续命令中的 `<SHA-256>` 换成核对过的 `evidence` 值。使用下载的扩展时，需独立确认来源和摘要。

```sh
mk growth install ./calendar.growth --digest '<SHA-256>'
mk growth invoke calendar greet '{"name":"Mokrew"}'
mk growth list
```

调用应返回 `Hello, Mokrew`。在安装列表中查找 `calendar`。对应的 Agent 工具名为 `calendar_greet`，视图 ID 为 `hello`。

## 检查生命周期

停用再启用扩展，确认操作可以恢复。最后两条命令移除安装的测试版本，保留项目目录。

```sh
mk growth disable '<SHA-256>'
mk growth enable '<SHA-256>'
mk growth disable '<SHA-256>'
mk growth uninstall '<SHA-256>'
```

接下来可以[修改公开接口](contracts.md)，或[直接挂载开发目录](publish.md)。
