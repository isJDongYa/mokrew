# 构建与运行

从同一份源码构建完整的桌面应用和终端命令。请在仓库根目录执行命令，让各工作区正确解析依赖。

## 准备工具链

使用 `.node-version` 指定的 Node.js 版本及其 npm。构建目标为 Apple 芯片的 macOS、Windows x64 和 Linux x64。macOS 还需安装 Xcode Command Line Tools。原生依赖可能需要对应平台的编译工具。

## 运行应用

```sh
npm ci
npm run build
npm run desktop
```

`npm ci` 按锁文件重新安装依赖。构建后运行端位于 `dist/tree`。启动桌面版，确认会话树与工作区可以打开。

## 检查终端入口

在同一份源码下执行 `node dist/cli.js ver` 和 `node dist/cli.js --help`，用 `node dist/cli.js tui` 打开终端工作台。没有安装全局命令时，将[命令速查](../guide/reference.md)中的 `mk` 换为 `node dist/cli.js`。

## 修改与验证

根据[项目结构](architecture.md)找到负责该功能的包，修改后重新构建。运行 `npm run typecheck` 和对应包的测试。如果有旧运行端正在执行任务，请先完成工作并退出，再切换构建。
