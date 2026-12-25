# 源码构建与运行

准备修改墨伴本身时，可以从源码构建完整的桌面应用和终端入口。只想开发第三方扩展时，使用[安装好的墨伴](../growth/first.md)就能创建和测试项目。

## 准备工具链

打开系统终端，进入墨伴源码根目录。这个目录里应能同时看到 `tree.json`、`package.json`、`package-lock.json` 和 `packages/`。如果你当前在 `text.stats` 目录，请先切到墨伴仓库。

使用 `.node-version` 指定的 Node.js 版本及其 npm。本地按当前机器的架构构建。支持 macOS（Apple 芯片 ARM64 或 Intel x64）、Windows x64、Linux x64（amd64）和 Linux ARM64（arm64）。macOS 还需安装 Xcode Command Line Tools。原生依赖可能需要对应平台的编译工具。

## 构建并启动桌面应用

首次构建时，依次执行以下命令。`npm ci` 会按锁文件重新安装依赖。若当前已有开发任务使用同一份依赖，请先等它结束。

```sh
npm ci
npm run build
npm run desktop
```

构建完成后，运行端位于 `dist/tree`。桌面窗口打开后，确认能展开会话树、打开工作区，并从「管理中心 → Growth 管理」查看已加载的扩展。

## 检查终端入口

在同一份源码的根目录再开一个系统终端，直接调用刚构建的命令行入口。这样可以避免误用电脑上已经安装的其他版本。

```sh
node dist/cli.js ver
node dist/cli.js --help
node dist/cli.js tui
```

前两条分别显示版本和帮助，第三条打开终端工作台。后续可以将[命令速查](../guide/reference.md)中的 `mk` 换为 `node dist/cli.js`。

## 修改与验证

先按[项目结构](structure.md)找到要修改的模块。修改后运行类型检查，重新构建，再运行相关测试。例如，修改扩展安装逻辑后可以执行以下命令。

```sh
npm run typecheck
npm run build
node --test tests/growth-installation.test.mjs
```

切换构建前，先保存工作并结束仍在运行的任务。重新打开应用，按修改涉及的入口检查结果。准备提交时，继续阅读[参与贡献与版本管理](contribute.md)。
