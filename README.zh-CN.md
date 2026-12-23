<h1 align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="docs/assets/brand/zh-cn-paper.svg">
    <img width="172" src="docs/assets/brand/zh-cn-ink.svg" alt="墨伴 Mokrew">
  </picture>
</h1>

<p align="center"><strong>同一个工作空间，人与 Agent 共同创作。</strong></p>

<p align="center">
  <a href="package.json"><img src="docs/assets/brand/version.svg" alt="源码版本 0.5.0"></a>
  <a href="LICENSE.zh-CN"><img src="docs/assets/brand/license.svg" alt="Mokrew License 1.0"></a>
  <a href=".github/workflows/build.yml"><img src="docs/assets/brand/build.svg" alt="GitHub Actions 构建流程"></a>
  <a href="docs/zh-CN/guide/start.md"><img src="docs/assets/brand/platforms.svg" alt="macOS、Windows 和 Linux"></a>
</p>

<p align="center">
  <a href="README.md" lang="en">English</a> · <strong>简体中文</strong>
</p>

<p align="center">
  <a href="https://mokrew.com/?lang=zh-CN">官网</a> ·
  <a href="https://mokrew.com/?lang=zh-CN#download">下载</a> ·
  <a href="docs/zh-CN/README.md">使用指南</a> ·
  <a href="docs/zh-CN/development/build.md">开发者指南</a> ·
  <a href="https://github.com/isJDongYa/seed-growth-tree">架构设计</a>
</p>

![墨伴桌面工作台，会话树、Agent 对话与正在审阅的 PDF 并排显示](docs/assets/screenshots/zh-CN/desktop.png)

## 为什么选择墨伴

墨伴 Mokrew 将 AI 办公与 AI 编程带到同一个工作空间。对话就在文件旁边，你可以跟随 Agent 的编辑过程，随时接手，继续打磨细节。

- **共同原生编辑。** 你和 Agent 直接编辑同一份文档、表格、演示或 PDF。
- **保留创作上下文。** 将文件、目录或选区带入会话，对照每一次讨论查看改动。
- **自由选择工作环境。** 从桌面到浏览器，从系统终端到 SSH 远程工作空间，按任务选择入口。

## AI 办公与原生引擎

墨伴自研文档、表格、演示和 PDF 四款引擎。段落与表格、公式与图表、幻灯片版式和 PDF 批注，都可以在原文件中直接编辑。Agent 完成修改后，你可以在同一份文件上继续创作。

![表格引擎中并排显示的会话详情与工作簿](docs/assets/screenshots/zh-CN/excel.png)

[文档](docs/assets/screenshots/zh-CN/word.png) · [表格](docs/assets/screenshots/zh-CN/excel.png) · [演示](docs/assets/screenshots/zh-CN/powerpoint.png) · [PDF](docs/assets/screenshots/zh-CN/pdf.png) · [原生编辑指南](docs/zh-CN/guide/office.md)

## AI 编程与工作空间

代码、差异和会话并排呈现。与 Agent 协作完成跨文件修改，逐处审阅变更，亲手调整选中的代码，再用内置终端验证结果。

![墨伴编程会话与代码差异审阅](docs/assets/screenshots/zh-CN/code.png)

## 在没有图形桌面的环境中工作

| 入口 | 适用场景 |
| --- | --- |
| [CLI 命令行](docs/zh-CN/guide/cli.md) | 在无图形界面的机器上用脚本驱动 Agent，读取结构化结果。 |
| [TUI 终端工作台](docs/zh-CN/guide/tui.md) | 在系统终端里通过键盘切换会话、处理授权、随时补充要求。 |
| [SSH 远程连接](docs/zh-CN/guide/remote.md) | 从本机连接远端运行端，在工作空间所在的主机上访问文件、调用工具并执行任务。 |

<details>
<summary>查看 CLI、TUI 与远程工作空间实机截图</summary>

![系统终端中的 CLI](docs/assets/screenshots/zh-CN/cli.png)

![系统终端中的 TUI](docs/assets/screenshots/zh-CN/tui.png)

![通过 SSH 连接的远程工作空间](docs/assets/screenshots/zh-CN/remote.png)

</details>

## 快速开始

1. [选择适合你平台的安装包](https://mokrew.com/?lang=zh-CN#download)，或[从源码构建墨伴](docs/zh-CN/development/build.md)。
2. 打开一个文件夹作为工作区，在设置中连接模型提供商。
3. 新建会话，选择模型，设置 Agent 可用的权限。

[第一次使用](docs/zh-CN/guide/start.md) · [全部指南](docs/zh-CN/README.md) · [常见问题](docs/zh-CN/guide/faq.md)

## 数据与权限

每个会话都可以选择只读、授权或完全模式。选定的模型提供商可能收到请求中使用的内容。处理敏感文件前，请核对任务所在的主机和扩展权限。[了解数据与权限](docs/zh-CN/guide/permissions.md)

## 架构设计

墨伴采用 **Seed · Growth · Tree** 架构。Seed 负责启动，Growth 声明提供和依赖的能力，Tree 管理这些组件的组合与生命周期。[了解墨伴的实现](docs/zh-CN/development/architecture.md) · [查看独立架构仓库](https://github.com/isJDongYa/seed-growth-tree)

## Growth 扩展

Growth 是墨伴的扩展单元。第三方开发者可以为 Agent 添加工具、为工作台创建视图，或接入新的模型协议。[创建第一个 Growth](docs/zh-CN/growth/create.md) · [接口与权限](docs/zh-CN/growth/contracts.md)

## 开发与贡献

[构建与运行](docs/zh-CN/development/build.md) · [项目结构](docs/zh-CN/development/architecture.md) · [贡献指南](CONTRIBUTING.md)

## 许可与版权

© 2026 陈建东。本版本中墨伴的自有部分适用 [Mokrew License 1.0](LICENSE.zh-CN)。个人非商业使用免费，商业使用须事先取得授权。第三方材料保留各自条款。

[英文许可](LICENSE) · [版权与来源](NOTICE) · [商业授权条款](LICENSES/commercial/Commercial-Grants.zh-CN.txt) · [授权联系](mailto:jidon.j.chen@gmail.com) · [官方仓库](https://github.com/isJDongYa/mokrew)
