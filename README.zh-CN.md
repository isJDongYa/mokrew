<h1 align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="docs/0.1.0/assets/brand/zh-cn-paper.svg">
    <img width="172" src="docs/0.1.0/assets/brand/zh-cn-ink.svg" alt="墨伴 Mokrew">
  </picture>
</h1>

<p align="center"><strong>墨伴 Mokrew · 与 Agent 共同创作的 AI 工作台</strong></p>

<p align="center">
  <a href="package.json"><img src="docs/0.1.0/assets/brand/version.svg" alt="源码版本 0.1.0"></a>
  <a href="LICENSE.zh-CN"><img src="docs/0.1.0/assets/brand/license.svg" alt="Mokrew License 1.0"></a>
  <a href=".github/workflows/build.yml"><img src="docs/0.1.0/assets/brand/build.svg" alt="GitHub Actions 构建流程"></a>
  <a href="docs/0.1.0/zh-CN/guide/start.md"><img src="docs/0.1.0/assets/brand/platforms.svg" alt="macOS、Windows 和 Linux"></a>
</p>

<p align="center">
  <a href="README.md" lang="en">English</a> · <strong>简体中文</strong>
</p>

<p align="center">
  <a href="https://mokrew.com/?lang=zh-CN">官网</a> ·
  <a href="https://mokrew.com/?lang=zh-CN#download">下载</a> ·
  <a href="docs/0.1.0/zh-CN/README.md">使用指南</a> ·
  <a href="docs/0.1.0/zh-CN/development/architecture.md">开发者指南</a> ·
  <a href="https://github.com/isJDongYa/seed-growth-tree">架构设计</a>
</p>

## 人与 Agent，共享一个工作空间

在墨伴，**AI 办公与 AI 编程** 共享同一个工作台。会话、文件、代码与终端可以自由排布。让对话紧邻正在编辑的内容，你就能对照原文跟进 Agent 的工作，随时接手修改。

<p align="center">
  <picture>
    <source media="(max-width: 640px)" srcset="docs/0.1.0/assets/screenshots/zh-CN/workspace-portrait.png">
    <img src="docs/0.1.0/assets/screenshots/zh-CN/workspace.png" alt="墨伴深色工作台中，Agent 正在核对资料，旁边打开了路线图和终端">
  </picture>
</p>

- **共享上下文。** 把文件、目录或选中的代码带入会话。从执行记录中，你能追溯 Agent 读过的资料和做过的修改。
- **多个 Agent 分工协作。** 在独立会话里并行推进任务，让不同的 Agent 交换结果。也可以让主 Agent 拆分任务，交给子 Agent 分头处理，再汇总成果。
- **围绕目标持续推进。** 设定完成条件后，墨伴逐轮检查结果，Agent 可以继续处理未完成的事项。你随时可以补充要求、暂停任务或调整方向。

[工作台布局](docs/0.1.0/zh-CN/guide/workspace.md) · [多会话协作](docs/0.1.0/zh-CN/guide/agents.md) · [子 Agent](docs/0.1.0/zh-CN/guide/subagents.md) · [设置与跟进目标](docs/0.1.0/zh-CN/guide/goals.md)

## AI 办公，人与 Agent 共同原生编辑

**墨伴自研文档、表格、演示和 PDF 四款编辑引擎。** 你和 Agent 直接在同一份文件中工作。Agent 写下的段落可以继续排版，生成的公式可以逐项核对，编排好的幻灯片也可以逐个元素调整。

![墨伴文档引擎，左侧是与 Agent 修订摘要的会话，右侧是可直接编辑的文档、表格与格式工具栏](docs/0.1.0/assets/screenshots/zh-CN/office-word.png)

| 格式 | 原生编辑能力 |
| --- | --- |
| [DOCX](docs/0.1.0/zh-CN/guide/docx.md) | **文档**　从构思提纲到推敲措辞，与 Agent 反复打磨正文，再统一标题样式、调整段落与表格分页。 |
| [XLSX](docs/0.1.0/zh-CN/guide/xlsx.md) | **表格**　让 Agent 整理数据、编写公式、生成图表。沿着单元格引用追溯计算依据，核对每一个结果。 |
| [PPTX](docs/0.1.0/zh-CN/guide/pptx.md) | **演示**　与 Agent 梳理叙事、编排页面。文字、图形与图表都能独立调整，讲稿留在演讲者备注中。 |
| [PDF](docs/0.1.0/zh-CN/guide/pdf.md) | **阅读与批注**　让 Agent 检索全文、定位出处。回到原页核对内容，修改文字、填写表单、添加高亮与批注。 |

<details>
<summary>查看表格、演示与 PDF 的实机画面</summary>

**表格 · 公式与图表**

![墨伴表格引擎，Agent 的计算说明与工作簿中的公式栏、数据和图表并排显示](docs/0.1.0/assets/screenshots/zh-CN/office-excel.png)

**演示 · 页面与讲稿**

![墨伴演示引擎，Agent 的讲解建议与带有图表的幻灯片并排显示](docs/0.1.0/assets/screenshots/zh-CN/office-powerpoint.png)

**PDF · 检索与核对**

![墨伴 PDF 引擎，左侧回答标明数据出处，右侧打开对应的 PDF 原页](docs/0.1.0/assets/screenshots/zh-CN/office-pdf.png)

</details>

> [!WARNING]
> **使用前请备份原始文档及相关数据，避免数据丢失。** DOCX、XLSX、PPTX 和 PDF 引擎尚未完成与其他办公软件的全面兼容性验证。建议先编辑副本，交付或替换原件前用原软件重新打开并核对。[保存、核对与恢复](docs/0.1.0/zh-CN/guide/saving.md)

## AI 编程，从理解代码到交付改动

你和 Agent 面对同一份代码，使用同一套开发环境。从追踪一个函数的调用路径，到跨文件实现功能、运行测试，整个过程都能在工作台里完成。

![墨伴编程工作台，Agent 的验证结论、测试源码与内置终端的运行结果同时可见](docs/0.1.0/assets/screenshots/zh-CN/coding-verify.png)

1. **理解项目。** 选中代码，或把相关目录交给 Agent。沿着依赖关系找到受影响的模块，明确改动范围和需要保留的行为。
2. **协作开发。** 让 Agent 跨文件修改实现、补充测试。你可以在编辑器里接着写，也可以在会话中调整方案。
3. **验证改动。** 在[内置终端](docs/0.1.0/assets/screenshots/zh-CN/terminal.png)使用项目原有的工具链构建、运行和测试。遇到失败时，把输出带回原会话，和 Agent 一起定位原因。

<details>
<summary>查看 Agent 理解项目与协作开发的实机画面</summary>

**理解项目**

![左侧是项目目录，中间是 Agent 查找调用路径的记录，右侧打开了对应的入口代码](docs/0.1.0/assets/screenshots/zh-CN/coding-explore.png)

**协作开发**

![Agent 修改实现和测试，编辑器与终端展示修改后的代码和变更内容](docs/0.1.0/assets/screenshots/zh-CN/coding-edit.png)

</details>

## 在终端和远程主机上工作

没有图形桌面时，直接在系统终端使用墨伴。项目部署在另一台机器上时，可以从本机连接过去，沿用远端的文件、工具链和算力。

**[CLI 命令行](docs/0.1.0/zh-CN/guide/cli.md)**　把 Agent 接入自动化流程。在脚本里发起任务、跟踪进度，将结构化结果交给下一步处理。

**[TUI 终端工作台](docs/0.1.0/zh-CN/guide/tui.md)**　通过 SSH 登录服务器后，仍能与 Agent 连续对话。用键盘切换工作区和会话，补充要求、处理授权、查看执行记录。

**[SSH 远程连接](docs/0.1.0/zh-CN/guide/remote.md)**　从本机桌面端、CLI 或 TUI 连接已安装墨伴的远程主机。你在本地操作，Agent 在远端读写文件、运行命令。

<details>
<summary>查看 CLI、TUI 与远程工作区的实机画面</summary>

![在 macOS 系统终端中使用墨伴 CLI 选择会话、设置权限和目标](docs/0.1.0/assets/screenshots/zh-CN/cli.png)

![在 macOS 系统终端中使用墨伴 TUI 切换会话](docs/0.1.0/assets/screenshots/zh-CN/tui.png)

![墨伴工作台已通过 SSH 连接远程主机，显示远端会话和工作簿](docs/0.1.0/assets/screenshots/zh-CN/remote.png)

</details>

## 快速开始

1. [下载墨伴](https://mokrew.com/?lang=zh-CN#download)，选择适用于 macOS、Windows 或 Linux 的安装包。
2. 在「设置 → 模型提供商」连接模型服务，填写访问凭据并测试连接。需要 Agent 编辑文件或执行命令时，选择支持工具调用的模型。
3. 在会话树中点击「添加工作区」，选择存放资料或代码的文件夹，在其中新建会话。

在消息框输入 `@` 引用文件，`@@` 引用目录，`/` 选择技能。输入 `^` 打开指令菜单，选择 `^goal` 可以为当前任务设定目标。选好后写下要求，发送给 Agent。

[第一次对话](docs/0.1.0/zh-CN/guide/start.md) · [办公练习文件](docs/0.1.0/zh-CN/guide/office.md) · [编程与终端](docs/0.1.0/zh-CN/guide/coding.md) · [常见问题](docs/0.1.0/zh-CN/guide/faq.md)

## 数据与权限

每个会话可以单独选择权限。用「只读」了解资料和代码，切到「授权」逐项确认需要批准的操作。选择「完全」会扩大 Agent 可执行的操作范围。安装或更新 Growth 扩展仍需单独确认。

发送消息后，正文、引用内容和工具返回的结果可能发往你配置的模型服务。处理敏感资料前，请核对当前主机、模型服务和授权范围。[了解数据与权限](docs/0.1.0/zh-CN/guide/permissions.md)

## 架构设计

墨伴采用 **Seed · Growth · Tree** 架构。开发者可以独立实现一项能力，使用者决定在哪台主机启用它、采用哪个版本、允许它使用哪些资源。

- **Seed** 负责本地启动、授权核验和变更确认。
- **Growth** 是可以独立开发、组合和替换的功能单元，通过 Trait 声明它提供和依赖的能力。
- **Tree** 将选定的组件组合成一套可独立运行的软件，管理这些组件的生命周期。

[墨伴的架构与设计理念](docs/0.1.0/zh-CN/development/architecture.md) · [Seed · Growth · Tree 独立架构仓库](https://github.com/isJDongYa/seed-growth-tree)

## 技能、MCP 与 Growth 扩展

经常使用的操作流程可以请 Agent 保存成[自定义技能](docs/0.1.0/zh-CN/guide/settings.md)。要访问已有的业务系统，可以让 Agent 按接入说明配置 [MCP 服务](docs/0.1.0/zh-CN/guide/mcp.md)，由你完成登录与授权。

想增加工具、工作台面板或模型协议，可以直接在安装好的墨伴里开发 **Growth 扩展**。在关联了文件夹的会话中输入 `/growth`，选中内置技能，描述功能和权限要求。Agent 会在工作区创建项目、自测，并向你申请安装。

支持动态加载的扩展在确认后即可使用。如果运行端由桌面应用启动，需要重启时会先征求你的同意。选择「稍后重启」可以继续手头的工作，下次启动后原会话会接着验证扩展。

[用 Agent 创建扩展](docs/0.1.0/zh-CN/growth/create.md) · [手写第一个 Growth](docs/0.1.0/zh-CN/growth/first.md) · [隔离与权限](docs/0.1.0/zh-CN/growth/permissions.md) · [调试与分发](docs/0.1.0/zh-CN/growth/publish.md)

## 源码构建与运行

准备修改墨伴本身时，使用 `.node-version` 指定的 Node.js 版本，在仓库根目录构建并启动完整应用。macOS 还需安装 Xcode Command Line Tools。

```sh
npm ci
npm run build
npm run desktop
```

构建后可以用 `node dist/cli.js --help` 查看命令行入口，用 `node dist/cli.js tui` 启动终端工作台。

从仓库根目录的 `tree.json` 可以查到组件清单、启动入口和访问范围。

- `packages/seed` 和 `packages/tree` 负责启动、授权与运行端管理。
- `packages/growth.*` 包含会话、办公引擎、开发工具和各端界面。
- `scripts/` 存放构建脚本，`tests/` 存放集成测试。

## 参与贡献

反馈问题时，请提供操作系统、墨伴版本、复现步骤和预期结果。发送日志或截图前，请移除密钥和私人资料。

提交修改前请阅读[贡献指南](CONTRIBUTING.md)，运行 `npm run typecheck`、`npm run license:check` 和相关测试。功能有变化时，请同步更新文档。

[项目结构与运行环境](docs/0.1.0/zh-CN/development/structure.md) · [源码构建与运行](docs/0.1.0/zh-CN/development/build.md) · [参与贡献与版本管理](docs/0.1.0/zh-CN/development/contribute.md)

## 许可与版权

© 2026 陈建东。本版本中墨伴的自有部分适用 [Mokrew License 1.0](LICENSE.zh-CN)。个人非商业使用免费，商业使用须事先取得授权。第三方材料保留各自条款。

[英文许可](LICENSE) · [版权与来源](NOTICE) · [商业授权条款](LICENSES/commercial/Commercial-Grants.zh-CN.txt) · [授权联系](mailto:jidon.j.chen@gmail.com) · [官方仓库](https://github.com/isJDongYa/mokrew)
