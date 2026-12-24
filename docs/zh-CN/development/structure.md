# 项目结构与运行环境

开发第三方 Growth 扩展，只需安装好的墨伴和一个项目文件夹。下面先准备文本统计扩展的工作环境，再介绍修改墨伴本身时会用到的源码目录。

## 确认扩展在哪台电脑上运行

打开墨伴，看工作台左下角连接的主机。通过 [SSH](../guide/remote.md) 工作时，扩展目录和运行环境都要准备在远程主机上。在系统终端中，可以用 `mk st` 确认当前连接。

文本统计示例使用独立进程，需要支持权限隔离的 **Node.js 26 或更高版本**。在「管理中心 → 环境」查看 Node.js 的版本和路径。刚装好时点击「重新检测」，仍找不到时用「添加程序…」选中可执行文件并验证。

## 准备扩展目录

在[工作区](../guide/workspace.md)下新建 `text.stats` 文件夹。只把扩展需要的文件放进去。下一篇会逐个写好这三个文件。

| 文件 | 负责什么 | 先核对什么 |
| --- | --- | --- |
| `package.json` | 定义包名、版本和 JavaScript 入口。 | `exports` 指向实际存在的入口文件。 |
| `growth.json` | 告诉墨伴如何加载扩展、有哪些操作、需要哪些权限。 | 版本号与 `package.json` 相同，`entry` 与 `exports` 指向同一个文件。 |
| `entry.mjs` | 实现统计规则。 | 导出的 `start` 返回声明中的操作。 |

如果已经[让 Agent 创建过项目](../growth/create.md)，直接使用已有目录即可。示例没有第三方依赖，无需运行 `npm install`。自建项目使用 TypeScript 时，先编译好 JavaScript 入口，安装扩展时墨伴不会替你编译。

现在可以[动手写第一个 Growth](../growth/first.md)。开发这个扩展不需要下载墨伴源码。

## 在墨伴源码中找实现

如果要改动墨伴本身，可以从仓库根目录的 `tree.json` 开始。它列出参与组合的组件、启动入口和宿主访问范围。再根据要修改的行为选择目录。

| 想了解或修改 | 从哪里看 |
| --- | --- |
| 启动和运行端 | `packages/seed`、`packages/tree` |
| 组件声明、接口和调用关系 | `packages/growth`、`packages/trait`、`packages/bond` |
| 文件、网络和进程等运行资源 | `packages/soil` 组合环境，`packages/sand.*` 提供各类资源。 |
| 扩展安装、启用和工具注册 | `packages/growth.extensions` |
| 桌面应用、工作台和终端入口 | `packages/growth.desktop`、`packages/growth.web`、`packages/growth.cli`、`packages/growth.tui` |
| 内置扩展开发技能与示例 | `packages/growth.skills/skills/growth` |
| 构建脚本与集成测试 | `scripts/`、`tests/` |

准备修改源码时，按[源码构建与运行](build.md)配置工具链。
