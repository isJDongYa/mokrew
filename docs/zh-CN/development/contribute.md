# 参与贡献与版本管理

发现问题时，尽量准备一份不含私人资料的最小示例，让其他人能在相同版本中复现。

## 区分应用、扩展和接口版本

| 需要核对的版本 | 在哪里看 |
| --- | --- |
| 墨伴应用 | 在实际运行任务的主机执行 `mk ver`。从源码构建时用 `node dist/cli.js ver`。 |
| Growth 扩展 | 用 `mk growth list` 查看实际生效的版本和内容摘要。发布新版时同步更新扩展的 `package.json` 和 `growth.json`。 |
| Trait 接口 | 在 `provides` 和 `needs` 中核对接口标识、版本与操作。更新扩展实现时，另行评估调用约定是否变化。 |

例如，[文本统计扩展](../growth/first.md)的包版本是 `1.0.0`，`text.stats.api` 的接口版本是 `1`。仅修改说明文字时，可以发布新的包版本并沿用原有接口。改变输入或返回值时，需要检查依赖这个接口的工具和扩展。

通过 SSH 排查问题时，分别记录本机和远程主机的应用版本。可下载的版本以[官网](https://mokrew.com/?lang=zh-CN#download)为准。

## 反馈问题

说明操作系统、软件版本和使用入口。按顺序列出能重现问题的操作，写明预期结果和实际表现。如果问题只在特定文件中出现，可以用[办公练习](../guide/office.md)里的样稿尝试重现。

分享截图或日志前请移除密钥、私人路径、会话内容和客户文件。

## 贡献修改

向墨伴仓库提交修改前，阅读 `CONTRIBUTING.md`、`LICENSE.zh-CN` 与 `LICENSES/contributor` 中的贡献文件。说明修改来源、权利归属与所需同意。按[源码构建与运行](build.md)验证改动，运行 `npm run license:check` 和相关测试。行为发生变化时，同步更新文档。

如果准备独立发布自己的扩展，按[调试与分发](../growth/publish.md)检查交付内容即可。

## 维护双语指南

`docs/en/README.md` 和 `docs/zh-CN/README.md` 定义章节顺序。发布双语版本时，对齐两个目录的路径和各章的小节顺序。章节之间使用相对 Markdown 链接。英文截图放在 `docs/assets/screenshots/en/`，中文截图放在 `docs/assets/screenshots/zh-CN/`。逐一核对界面、对话和文件内容的语言。官网从这两份目录生成导航和正文。
