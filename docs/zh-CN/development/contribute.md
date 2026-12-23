# 参与贡献与版本管理

反馈问题或准备修改前，先确认源码、指南和实际运行的软件版本是否一致。

## 核对版本

在执行任务的主机上运行 `mk ver`，对照源码中的包版本和官网指南显示的版本。SSH 会话需要分别检查两台主机。可下载的版本以[官网](https://mokrew.com/?lang=zh-CN#download)为准。

## 反馈问题

附上平台、使用入口、版本、最小复现步骤、预期结果和实际表现。请移除密钥、私人路径、会话内容和客户文件。只分享有权披露的材料。

## 贡献修改

提交前阅读 `CONTRIBUTING.md`、`LICENSE.zh-CN` 与 `LICENSES/contributor` 中的贡献文件。说明修改来源、权利归属与所需同意。运行 `npm run license:check` 和相关测试。行为发生变化时，同步更新文档。

## 维护双语指南

`docs/en/README.md` 和 `docs/zh-CN/README.md` 定义章节顺序。两种语言使用对应的文件路径。章节之间使用相对 Markdown 链接。英文截图放在 `docs/assets/screenshots/en/`，中文截图放在 `docs/assets/screenshots/zh-CN/`。逐一核对界面、对话和文件内容的语言。官网从这两份目录生成导航和正文。
