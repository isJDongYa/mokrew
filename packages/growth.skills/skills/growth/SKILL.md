---
name: growth
description: 为 Mokrew 开发、调试和打包自定义 Growth 插件。用于编写 growth.json、接入 Trait、智能体工具、面板或模型协议，以及排查安装、授权、升级和动态启停问题。
---

# 开发自定义 Growth

先确认调用方、操作、资源和启停要求。修改前读声明和入口。新包在工作区另建目录，保留原文件。Growth 和 Trait ID 无需 `ext.` 前缀。

按任务用 `skill_read({"id":"growth","path":"process.md"})` 读取相对路径。

- [许可检查](licensing.md)　开发、复用代码或打包前核对授权，保留许可和第三方声明。
- [独立进程和智能体工具](process.md)　从三个文件实现可调用的文本统计工具。普通工具优先用 `process`。
- [同进程和自定义界面](ui.md)　用 `local` 和浏览器子项实现交互面板、文件关联、快捷键。仅对可信代码授予宿主权限。
- [依赖与授权](contracts.md)　连接其他 Growth、读写独立状态、申请网络或进程权限、提供技能和模型协议。
- [安装与验证](install.md)　目录开发、归档、摘要确认、热更新、重启与回退。

`isolation` 决定代码在哪里运行，`activation` 决定支持的装配时机。两者独立。需要完整重启的包声明 `["startup"]`，两种时机都支持时声明 `["startup","dynamic"]`。

开发无需 Mokrew 源码。用户要求应用扩展时，自检后读 `install.md`，单独调用 `growth_apply` 请求授权并启用。只需文件时不安装。禁止自行重启运行端。
动态加载或重启恢复后，用 `growth_status` 核对摘要，验证功能和停用行为，说明权限及未测部分。
