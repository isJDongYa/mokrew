# Mokrew versions

[Stable guide](https://mokrew.com/guide/stable?lang=en) · [Development guide](https://mokrew.com/guide/latest?lang=en) · [All versions](https://mokrew.com/releases?lang=en)

Each fixed version has a directory such as [0.1.0](0.1.0/en/README.md). Keep both language indexes, Markdown chapters, examples, screenshots and release articles in that directory. The first paragraph after the title in each `release.md` becomes the short GitHub summary. The website renders the full article.

`versions.json` selects the initial fixed guide and the development guide. Set `stable` to a numbered directory. Set `latest` to a numbered directory to share its content. When the development guide needs separate content, create `docs/latest/` with both languages and assets, then set `latest` to `"latest"`. This directory has no release article. The public stable guide follows the verified installer selected by GitHub Latest after publication.

Use **Build Mokrew** on the default branch for an explicit release. Ordinary pushes do not package the application.

- **release** takes an existing tag such as `v0.1.0` matching `package.json`. Prepare the bilingual articles before tagging. Keep published tags and their files fixed.
- **development** accepts a full commit on the default branch. Leave the target empty to use the dispatch commit. One `dev` pre-release carries the current build. The build number and commit prefix appear in `mk version`.
- **stable** takes an existing published version tag. It changes GitHub Latest without rebuilding.

For fixed and development builds, the workflow uploads five installers and their SHA-256 checksums to GitHub Releases. GitHub adds the source links for the tag. Each installer includes its notices and component inventory.

Before publishing, the workflow saves the exact source archive, five sets of notices, software bills of materials (SBOMs), audit reports and a separate checksum file in the run’s `mokrew-archive-*` artifact. Download it from Actions within 90 days for long-term retention.

Retry failed jobs on the original run. The workflow summary identifies the website synchronization command. Website publication verifies all five installers before switching downloads.

# 墨伴版本管理

[稳定版指南](https://mokrew.com/guide/stable?lang=zh-CN) · [开发版指南](https://mokrew.com/guide/latest?lang=zh-CN) · [全部版本](https://mokrew.com/releases?lang=zh-CN)

每个固定版本独立存放中英文目录、章节、练习文件、截图和发布文章，参见 [0.1.0](0.1.0/zh-CN/README.md)。GitHub 使用两份 `release.md` 标题后的首段作为摘要，官网显示全文。

`versions.json` 中的 `stable` 指向固定版本目录。`latest` 可以指向同一个目录。需要单独维护开发版时，再创建包含两种语言和资源的 `docs/latest/`，将 `latest` 设为 `"latest"`，无需为它编写发布文章。正式发布后，官网稳定版指南与已核验的稳定版安装包同步切换。

在默认分支手动运行 **Build Mokrew**。普通推送不会打包。

- **release** 使用已存在且匹配 `package.json` 的版本标签，例如 `v0.1.0`。创建标签前写好双语发布文章。正式发布后保留原标签和原文件。
- **development** 可以填写默认分支上的完整提交哈希，留空时使用启动工作流时的提交。所有开发构建共用一个 `dev` 预发布。运行 `mk version` 可以查看构建号和提交摘要。
- **stable** 只接受已发布的正式版本标签，切换 GitHub Latest 时不重新构建。

正式版和开发版都只向 GitHub Releases 上传五个安装包和一份 SHA-256 校验文件。GitHub 自动提供标签对应的源码下载链接。每个安装包都包含第三方声明和组件清单。

发布前，工作流将构建所用提交的源码包、五个平台的第三方声明包、软件物料清单（SBOM）、检查报告和独立的校验文件归入本次运行的 `mokrew-archive-*`。如需长期保存，请在 90 天内从 Actions 下载归档。

失败时在原工作流中重试失败的任务。工作流摘要会给出对应的官网同步命令。官网核验五份安装包后再切换下载入口。
