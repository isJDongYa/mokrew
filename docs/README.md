# Mokrew releases and guides

[Stable guide](https://mokrew.com/guide/stable?lang=en) · [Development guide](https://mokrew.com/guide/dev?lang=en) · [All series](https://mokrew.com/releases?lang=en)

An `X.Y` series has one guide, one release article per language and one GitHub Release. For example, [0.1](0.1/en/README.md) covers every `0.1.Z` build. The series tag `v0.1` follows its newest patch. Each build keeps its exact `vX.Y.Z` source tag and versioned installer filenames. The public downloads for each series always offer its current patch.

## Prepare a release

1. Run `npm run version:prepare -- 0.1.1` for a patch or `npm run version:prepare -- 0.2.0` for a new series. This updates the root and workspace versions, lockfile, component declarations, notices and guide links. A new series starts with a copy of the development guide if available, otherwise the current guide.
2. Edit both `docs/X.Y/{en,zh-CN}/release.md` files. Keep the title `# Mokrew X.Y` and a one-paragraph summary. Under `## Release history` or `## 更新记录`, add the newest entry first with a heading such as `### 0.1.1 · 2026-12-26`. Preserve earlier entries. Update the guide and examples in the same directory.
3. Run `npm run version:check` and `npm run license:check`, review the changes and push the commit. Use an annotated tag such as `v0.1.1` for that exact commit. Never move a published build tag. For a maintenance branch, also bring the series documentation to the default branch before release.

## Publish

Ordinary pushes do not package the application. Run **Build Mokrew** on the default branch. The website maintainer can also start this workflow from the website repository.

| Operation | Target | Effect |
| --- | --- | --- |
| `series` | `vX.Y.0` | Publish a new series. A newer series becomes stable. |
| `patch` | `vX.Y.Z` | Replace the series downloads and append to its history. Patching an older series keeps the current stable selection. |
| `dev` | Optional full commit on the default branch | Replace the single `dev` pre-release. Run `mk version` to check the build and commit. |
| `stable` | `vX.Y` | Select an existing release as GitHub Latest without rebuilding. |

The workflow records published versions in [versions.json](versions.json). The website takes its stable guide and downloads from `stable` and `series[X.Y].current`. The `dev` field holds the current development build or `null`. The development guide uses `docs/dev/` when a dev build and separate guide are available. Otherwise it shares the stable guide.

Each release ships five installers and a SHA-256 checksum file. GitHub adds the source links. Each installer includes its notices and component inventory. The Actions artifact `mokrew-archive-*` keeps the build source, platform notices, SBOMs, audit reports and separate checksums for 90 days. Download it during that window for long-term retention.

Retry failed jobs in the original run. After publication, synchronize the website from the verified release with `npm run release -- sync` in the website repository.

# 墨伴发布与指南

[稳定版指南](https://mokrew.com/guide/stable?lang=zh-CN) · [开发版指南](https://mokrew.com/guide/dev?lang=zh-CN) · [所有系列](https://mokrew.com/releases?lang=zh-CN)

每个 `X.Y` 系列共用一套指南、一篇双语发布说明和一个 GitHub Release。例如，[0.1](0.1/zh-CN/README.md) 涵盖全部 `0.1.Z` 版本。系列标签 `v0.1` 跟随最新补丁。每次构建都保留独立的 `vX.Y.Z` 源码标签，安装包文件名也包含完整版本号。每个系列只公开当前补丁的下载。

## 准备版本

1. 补丁运行 `npm run version:prepare -- 0.1.1`，新系列运行 `npm run version:prepare -- 0.2.0`。命令同步根包、工作区各包、依赖锁文件、组件声明、版权声明和指南链接。新系列优先复制开发版指南，未单独维护开发版时复制当前系列指南。
2. 编辑 `docs/X.Y/{en,zh-CN}/release.md`。保留标题 `# Mokrew X.Y` 和首段摘要。在 `## 更新记录` 或 `## Release history` 下按新到旧排列补丁，标题如 `### 0.1.1 · 2026-12-26`。保留已有条目，在同一目录更新指南和示例。
3. 运行 `npm run version:check` 和 `npm run license:check`，检查改动后提交并推送。为该提交创建带注释的完整标签，例如 `v0.1.1`。已发布的完整标签保持不变。维护旧分支时，在发布前将对应系列的文档也同步到默认分支。

## 发布版本

普通推送不会打包。在默认分支运行 **Build Mokrew**，官网维护者也可以从官网仓库启动该工作流。

| 操作 | 目标 | 结果 |
| --- | --- | --- |
| `series` | `vX.Y.0` | 建立新系列。系列号更高时设为稳定版。 |
| `patch` | `vX.Y.Z` | 更新本系列的安装包和更新记录。维护旧系列时保留当前稳定版选择。 |
| `dev` | 默认分支的完整提交哈希，可留空 | 更新唯一的 `dev` 预发布。运行 `mk version` 查看构建号和提交摘要。 |
| `stable` | `vX.Y` | 将已发布系列设为 GitHub Latest，无需重新构建。 |

工作流将发布结果写入 [versions.json](versions.json)。官网按 `stable` 和 `series[X.Y].current` 同步稳定版指南和下载。`dev` 保存当前开发构建号或 `null`。已有开发构建并单独维护 `docs/dev/` 时，开发版使用这份指南，其他情况下共用稳定版指南。

每次发布提供五个安装包和一份 SHA-256 校验文件。GitHub 自动添加源码下载链接。每个安装包内含第三方声明和组件清单。工作流将构建所用源码、各平台第三方声明、软件物料清单（SBOM）、检查报告和独立校验文件保存到 Actions 的 `mokrew-archive-*`。如需长期保存，请在 90 天内下载归档。

失败时在原工作流中重试失败的任务。发布成功后，在官网仓库运行 `npm run release -- sync` 核验并同步官网。
