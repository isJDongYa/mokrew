# Mokrew releases and guides

[Guide](https://mokrew.com/guide?lang=en) · [All releases](https://mokrew.com/releases?lang=en) · [简体中文](#mokrew-发布与指南)

Each desktop version ships as one development release with five native installers and a `SHA256SUMS` file. A maintainer can mark that same release stable after verification. The website groups versions by `X.Y` and recommends the highest confirmed stable version, or the newest development release when none is stable. Mokrew Go uses independent repositories and release numbers.

1. **Select a version.** Keep the three-part source version during development. Only run `npm run version:prepare -- X.Y.Z` when choosing a new public version. Update `docs/X.Y/{en,zh-CN}/release.md` with a matching date and two or three highlights. Keep previous entries. Update the guide and run `npm run version:check` and `npm run license:check` before committing.
2. **Build a candidate.** On `main` or the matching maintenance branch, dispatch **Build Mokrew** with `version=X.Y.Z`. All five targets use the workflow run number as the fourth component B. Retry failed jobs within that run. Dispatch again to build a new candidate. This workflow cannot publish. The verification summary records the source commit, build, run ID, signing policy and SHA-256 of `SHA256SUMS`. The candidate and compliance archive are kept in Actions for 90 days.
3. **Publish the selected candidate.** The repository owner or configured `MOKREW_RELEASE_MANAGER` runs **Publish Mokrew** from `main`. Enter `publish`, the precise `version`, `build`, `run` and `sha256` from the verified candidate, and `Publish Mokrew X.Y.Z`. The workflow creates an annotated `vX.Y.Z` tag and uploads the original files to a draft. It verifies all six attachments before opening the pre-release. The first release of each version is never marked Latest.
4. **Confirm stability.** Review the original evidence, installation and upgrade tests, signing status and known issues. Select `stable` with the original identifiers and `Stabilize Mokrew X.Y.Z`. This changes only the existing release state. A newer stable version keeps its recommendation. To stop distribution, choose `withdraw` with `Withdraw Mokrew X.Y.Z` and a reason. Never rebind a published tag or replace a binary. Publish fixes as a new development release.
5. **Sync the website.** Verify the exact release records and sync the website separately. [versions.json](versions.json) tracks the source version and targets only. The published release, its structured metadata and attachment digests determine availability. A new commit, tag or build alone changes no download.

Use `mk version` for the public version and `mk version --diagnostic` for the four-part version of a managed build. Offline development runs do not reserve build numbers.

# Mokrew 发布与指南

[使用指南](https://mokrew.com/guide?lang=zh-CN) · [全部版本](https://mokrew.com/releases?lang=zh-CN)

Mokrew 每个完整版本先发布为开发版，提供五份安装包和 `SHA256SUMS` 校验清单。维护者可在验收后将同一份版本标记为稳定版。官网按 `X.Y` 聚合版本，有稳定版时优先推荐最新稳定版，尚无稳定版时推荐最新开发版。Mokrew Go 独立选版和发布。

1. **选版。** 日常开发沿用当前三段版本。准备下一个对外版本时才运行 `npm run version:prepare -- X.Y.Z`。同步更新 `docs/X.Y/{en,zh-CN}/release.md` 的日期和两三条重点，保留历史条目。维护对应指南，运行 `npm run version:check` 和 `npm run license:check` 后提交。
2. **构建候选。** 在 `main` 或对应的维护分支手动运行 **Build Mokrew**，输入 `version=X.Y.Z`。五个平台共用该工作流本次运行序号作为第四段 B。在原任务中重试失败的目标，需要新包时另开一轮。构建任务无发布权限。验收摘要给出来源提交、构建号、任务 ID、签名方式和 `SHA256SUMS` 文件的 SHA-256。候选与合规材料在 Actions 中保留 90 天。
3. **发布开发版。** 仓库所有者或指定的 `MOKREW_RELEASE_MANAGER` 在 `main` 运行 **Publish Mokrew**，选择 `publish`，填写已验收候选的 `version`、`build`、`run`、`sha256` 和确认文本 `Publish Mokrew X.Y.Z`。工作流创建带说明的 `vX.Y.Z` 标签，将原文件上传至草稿。六个附件核验完成后公开为预发布，不设为 Latest。
4. **确认稳定。** 复核原验收证据、安装与升级测试、签名情况和已知问题。选择 `stable`，沿用原标识并填写 `Stabilize Mokrew X.Y.Z`。只调整原发布状态，已有更高稳定版本时保留原推荐。撤下时选择 `withdraw`，输入 `Withdraw Mokrew X.Y.Z` 和原因。已发布的标签和安装包保持不变，二进制修复另发新版本，仍从开发版开始。
5. **同步官网。** 核验精确版本记录后单独同步官网。[versions.json](versions.json) 只登记源码版本和平台。实际下载以已公开的 GitHub Release、结构化记录和附件摘要为准。提交、打标签或构建成功本身都不会改变下载。

运行 `mk version` 查看三段版本。运行 `mk version --diagnostic` 查看受控构建的四段编号。本机离线调试不占用可发布编号。
