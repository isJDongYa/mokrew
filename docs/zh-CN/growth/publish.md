# 调试与分发

分发前验证用户实际安装的制品。开发时保留源目录、发布归档和经过核对的摘要，便于排查版本差异。

## 本地迭代

[创建 Growth](create.md) 后，用 `mk growth inspect ./calendar --dev` 检查源码目录。首次挂载前，请将摘要替换为已核对的值。

```sh
mk growth install ./calendar --dev --digest '<SHA-256>'
mk growth scan ./calendar
mk growth list
```

修改后重新扫描，核对并授权新摘要。仅安装时使用 `--inactive`。需要切换选中版本时，在安装或启用命令中传入 `--replace '<当前摘要>'`。移除旧版本前先检查生效状态。

## 准备分发

1. 同步修改包版本和声明版本。准备入口、运行依赖、资源、许可和必要声明。排除密钥、本地数据及私有记录。包内不支持符号链接或特殊文件。
2. 执行 `npm run growth -- verify ./calendar`，再用 `npm run growth -- pack ./calendar ./calendar-1.0.0.growth` 生成归档，文件名按实际版本填写。
3. 校验归档，并在干净工作区测试公开操作。分发时注明兼容的墨伴版本、所需权限和可独立核对来源的凭据。

请核对所有再分发材料的许可。墨伴相关条款见仓库中的 `LICENSE.zh-CN` 与 `LICENSES`。

## 排查更新问题

运行端默认在 `~/.mokrew/data/growths/` 保存安装版本与选择状态。`growth-lock.json` 记录授权和待生效的变更。激活失败时，运行端会尝试恢复此前可用的版本。请在 Growth 管理中查看原因。扩展自行修改的外部数据需从自己的备份恢复。
