# 调试与分发

交付[文本统计扩展](first.md)前，先确认正在运行的版本和准备交付的文件一致，再验证工具、视图和实际申请的权限。

## 让 Agent 验证实际加载的版本

```text
请核对 text.stats 当前选中的版本和实际运行的版本，比较两者的内容摘要。若不一致，先告诉我原因和下一步，不要重复安装或替我重启。
如果已经生效，请实际调用 text_stats_measure，分别测试两行文字、空字符串和缺少 text 的情况。列出输入、预期和实测结果。
```

两行文字只在中间放一个换行。空字符串应返回 0 个字符、0 行，缺少 `text` 时应拒绝调用。提供视图的扩展还要在工作台打开面板，实际试用一遍。

## 在系统终端独立验证

在本机运行时，从 `text.stats` 的上一级目录执行以下命令。通过 SSH 连接远程运行端时，请将下文的 `./text.stats` 换成远程主机上的绝对路径。

```sh
mk growth inspect ./text.stats
mk growth list
mk growth invoke text.stats measure '{"text":"墨伴\nA"}'
```

在 `list` 的结果中找到 ID 为 `text.stats` 的条目。`selected` 表示是否选中，`live` 表示是否实际生效。检查两项都为 `true`，并确认 `evidence` 与 `inspect` 返回的摘要一致。上面的调用应返回 `codePoints` 为 4、`lines` 为 2。

如果添加了[使用说明视图](contracts.md)，再打开面板核对显示的示例。做过[显示偏好练习](permissions.md)时，分别保存 `true` 和 `false`，确认能读回对应的值。

如果仍在运行旧版，先看「Growth 管理」中的更新提示或启动错误。需要重启时，按[安装与管理扩展](install.md)中的步骤完成切换。仅修改项目文件不会让未经确认的新代码生效。

## 手动挂载开发目录

通过 Agent 安装时，墨伴会保存核对过的副本，并跟踪工作区目录的变化。已经这样安装的项目可以直接在会话里继续修改。

需要原地调试时，可以选择「开发目录」。下面的命令适用于还未选中同名扩展的情况。将占位符替换为第一条命令返回并经你核对的摘要。

```sh
mk growth inspect ./text.stats --dev
mk growth install ./text.stats --dev --digest '<核对后的摘要>'
```

上面的命令适用于没有额外权限的基础示例。如果加入了保存偏好的操作，先核对 `$storage` 读写权限，再给安装命令加上 `--grant`。

修改后在「Growth 管理」核对更新，再授权启用。用命令行替换已有版本时，在安装命令中加 `--replace '<当前选中的摘要>'`。只安装、暂不启用时加 `--inactive`。

## 交付扩展文件夹

1. 让 Agent 检查 `package.json` 和 `growth.json` 的版本号是否一致，确认入口、运行依赖和资源齐全。安装时不会自动编译或下载依赖。
2. 排除密钥、个人配置、开发缓存和测试数据。目录内不能有符号链接。对准备交付的目录重新运行 `mk growth inspect`，记录摘要。
3. 在测试主机上按[从目录安装](install.md)的步骤验证。将文件夹连同适用的墨伴版本、环境要求、权限用途、许可和摘要一起交付。保留上一个可用版本以便切回。

## 可选的 .growth 打包方式

需要生成单个 `.growth` 文件时，可以使用墨伴仓库提供的打包脚本。按[源码构建与运行](../development/build.md)准备好开发环境后，在仓库根目录运行以下命令。将项目路径换成实际位置，输出文件应位于项目目录之外，且尚不存在。

```sh
npm run growth -- verify /path/to/text.stats
npm run growth -- pack /path/to/text.stats ./text.stats.growth
npm run growth -- verify ./text.stats.growth
```

分发前再用生成的安装包测试，并将安装包自身的摘要提供给接收者。
