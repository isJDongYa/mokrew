# 安装、升级和排错

## 准备材料

只安装了 Mokrew 时，按[独立进程](process.md)或[交互面板](ui.md)的文件结构写入一个新目录，直接使用「管理中心 → Growth 管理 → 从目录安装」。只想发现候选包时，在「扫描目录」中选择这些包的父目录。检查候选包不会执行它的入口。

有 Mokrew 源码和已构建的工作区依赖时，可在仓库根目录运行下列命令。第一行仅用于创建全新的问候示例。已有包跳过创建，再按实际路径执行验证和打包。

```sh
npm run growth -- create ./calendar
npm run growth -- verify ./calendar
npm run growth -- pack ./calendar ./calendar.growth
npm run growth -- verify ./calendar.growth
```

外部目录按原有文件归档。先准备好 JS 入口、浏览器脚本、资源、运行依赖和技能，排除密钥、开发缓存和无关文件。不能包含符号链接，输出放在包目录之外，选择尚不存在的文件名。源码项目的类型见 `@mokrew/growth/sdk`，用 `import type` 引入。安装时不会自动执行 npm 安装或编译。

## 核对并启用

可在管理页核对并启用，或用以下命令。将 `mk` 换成当前运行端的命令，源码构建可用 `node dist/cli.js`。远程模式下目录位于运行端。示例使用 POSIX shell，替换路径和经核对的摘要。

```sh
mk growth inspect ./text.stats
mk growth install ./text.stats --digest '<evidence>'
mk growth list
mk growth invoke text.stats measure '{"text":"Hello"}'
```

- `evidence` 是实际材料的摘要。先核对来源、权限和摘要。发布者由包自行声明。不要自动给未知制品授权。材料改动后重新检查。
- 同进程代码需要单独授信 `--trust`，受限进程的环境权限需要 `--grant`。仅入库时加 `--inactive`。安装来源也可以是 `.growth` 文件或可直接下载的 HTTPS 地址。
- 开发目录可以在检查和安装时都加 `--dev`，原地挂载。修改后执行 `mk growth scan`，检查新版本并重新确认。普通目录安装使用副本。
- 看 `growth.list` 的 `selected` 和 `live`，分别表示选中的版本和当前生效的版本。`restart` 为真时，完全重启目标运行端再验证。同进程开发目录、宿主访问、文档引擎和某些依赖关系需要启动装配。
- 用有效输入和错误输入分别调用动作。工具还要检查智能体可见性，界面还要实际打开和交互。文档编辑器应保存后重开核对内容。

## 更新与回退

同 ID 切换需明确指定当前选中版本的摘要。保留可用版本，在测试环境验证回退。

```sh
mk growth install ./updated.growth --digest '<新摘要>' --replace '<旧摘要>'
mk growth enable '<旧摘要>' --replace '<新摘要>'
```

用 `mk growth disable '<摘要>'` 停用，按提示重启，确认动作和入口已撤销。仅在需要移除已停用的用户版本时执行 `mk growth uninstall '<摘要>'`。卸载开发目录挂载会保留源码。

启动失败时在管理页检查错误和实际生效的版本。先排查入口和版本是否一致、依赖是否存在、工具名和视图是否按顺序对应、摘要是否变化。查看详情中的 Bond 核对联结。仍被使用时先处理消费者。保留上次可用版本，通过管理页或 CLI 变更选择，避免手工修改应用文件或锁文件。
