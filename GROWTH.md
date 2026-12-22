# Growth 安装与开发

## 许可和来源

独立 Growth 可以采用作者自行选择的许可。请在自己的 `package.json` 中声明 `license`，随包提供许可文件和必要声明。安装时显示的许可信息由作者声明，与宿主访问权限分别处理。

仅调用用户已合法安装的宿主、仅在编译时引用类型以及按公开 Trait 自行实现，依 [Mokrew License 第 8 条](LICENSE.zh-CN) 判断。将官方运行端、官方 XLSX 等实现装配交付或安排自动下载组合时，保留适用的双语许可、来源和对应源码。经营服务、商业发行和闭源例外按附件 A、B、AB 分别核定。

`npm run growth -- pack` 会为官方包及相应依赖准备许可材料，随后计算摘要。其他目录原样归档。发布前请核对内容，避免把开发凭据、已签订单或私有贡献记录放入目录。

在 Mokrew 技能列表中选择内置技能 `growth`，可让智能体按当前版本的契约编写自定义 Growth。技能包含可独立运行的文本统计工具和计数面板示例。也可以用 `mk reference skill growth` 在当前草稿中引用它，或直接查看[技能入口](packages/growth.skills/skills/growth/SKILL.md)。

## 在桌面端安装

打开头像菜单中的「管理中心 → Growth 管理」。选择「安装包」打开 `.growth`，或选择「从目录安装」「开发目录」「从网址安装」。从网址安装需要可直接下载的 HTTPS 地址，不支持重定向、凭据、查询参数和片段。

1. 核对 ID、版本、来源、SHA-256、依赖和申请的权限。发布者名称来自包内声明。请通过可信渠道独立确认来源和摘要。
2. 选择「仅安装」保留一个待用版本，或直接启用。同一 ID 同时只选中一个版本，切换时会展示当前选择。旧版本会保留，可以重新启用。
3. 支持动态装配且依赖允许的组件会立即生效。出现「待启用」或「待停用」时，完全退出运行端并重新启动。连接远程运行端时，安装位置和需要重启的进程都在远端。
4. 卸载前先停用对应版本。随包组件可以停用或重新选中，发行材料保留在应用内。引导组件由发行配置锁定。仍有必需依赖时，需先处理依赖它的组件。

「扫描目录」只检查指定目录下的包和包含 `growth.json` 的直接子目录。「重新扫描」检查运行端的 `data/growths/inbox` 和已登记的开发目录。检查候选包不会运行它的入口。原来的 `data/extensions/enabled` 继续作为已启用的兼容目录，启动或重新扫描时会装配符合旧协议的受限进程包。

## 创建第一个 Growth

在仓库根目录执行。运行端需要可用的 Node 26 来启动受限进程，可以在管理中心检查运行环境。以下命令使用已安装的 `mk`，从源码测试时可替换成 `node dist/cli.js`。

```sh
npm ci
npm run build
npm run growth -- create ./calendar
npm run growth -- verify ./calendar
npm run growth -- pack ./calendar ./calendar.growth
npm run growth -- verify ./calendar.growth
mk growth inspect ./calendar.growth
```

核对输出中的 `evidence`。它是按文件名和内容计算的制品摘要，目录与归档使用相同算法。用核对过的值替换下方的 `<SHA-256>`。

```sh
mk growth install ./calendar.growth --digest '<SHA-256>'
mk growth invoke calendar greet '{"name":"Mokrew"}'
mk growth list
mk growth disable '<SHA-256>'
mk growth enable '<SHA-256>'
mk growth uninstall '<SHA-256>'
```

- 用 `mk growth scan [目录]` 发现新包。开发时可用 `mk growth install ./calendar --dev --digest '<SHA-256>'` 直接挂载源码目录。修改后重新扫描并授权新摘要。停用、卸载开发包会保留源目录。
- 用 `--inactive` 仅安装。替换当前选择时，安装或启用命令还需传入 `--replace '<当前摘要>'`。对于用户安装的包，授权与摘要绑定，内容变化后需要重新核对。
- 运行端默认将状态写入 `~/.mokrew/data/growths/`，也可用 `MOKREW_DATA_DIR` 指定运行端根目录。安装材料存放在 `packages/<id>/<version>/<摘要>/`。版本、授权、待生效和已确认的选择统一保存在 `growth-lock.json`，发行包的 `tree-lock.json` 保持不变。
- 动态更新失败会尝试恢复原有提供方。下次启动会校验待生效材料并试运行，失败时会释放失败的 Tree，重试上一次确认的组合，并在管理页显示原因。安装器不会恢复组件自行修改的外部数据。

## 编写 Growth

示例目录已包含可运行的 `entry.mjs`、`growth.json`、`package.json`。包版本和公开入口要与声明的 `version`、`entry` 一致。ID 可用小写字母、数字、点和短横线，以字母开头。Growth 和 Trait 都没有强制的 `ext.` 前缀。TypeScript 项目可以从 [@mokrew/growth/sdk](packages/growth/src/sdk.ts) 导入类型。导入时使用 `import type`。

| 字段 | 用途 |
| --- | --- |
| `activation` | `["startup"]` 在完整启动时装配，`["dynamic"]` 支持动态装配，两者都支持时可同时声明。文档引擎、宿主上下文、同进程开发目录和某些已有依赖需要重启 |
| `isolation` | 新安装的包省略此字段时采用 `process`。受信任的同进程包必须显式声明 `local` |
| `provides`、`needs` | 包含 Trait ID、版本、交互方式和操作。使用 `wiring.use(trait, provider?)` 取得声明的能力，按需使用 `wiring.optional` |
| `environment`、`permissions` | 声明需要的环境操作及进程可以使用的具体范围 |
| `actions` | 允许工作台或命令行通过 `growth.invoke` 调用的公开操作 |
| `tools`、`toolDefinitions` | 注册智能体工具。示例的 `calendar_greet` 由 ID 与 `greet` 组成，点和短横线会转成下划线 |
| `views`、`viewDefinitions` | 视图 ID、标签和操作。可加入 `placement`、`shortcut`、`extensions` 和 `module` |
| `children`、`resources` | 同进程包可组合私有子项并通过 `expose` 开放指定 Trait，资源通过 `readResource` 按声明读取 |

### 受限进程

脚手架使用独立进程。入口导出 `start(wiring, context)` 并返回声明的操作对象，还可以导出 `healthy(owner)` 和 `release(owner)`。跨进程调用使用可 JSON 序列化的参数和返回值。标准输出保留给 IPC。普通依赖只允许其他进程提供的 `call` 契约。需要访问宿主资源时，声明对应的环境契约并明确授权，例如给组件自己的数据目录读写权限。

```json
{
  "environment": [
    { "trait": { "id": "sand.file", "version": 1, "interaction": "call", "operations": ["readFileSync", "atomicWrite"] } }
  ],
  "permissions": { "read": ["$storage"], "write": ["$storage"] }
}
```

通过管理页授权，或在安装时增加 `--grant`。在入口中使用声明的 Trait 取得代理。这里的文件调用是异步的，`root` 对应相应授权列表中的索引。

```js
const files = wiring.use(wiring.declaration.environment[0].trait)
await files.atomicWrite({ root: 0, path: 'state.txt', text: 'ready' })
const state = await files.readFileSync({ root: 0, path: 'state.txt' })
```

- `read` 和 `write` 支持已有绝对目录和按组件摘要隔离的 `$storage`，文件为 UTF-8 文本。
- `sand.network` 的 `request({url})` 只向 `permissions.network` 中列出的 HTTPS 来源发出 GET 请求。
- `sand.process` 的 `spawn({index})` 只执行 `permissions.commands` 中对应的 `{file, args}`。请核对可执行文件的绝对路径和具体参数。命令以当前用户身份运行。
- Node 权限模型和 IPC 代理限制常规访问。运行不可信代码仍需额外的系统隔离。

### 同进程组件、编辑器和模型

`local` 组件拥有宿主 JavaScript 的权限，能直接访问本机文件、网络和账户数据。只对已验证的制品使用「授权并启用」或 `--trust`。声明中的 `access` 决定 Mokrew 注入哪些上下文。它无法约束同进程 JavaScript 的全部行为。

- 使用 [GrowthModule](packages/growth/src/module.ts) 提供同步 `start`、生命周期方法和递归子项。放在 `skills/<技能名>/SKILL.md` 的技能会随组件的启停进入或退出技能目录。
- 简单视图会显示公开操作的结果。完整界面由浏览器子项以带有唯一 `key` 的 `mokrew.web.module` Trait 暴露 `script` 操作。将 `viewDefinitions[].module` 指向这个键，在客户端导出 `mount(host, context)`，可返回清理函数。使用 `context.invoke(input, operation?)` 调用公开动作，监听 `context.signal` 处理关闭。
- 视图可使用 `navigation`、`context`、`status`、`settings` 入口和 `mod+shift+k` 这类快捷键。通过 `extensions: [".cad"]` 关联文件时，自定义视图可以读取上下文中的文件路径、工作区和只读标记。自定义视图共用 Growth 窗口。
- 模型协议实现 [ModelProviders](packages/contracts/src/model-providers.ts) 的六个操作，对外提供 `mokrew.model.adapter`，`interaction` 为 `mixed`，`key` 使用唯一协议 ID。其 `catalog()` 返回该协议和对应预设。模型请求只路由到选定的协议提供方。完整示例和跨 Tree 调用见[集成测试](tests/growth-installation.test.mjs)。
- 跨 Tree 调用需要在 `peerExports` 中列出已声明为只读工具的操作。用 `growth.list` 返回的能力标识发起 `peer.invite`，另一端通过 `peer.connect` 建立关系，再由 `peer.call` 指定能力和输入。授权绑定到具体制品，停用后不能继续调用。「只读」来自作者声明，请先核实实现。

## 独立打包与验收 XLSX

先完成默认构建，再打包工作区组件。打包命令会收集编译好的服务端模块、依赖、浏览器子项、资源和技能。其他目录会按现有文件归档，应提前准备完整的运行依赖。包中不允许符号链接或特殊文件。

```sh
npm run build
npm run growth -- pack packages/growth.document.xlsx dist/growths/mokrew.document.xlsx-0.5.0.growth
node scripts/build-tree.mjs --formats=docx,pdf,pptx
node scripts/check-growth-installation.mjs dist/tree-docx-pdf-pptx --desktop
node scripts/build-tree.mjs --formats=none
node scripts/check-growth-installation.mjs dist/tree-none --desktop
node scripts/check-growth-desktop.mjs
node --test tests/growth-installation.test.mjs
```

验收脚本使用临时运行端，检查管理页安装、重启、打开编辑器、读写单元格、保存重开、技能、停用、卸载和发行锁文件完整性。两个精简构建分别保留其他格式和移除全部格式，默认发行组合仍然包含 XLSX。
