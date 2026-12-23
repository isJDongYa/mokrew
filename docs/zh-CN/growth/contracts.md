# Trait、工具与视图

先在 `growth.json` 声明公开接口。`package.json` 的版本和公开入口必须与声明一致。ID 以小写字母开头，后续可用小写字母、数字、点和短横线。

## 定义契约

Trait 通过 ID、版本、交互方式和操作描述能力。声明 Growth 提供和依赖的契约。TypeScript 项目可以从 `@mokrew/growth/sdk` 使用 `import type` 导入类型。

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

## 实现操作

入口导出 `start(wiring, context)`，返回实现已声明操作的对象。按需导出 `healthy(owner)` 和 `release(owner)`。跨进程参数与结果应能通过 JSON 序列化。标准输出保留给 IPC。普通进程依赖使用其他进程提供的 `call` 契约。

## 添加视图或模型适配器

简单视图显示公开操作的结果。完整界面由浏览器子项以带有唯一键的 `mokrew.web.module` Trait 暴露 `script` 操作。将 `viewDefinitions[].module` 指向这个键，在客户端导出 `mount(host, context)`。按需返回清理函数。使用 `context.invoke(input, operation?)` 调用公开操作，监听 `context.signal` 释放资源。

模型适配器实现 `packages/contracts/src/model-providers.ts` 中 `ModelProviders` 的六个操作，以 `mixed` 交互和唯一的协议键提供 `mokrew.model.adapter`。`catalog()` 返回协议和预设。完整集成见 `tests/growth-installation.test.mjs`。

## 跨 Tree 调用

在 `peerExports` 中列出明确声明为只读工具的操作。通过 `growth.list` 取得能力标识，使用 `peer.invite` 邀请，另一端通过 `peer.connect` 建立关系，再由 `peer.call` 调用。请核实标为只读的实现。授权绑定到具体制品，停用后不再生效。
