# 隔离与权限

优先使用独立进程，声明扩展实际需要的环境操作，授权前核对其访问范围。

## 限定文件访问

将以下字段加入声明，申请在组件自己的存储目录中读写。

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

## 其他环境能力

- `read` 和 `write` 支持已有绝对目录和按组件摘要隔离的 `$storage`，文件为 UTF-8 文本。
- `sand.network` 的 `request({url})` 只向 `permissions.network` 中列出的 HTTPS 来源发出 GET 请求。
- `sand.process` 的 `spawn({index})` 只执行 `permissions.commands` 中对应的 `{file, args}`。请核对可执行文件的绝对路径和具体参数。命令以当前用户身份运行。

## 理解信任范围

独立进程通过 Node 权限和 IPC 代理限制常规访问。运行不可信代码时仍需额外的系统隔离。

`local` 组件拥有宿主 JavaScript 的权限，能直接访问本机文件、网络和账户数据。只对已验证的制品使用「授权并启用」或 `--trust`。声明中的 `access` 决定 Mokrew 注入哪些上下文。它无法约束同进程 JavaScript 的全部行为。
