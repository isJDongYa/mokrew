# 建立依赖和申请权限

## 连接两个 Growth

要复用[文本统计](process.md)，在另一个独立进程包的 `growth.json` 中合入下面的字段。先启用提供方。

```json
{
  "needs": [{
    "provider": "text.stats",
    "trait": { "id": "text.stats.api", "version": 1, "interaction": "call", "operations": ["measure"] }
  }]
}
```

在消费者的 `start(wiring)` 内取得代理，按声明传入提供方。下例假定这是第一项依赖。把 `summarize` 同时声明在消费者的 `provides` 和需要公开的 `actions` 中。

```js
const need = wiring.declaration.needs[0]
const stats = wiring.use(need.trait, need.provider)
return {
  async summarize({ text }) {
    const { lines } = await stats.measure({ text })
    return { lines }
  }
}
```

- 契约要匹配 ID、版本、交互方式和所需操作。可选依赖用 `optional: true` 和 `wiring.optional`，缺失时处理 `undefined`。多个实现同名时明确指定 `provider`。
- 独立进程只支持进程间 `call` 依赖，保持 `dependencies`、`optionalDependencies` 为空，不使用宿主 `access`、通配导入或子项。浏览器模块、递归子项和混合交互使用受信任的同进程包。
- 跨 Tree 共享时，只把已核实无副作用且标记为 `readOnly` 的工具操作名加入 `peerExports`。双方要通过邀请和连接明确授权。使用 `growth.list` 返回的 `peerExports[].capability`，更换制品后重新核对标识。

## 给独立进程分配存储

只申请实际需要的操作和范围。下例在当前制品自己的目录读写 UTF-8 文本。

```json
{
  "environment": [{
    "trait": { "id": "sand.file", "version": 1, "interaction": "call", "operations": ["readFileSync", "atomicWrite"] }
  }],
  "permissions": { "read": ["$storage"], "write": ["$storage"] }
}
```

在 `start` 中取代理，读写放到异步操作里，含写入的工具不能声明为只读。

```js
const files = wiring.use(wiring.declaration.environment[0].trait)
return {
  async save({ text }) {
    await files.atomicWrite({ root: 0, path: 'note.txt', text })
    return files.readFileSync({ root: 0, path: 'note.txt' })
  }
}
```

- 文件代理方法都要等待返回。`root` 是对应读或写列表内从 0 开始的索引。`path` 使用相对路径。也可授权已存在的绝对目录。`$storage` 按制品摘要隔离，新版本不会自动继承旧数据。
- 网络使用 `sand.network` 版本 1、`stream`、`request`，在 `permissions.network` 列出完整 HTTPS 来源，如 `https://example.org`。调用 `await net.request({url})` 得到 `{status,text}`，仅支持 GET，不跟随重定向。
- 进程使用 `sand.process` 版本 1、`mixed`、`spawn`。`permissions.commands` 列出固定的 `{file,args}`，程序使用绝对路径。通过 `await programs.spawn({index:0})` 选择。核对每个程序及参数的实际效果。
- 环境权限在安装时逐项核对，再由用户授权。测试授权内调用和越界拒绝。受限进程仍需可信代码来源。

## 同进程扩展

- 随组件提供技能时，在包内放 `skills/<技能ID>/SKILL.md`，用 YAML 头填写 `name` 和 `description`。启用后用 `skill_list` 查看，用 `skill_read` 验证正文。避免与现有技能同名。
- 模型协议通过 `mokrew.model.adapter` 版本 1、`mixed` 和唯一的协议 `key` 注册。实现 `catalog`、`normalizeUrl`、`catalogModels`、`resolveModel`、`requestBudget`、`request`。`catalog()` 只列出该协议及其预设。有源码时按 `packages/contracts/src/model-providers.ts` 实现并用模拟服务验证，避免在日志或示例中包含密钥。
- 同进程组件需要工作台上下文时按需声明 `access`。例如 `storage` 会提供宿主 Store，权限远大于 `$storage`。同进程包的声明无法限制 JS 本身的宿主权限。
