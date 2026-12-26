# 隔离与权限

[文本统计扩展](first.md)只处理传入的文字，[使用说明视图](contracts.md)也只返回固定内容。两者都无需打开工作区文件、联网或启动其他程序。安装时如果看到这些请求，请先停下来核对。

## 让 Agent 检查权限

用 `@@` 选中扩展文件夹，在会话中发送下面的要求。

```text
请只读检查这个扩展的权限，不运行代码，不安装。对照声明和实现，列出它能访问哪些目录、网络地址和外部程序，说明每项权限用在哪里。找出可以去掉的权限，以及标为只读却可能写入数据的工具。
```

独立进程扩展通过限定范围的接口访问外部资源。同进程扩展（`local`）能以墨伴自身的权限访问本机文件、网络和账号数据。请核实代码来源，再决定是否授信。Agent 的检查不能替代对发布方的核实。

## 按用途限定访问范围

| 需要做什么 | 在 `growth.json` 中限定范围 |
| --- | --- |
| 读写文件 | `sand.file` 配合 `permissions.read` 和 `permissions.write`，分别列出允许读、写的已有绝对目录或 `$storage`。 |
| 查询网络 | `sand.network` 只向 `permissions.network` 列出的 HTTPS 来源发送 GET 请求，不跟随重定向。 |
| 运行程序 | `sand.process` 只能按索引选用 `permissions.commands` 里的程序和参数。确认绝对路径和完整参数，程序会以当前用户身份运行。 |

## 可选练习，保存一项显示偏好

假设要保存「是否显示行数」这个偏好，只需要扩展自己的存储空间。先在 `growth.json` 的 `provides[0].operations` 和 `actions` 两个数组中分别追加 `"save"`，再合入下面的字段。保留原有的工具和视图声明。

```json
{
  "environment": [
    { "trait": { "id": "sand.file", "version": 1, "interaction": "call", "operations": ["readFileSync", "atomicWrite"] } }
  ],
  "permissions": { "read": ["$storage"], "write": ["$storage"] }
}
```

把 `entry.mjs` 中的 `start()` 改成 `start(wiring)`，将下面的方法放在返回对象的 `measure` 前面。`root: 0` 指向对应列表的第一个目录，这里读写的都是 `$storage`。

```js
async save({ showLines } = {}) {
  if (typeof showLines !== 'boolean') throw new Error('showLines 必须是布尔值')
  const files = wiring.use(wiring.declaration.environment[0].trait)
  const file = { root: 0, path: 'settings.json' }
  await files.atomicWrite({ ...file, text: JSON.stringify({ showLines }) })
  return JSON.parse(await files.readFileSync(file))
},
```

## 核对授权与读写结果

核对更新时，确认只增加了 `$storage` 的读写权限。用 CLI 安装时，`--grant` 用于授予独立进程声明的环境权限，`--trust` 用于信任同进程代码。这个示例只用到前者。

```sh
mk growth invoke text.stats save '{"showLines":true}'
```

预期返回 `{"showLines":true}`，这是从文件中重新读取的值。这个练习只验证偏好能否保存，`measure` 仍返回字符数和行数。`save` 会写入文件，日后把它提供给 Agent 时不能标为只读。

`$storage` 按扩展内容摘要隔离，新版不会自动继承旧版设置。[调试与分发](publish.md)时，记得用待交付的版本重新测试。
