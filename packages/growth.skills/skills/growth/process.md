# 独立进程示例 · text.stats

在工作区新建 `text.stats/`，把下面三个文件放在同一目录。此例无需外部依赖和宿主权限。运行端需有可用的 Node 26。已有项目可以只借用契约和注册方式。

### `package.json`

```json
{
  "name": "text.stats",
  "version": "1.0.0",
  "type": "module",
  "exports": "./entry.mjs"
}
```

### `growth.json`

```json
{
  "id": "text.stats",
  "name": "文本统计",
  "version": "1.0.0",
  "entry": "./entry.mjs",
  "isolation": "process",
  "activation": ["startup", "dynamic"],
  "provides": [
    { "id": "text.stats.api", "version": 1, "interaction": "call", "operations": ["measure"] }
  ],
  "needs": [],
  "environment": [],
  "dependencies": [],
  "optionalDependencies": [],
  "actions": ["measure"],
  "tools": ["text_stats_measure"],
  "toolDefinitions": [{
    "name": "measure",
    "operation": "measure",
    "description": "统计文本的 Unicode 码点数和行数",
    "readOnly": true,
    "parameters": {
      "type": "object",
      "properties": { "text": { "type": "string" } },
      "required": ["text"],
      "additionalProperties": false
    }
  }]
}
```

### `entry.mjs`

```js
export function start() {
  return {
    measure({ text } = {}) {
      if (typeof text !== 'string') throw new Error('text 必须是字符串')
      const lines = text.length ? text.split(/\r\n|\r|\n/u).length : 0
      return { codePoints: Array.from(text).length, lines }
    }
  }
}
```

## 改成你的工具

- Growth ID 以小写字母开头，使用小写字母、数字、点或短横线。两个文件的三段式版本号须相同，`exports` 要指向 `entry`。入口是可执行的 JS 文件，TypeScript 先编译。
- `start(wiring, context)` 返回实现全部 `provides[].operations` 的对象。可导出 `healthy(owner)` 和 `release(owner)`。独立进程允许异步启动和释放。参数和结果须可 JSON 序列化，标准输出留给 IPC。
- `actions` 控制可直接调用的操作。每个 `toolDefinitions[].operation` 必须已在 `provides` 中声明。工具名以 Growth ID 加下划线和工具短名组成，将点与短横线转成下划线，长度最多 64。按定义顺序列在 `tools` 中。仅对无副作用的操作标记 `readOnly`。
- 只展示操作结果时可加 `"views":["summary"]` 与 `"viewDefinitions":[{"id":"summary","label":"摘要","operation":"summary"}]`。同时声明并实现能接受空对象的 `summary` 操作。需要输入控件时参考[交互面板](ui.md)。

按[安装与验证](install.md)装配后，用 `mk growth invoke text.stats measure '{"text":"墨伴\nA"}'` 检查结果。应返回 `{"codePoints":4,"lines":2}`。再调用智能体工具 `text_stats_measure`，确认同样的输入得到相同结果，并测试空字符串与错误输入。
