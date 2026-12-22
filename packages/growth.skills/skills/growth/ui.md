# 同进程交互面板 · demo.counter

在工作区新建 `demo.counter/`，按标题路径写入四个文件。这个例子将计数保存在运行中的 Growth 内，重建实例后归零。同进程 JS 能访问宿主文件、网络和账户数据。只在可信来源和明确授权下启用。

### `package.json`

```json
{
  "name": "demo.counter",
  "type": "module",
  "version": "1.0.0",
  "exports": "./dist/index.js"
}
```

### `growth.json`

```json
{
  "id": "demo.counter",
  "name": "计数面板",
  "version": "1.0.0",
  "entry": "./dist/index.js",
  "isolation": "local",
  "activation": ["startup", "dynamic"],
  "provides": [
    { "id": "demo.counter.api", "version": 1, "interaction": "call", "operations": ["increment"] }
  ],
  "needs": [], "environment": [], "dependencies": [], "optionalDependencies": [],
  "actions": ["increment"],
  "views": ["counter"],
  "viewDefinitions": [{
    "id": "counter", "label": "计数面板", "operation": "increment",
    "module": "demo-counter", "placement": "navigation"
  }],
  "children": [{
    "name": "ui", "when": "browser",
    "expose": [{
      "id": "mokrew.web.module", "key": "demo-counter",
      "version": 1, "interaction": "call", "operations": ["script"]
    }],
    "declaration": {
      "id": "demo.counter.ui", "version": "1.0.0",
      "entry": "./dist/ui/index.js",
      "browser": { "clientOnly": true, "entries": ["dist/ui/index.js"], "assets": [] },
      "provides": [{
        "id": "mokrew.web.module", "key": "demo-counter",
        "version": 1, "interaction": "call", "operations": ["script"]
      }],
      "needs": [], "environment": [], "dependencies": [], "optionalDependencies": []
    }
  }]
}
```

### `dist/index.js`

```js
export function start() {
  let count = 0
  return { increment() { return ++count } }
}
```

### `dist/ui/index.js`

```js
export function mount(host, { invoke, signal }) {
  const button = host.ownerDocument.createElement('button')
  button.textContent = '点击计数'
  button.addEventListener('click', async () => {
    button.disabled = true
    try {
      const count = await invoke({})
      if (!signal.aborted) button.textContent = '计数 ' + count
    } catch (error) {
      if (!signal.aborted) button.textContent = String(error)
    } finally {
      button.disabled = false
    }
  }, { signal })
  host.append(button)
  return () => button.remove()
}
```

## 对接工作台

- 服务端 `start` 同步返回操作对象。客户端入口放在独立的 `dist/ui/` 目录，导出 `mount(host, context)`。若有第三方 UI 依赖，预先打成浏览器可加载的 ESM。用 `signal` 和返回的清理函数停止订阅、计时器、未完成的工作。
- `viewDefinitions[].module`、子项 `expose` 和 `provides` 的 `key` 完全一致。键须唯一，使用小写字母、数字和短横线，以字母开头，最长 64 个字符。`views` 与 `viewDefinitions[].id` 顺序一致。
- `invoke(input)` 默认调用当前视图绑定的操作。调用其他公开动作使用 `invoke(input, "操作名")`。`context` 还提供 `language`，由文件打开时可读取 `path`、`workspace`、`readOnly`。遵守只读标记。
- 入口可选 `navigation`、`status`、`context`、`settings`。可声明 `"extensions":[".cad"]` 或 `"shortcut":"mod+shift+k"`。同一文件或快捷键有多个匹配时不会直接选定。自定义视图共用 Growth 窗口。

按[安装与验证](install.md)从目录安装。打开导航栏中的「计数面板」，连续点击两次应依次显示 1、2。停用后入口应消失。若看不到入口，核对版本是否已生效、三个模块键和浏览器入口文件名。
