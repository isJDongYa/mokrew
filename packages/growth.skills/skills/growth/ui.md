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
    "module": "demo-counter", "placement": "navigation", "surface": "panel"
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
- 入口可选 `navigation`、`status`、`context`、`settings`。可声明 `"extensions":[".cad"]` 或 `"shortcut":"mod+shift+k"`。同一文件或快捷键有多个匹配时不会直接选定。用 `surface` 选择用户打开后看到的界面。

按[安装与验证](install.md)从目录安装。打开导航栏中的「计数面板」，连续点击两次应依次显示 1、2。停用后入口应消失。若看不到入口，核对版本是否已生效、三个模块键和浏览器入口文件名。

## 选择视图

| `surface` | 用途 |
|---|---|
| `panel` 或省略 | 每个视图有独立的停靠位置，可以拖动、分屏、最大化。重复打开同一个视图会定位到它 |
| `sidebar` | 侧边栏，适合文件树和列表 |
| `bottom` | 下方停靠面板，适合日志、监控 |
| `editor` | 当前会话或工作区的编辑区标签页。设置 `extensions` 和 `module` 后，不同文件可以并排保留为多个标签 |
| `floating` | 可拖动、调整大小或重新停靠的浮动窗口 |
| `window` | 由桌面宿主打开独立系统窗口。宿主不支持或开窗失败时使用浮窗 |
| `message` | 会话工具结果下的交互卡片。只接受可信的 `module`，同一操作只绑定一张卡片 |

插件只声明目标位置。通过 `context.surface` 读取实际呈现方式。用 `host.ownerDocument` 创建节点，绑定事件时传入 `context.signal`。独立窗由宿主负责生命周期，插件无需调用 `window.open`、访问 Electron 或连接本地端口。不同视图能共用同一个浏览器模块。共用模块应按每次 `mount` 分开管理 UI 状态，长期状态保存到 Growth 后端。切换编辑标签、关闭视图或停用插件可能触发清理。

## 会话结果卡片

给现有工具的 `operation` 添加同名操作的视图，在 `views` 中登记 ID，并提供对应的浏览器模块。卡片由工具成功回执触发，不设 `placement`、快捷键或文件关联。例如同一个 `measure` 操作既可以提供统计工具，又可以提供展示统计结果的视图。

```json
{ "id": "statistics", "operation": "measure", "label": "统计结果", "surface": "message", "module": "stats-view" }
```

```js
export function mount(host, { result }) {
  const output = host.ownerDocument.createElement('output')
  output.textContent = result.text
  host.append(output)
  return () => output.remove()
}
```

优先使用 `result.value` 中的结构化数据。大型结果可能只有 `result.text` 摘要。挂载时不得重放工具，用户点击后才调用所需的公开动作。停用或更换制品后，历史消息保留原工具记录，旧卡片不会交给新代码渲染。验证时对比重新进入会话前后的操作计数，并实际测试关闭、切换及停用后的清理。
