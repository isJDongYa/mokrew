# Trait、工具与视图

[文本统计扩展](first.md)已经能从命令行和会话里调用。这一篇沿着同一个 `measure` 操作，看看两种入口怎样找到它，再给工作台加一个「使用说明」视图。

## 从调用找到实现

打开 `text.stats/growth.json`。先看 `provides`，其中的 `text.stats.api` 是扩展提供的 Trait。它声明接口版本为 1，交互方式为 `call`，可调用的操作包括 `measure`。实现位于 `entry.mjs` 的 `start` 返回值中。

| 调用方 | 使用的名称 | 在哪里声明 |
| --- | --- | --- |
| 另一个 Growth | `text.stats.api` 的 `measure` 操作 | 提供方在 `provides` 声明，使用方在 `needs` 中列出需要的接口和操作。 |
| 系统终端 | `mk growth invoke text.stats measure` | `actions` 列出允许直接调用的操作。 |
| Agent | `text_stats_measure` | `toolDefinitions` 的 `operation` 指向 `measure`，`tools` 列出完整工具名。 |

完整工具名由扩展 ID 和工具短名组成，点号与短横线会转为下划线。`text.stats` 加上 `measure` 就得到 `text_stats_measure`。工具的输入格式和用途写在 `toolDefinitions` 中。只有确认调用不会产生写入等副作用时，才标记 `readOnly: true`。

## 让 Agent 帮你添加视图

使用说明打开时没有文字输入，原来的 `measure` 需要 `text`，因此给视图单独提供一个 `help` 操作。

在会话中输入 `/growth` 选择内置技能，再用 `@@` 选中项目目录，发送下面的要求。也可以直接按下一节手动实现。

```text
给 text.stats 增加一个名为「使用说明」的视图，打开时调用 help，显示两行输入示例和换行计数规则。
保留现有统计工具，不增加文件或网络权限。请核对改动，申请更新，生效后验证原工具及新视图。
```

## 手动声明并实现视图

在 `growth.json` 中，把 `text.stats.api` 的 `operations` 改为 `["measure", "help"]`。再把下面两个字段合入文件的最外层，保留原有的 `actions`、`tools` 和 `toolDefinitions`。

```json
{
  "views": ["help"],
  "viewDefinitions": [
    { "id": "help", "label": "使用说明", "operation": "help" }
  ]
}
```

在 `entry.mjs` 的 `start` 所返回的对象里，把下面的方法放在 `measure` 前面。末尾的逗号用来分隔两个方法。

```js
help() {
  return '墨伴\nA\n\n以上两行之间的换行符也计入字符数，共 4 个码点、2 行。'
},
```

`views` 列出的 ID 与 `viewDefinitions` 的 `id` 一一对应。打开视图时，墨伴调用 `operation` 指定的方法，直接显示返回的文本。

## 验证新视图和原工具

[核对并启用更新](install.md)后，在「管理中心 → Growth 管理」找到「文本统计」，点击「使用说明」。也可以在系统终端分别调用视图和统计操作。

```sh
mk growth invoke text.stats help
mk growth invoke text.stats measure '{"text":"墨伴\nA"}'
```

第一条应显示说明文字，第二条仍应返回 4 个码点、2 行。两个入口都不需要读写文件。若要让工具记住显示偏好，下一步再考虑[隔离与权限](permissions.md)。

## 把视图放到合适的位置

要让上述说明从导航栏打开，并显示在侧边栏，只需修改 `viewDefinitions` 中的那一项。

```json
{ "id": "help", "label": "使用说明", "operation": "help", "placement": "navigation", "surface": "sidebar" }
```

`placement` 指定入口，可选导航栏、状态栏、设置或上下文菜单。`surface` 决定视图打开的位置。

| 值 | 使用方式 |
|---|---|
| `panel`（默认） | 每个视图单独停靠。可拖动标题栏调整布局，也可从窗口菜单打开浮窗或编辑区标签页 |
| `sidebar`、`bottom` | 在侧边或下方打开，适合目录、日志等需要常看的内容 |
| `editor` | 在当前会话或工作区的编辑区打开。配合文件关联和交互模块，可以为不同文件分别打开标签页 |
| `floating`、`window` | 分别使用工作台浮窗和系统独立窗口。独立窗口不可用时，工作台改用浮窗 |
| `message` | 工具成功后在会话中呈现结果卡片。展开卡片无需重复运行工具 |

只展示文字或 JSON 时，视图打开可直接调用操作。请为这种视图选择无副作用的读取操作。需要按钮、表单、图表时，可在会话中用 `/growth` 请 Agent 添加交互模块。自定义界面需要[同进程授信](permissions.md)。同一扩展可声明多个视图，各自使用不同的位置。

会话卡片使用与工具相同的 `operation`，必须提供界面模块，不设置独立入口。只有生成该结果的扩展版本仍在运行时才加载卡片。停用或更新后，原工具结果仍可在会话中查阅。通过 SSH 切换到其他运行端时，工作台保留工具结果，扩展的自定义脚本界面需在安装它的主机上打开。
