# 开发第一个 Growth 扩展

用三个文件写一个文本统计工具。完成后，你可以在系统终端调用 `measure`，也可以让 Agent 调用 `text_stats_measure`。两种方式执行同一段代码。

先按[项目结构与运行环境](../development/structure.md)准备 `text.stats` 目录。以下代码与内置 `growth` 技能的独立进程示例一致。已经[用 Agent 创建过扩展](create.md)时，可以直接对照文件并验证结果，保留你自己的修改。

## 第一步，定义包入口

在 `text.stats` 里创建 `package.json`。`type` 指定使用 ES 模块，`exports` 指向稍后要写的入口文件。

```json
{
  "name": "text.stats",
  "version": "1.0.0",
  "type": "module",
  "exports": "./entry.mjs"
}
```

## 第二步，声明扩展能力

在同一目录创建 `growth.json`。这里用 `provides` 声明统计操作，用 `actions` 允许命令行调用，再用 `toolDefinitions` 说明 Agent 该传入什么参数。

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

`isolation` 设为 `process`，统计代码在独立进程中运行。`activation` 同时包含 `startup` 和 `dynamic`，允许墨伴在启动时加载，也可以在运行中启用。统计只使用传入的文字，所以 `environment` 留空。

## 第三步，实现统计函数

创建 `entry.mjs`。墨伴启动扩展时会调用 `start`，从它返回的对象中找到 `measure`。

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

`codePoints` 按 Unicode 码点计数，换行符也计算在内。`lines` 把 Windows 常见的 `\r\n` 视作一次换行。空字符串返回两项零值，缺少 `text` 或传入非字符串时会报错。

## 安装到墨伴

可以在原会话输入 `/growth` 选择内置技能，再用 `@@` 引用 `text.stats` 目录，发送下面的要求。

```text
请检查我写的 text.stats 扩展，核对两个配置文件中的入口路径和版本号是否一致，再检查工具声明。先不要改代码。
检查通过后向我申请安装并启用。生效后请调用 text_stats_measure，统计「墨伴」和「A」两行文字，中间只有一个换行符，末尾没有换行。
```

也可以打开「管理中心 → Growth 管理 → 从目录安装」，选择包含 `growth.json` 的 `text.stats` 文件夹，点击「检查」。核对 ID、版本和权限后选择「安装并启用」。两种方式任选一种即可。

这份示例无需授权访问其他文件、网络或外部程序。如果遇到同名版本或需要重启，请先查看[安装与管理扩展](install.md)。

## 验证两种调用结果

在系统终端里运行下面的命令。单引号内是 JSON，`\n` 表示一个换行符。

```sh
mk growth invoke text.stats measure '{"text":"墨伴\nA"}'
```

预期返回 `{"codePoints":4,"lines":2}`。「墨」「伴」、换行符和「A」共 4 个码点。你还可以把输入改成 `{"text":""}`，确认两项都为 0。

在会话中展开工具记录，确认调用的是 `text_stats_measure`，结果与命令行相同。接下来可以[给扩展添加工作台视图](contracts.md)，让使用者直接在墨伴里查看计数规则。
