# Build your first Growth extension

Write a text statistics tool in three files. Call `measure` from a system terminal or have an agent call `text_stats_measure`. Both routes execute the same code.

Prepare the `text.stats` folder using [Project structure and runtime](../development/structure.md). This walkthrough uses the separate process example from the built-in `growth` skill, with English labels and messages. If you [created the extension with an agent](create.md), compare your files and verify the results while keeping your own changes.

## Step 1. Define the package entry point

Create `package.json` in `text.stats`. The `type` field selects ES modules. The `exports` field points to the entry file you will write in step 3.

```json
{
  "name": "text.stats",
  "version": "1.0.0",
  "type": "module",
  "exports": "./entry.mjs"
}
```

## Step 2. Declare the extension’s capabilities

Create `growth.json` in the same folder. Use `provides` to declare the counting operation, `actions` to make it callable from the CLI and `toolDefinitions` to describe the arguments an agent should pass.

```json
{
  "id": "text.stats",
  "name": "Text statistics",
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
    "description": "Count Unicode code points and lines in text",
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

Setting `isolation` to `process` runs the calculation in a separate process. The `activation` list includes `startup` and `dynamic` so Mokrew can load the extension at startup or enable it while running. The tool uses only its input text, so `environment` stays empty.

## Step 3. Implement the counting rule

Create `entry.mjs`. When the extension starts, Mokrew calls `start` and looks for `measure` on the object it returns.

```js
export function start() {
  return {
    measure({ text } = {}) {
      if (typeof text !== 'string') throw new Error('text must be a string')
      const lines = text.length ? text.split(/\r\n|\r|\n/u).length : 0
      return { codePoints: Array.from(text).length, lines }
    }
  }
}
```

`codePoints` counts Unicode code points, including line breaks. The `lines` calculation treats a Windows `\r\n` pair as one line break. An empty string yields two zeros. Missing or non-string `text` raises an error.

## Install the extension in Mokrew

In the original chat, type `/growth` and select the built-in skill. Use `@@` to reference the `text.stats` directory and send this request.

```text
Inspect my text.stats extension. Check that the entry paths and versions match in both configuration files, then check the tool declaration. Leave the code unchanged.
If the checks pass, ask to install and enable it. Once active, call text_stats_measure on two lines, “Hi” and “A”, with one line break between them and none at the end.
```

For a manual installation, open **Management center → Growth manager → Install folder**, select the `text.stats` folder containing `growth.json` and inspect it. Check the ID, version and permissions before choosing **Install and enable**. Use either installation method once.

This example needs no grants for other files, network access or external programs. For an existing version or a restart prompt, see [Install and manage extensions](install.md).

## Verify both ways of calling the tool

Run the command below in a system terminal. The single quotes enclose JSON and `\n` represents one line break.

```sh
mk growth invoke text.stats measure '{"text":"Hi\nA"}'
```

Expect `{"codePoints":4,"lines":2}`. H, i, the line break and A make four code points. Try `{"text":""}` as the input to verify that both values are zero.

In the chat, expand the activity to check that `text_stats_measure` ran and returned the same values as the CLI. Next, [add a workbench view](contracts.md) to explain the counting rules inside Mokrew.
