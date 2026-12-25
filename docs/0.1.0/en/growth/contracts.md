# Traits, tools and views

The [text statistics extension](first.md) works from the CLI and in chat. Trace how both reach `measure`, then add a **Usage** view to the workbench.

## Trace a call to its implementation

Open `text.stats/growth.json`. Under `provides`, the Trait `text.stats.api` declares version 1, interaction `call` and the operation `measure`. In `entry.mjs`, the object returned by `start` contains the implementation.

| Caller | Name used | Where it is declared |
| --- | --- | --- |
| Another Growth | `measure` on `text.stats.api` | The provider declares it in `provides`. The caller lists the interface and operations in `needs`. |
| System terminal | `mk growth invoke text.stats measure` | `actions` lists operations available for direct calls. |
| Agent | `text_stats_measure` | `operation` in `toolDefinitions` points to `measure`. The `tools` array lists the full tool name. |

The full name combines the extension ID and short tool name, replacing periods and hyphens with underscores. Combining `text.stats` with `measure` gives `text_stats_measure`. Describe the tool’s inputs and purpose in `toolDefinitions`. Use `readOnly: true` only after confirming the call has no side effects such as writing data.

## Ask the agent to add a view

Opening the Usage view supplies no input text. Because `measure` requires `text`, give the view its own `help` operation.

Select the built-in skill with `/growth` and the project folder with `@@`, then send the request below. To write the change yourself, continue to the next section.

```text
Add a view called “Usage” to text.stats. Call help when it opens and show a two-line input example and the line break counting rule.
Keep the existing tool and the current file and network permissions. Check the changes, request an update, then verify both the original tool and the new view.
```

## Declare and implement the view manually

In `growth.json`, change `operations` on `text.stats.api` to `["measure", "help"]`. Merge these two fields at the top level and keep the existing `actions`, `tools` and `toolDefinitions`.

```json
{
  "views": ["help"],
  "viewDefinitions": [
    { "id": "help", "label": "Usage", "operation": "help" }
  ]
}
```

In `entry.mjs`, place this method before `measure` in the object returned by `start`. The trailing comma separates the methods.

```js
help() {
  return 'Hi\nA\n\nThe line break counts as one character. Total for the two lines above is 4 code points and 2 lines.'
},
```

Each ID in `views` matches an `id` in `viewDefinitions`. Opening the view calls the method named by `operation` and displays the returned text.

## Test the view and the original tool

After [reviewing and enabling the update](install.md), find **Text statistics** under **Management center → Growth manager** and click **Usage**. You can also call the view and the calculation separately in a system terminal.

```sh
mk growth invoke text.stats help
mk growth invoke text.stats measure '{"text":"Hi\nA"}'
```

The first command should display the instructions. The second should still return four code points and two lines. Neither operation needs file access. To store a display preference, continue to [Isolation and permissions](permissions.md).
