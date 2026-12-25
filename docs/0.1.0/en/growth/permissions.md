# Isolation and permissions

The [text statistics tool](first.md) processes only its input. The [Usage view](contracts.md) returns fixed text. Neither needs to open workspace files, use the network or start other programs. Check any request for those permissions before installing.

## Ask an agent to check permissions

Select the extension folder with `@@` and send this request.

```text
Inspect this extension’s permissions in read-only mode. Do not run or install it. Compare the declaration with the implementation. List the directories, network destinations and programs it can access, and where it uses each permission. Flag unnecessary permissions and tools marked read-only that could write data.
```

Extensions running in a separate process access external resources through scoped interfaces. An in-process extension (`local`) can use Mokrew’s own access to local files, the network and account data. Verify the code’s source and publisher before deciding whether to trust it, even after an agent has checked the code.

## Limit access to the task

| Need | Scope in `growth.json` |
| --- | --- |
| Read and write files | Use `sand.file` with `permissions.read` and `permissions.write`. List existing absolute directory paths or `$storage` separately for reading and writing. |
| Query a service | `sand.network` sends GET requests only to HTTPS origins listed in `permissions.network`. It does not follow redirects. |
| Run a program | `sand.process` selects a program and arguments by index in `permissions.commands`. Verify the absolute path and all arguments. The program runs as the current user. |

## Optional exercise. Save a display preference

To remember whether to show line counts, request only the extension’s own storage. In `growth.json` append `"save"` to both `provides[0].operations` and `actions`. Merge in these fields and keep the existing tool and view declarations.

```json
{
  "environment": [
    { "trait": { "id": "sand.file", "version": 1, "interaction": "call", "operations": ["readFileSync", "atomicWrite"] } }
  ],
  "permissions": { "read": ["$storage"], "write": ["$storage"] }
}
```

In `entry.mjs`, change `start()` to `start(wiring)` and insert the following method before `measure` in the returned object. The value `root: 0` refers to the first directory in the applicable list. In this case, both lists start with `$storage`.

```js
async save({ showLines } = {}) {
  if (typeof showLines !== 'boolean') throw new Error('showLines must be a boolean')
  const files = wiring.use(wiring.declaration.environment[0].trait)
  const file = { root: 0, path: 'settings.json' }
  await files.atomicWrite({ ...file, text: JSON.stringify({ showLines }) })
  return JSON.parse(await files.readFileSync(file))
},
```

## Check the grant and read the value back

When reviewing the update, verify that the only new permissions are read and write access to `$storage`. For CLI installation, `--grant` authorizes declared environment access for a separate process and `--trust` grants trust to in-process code. This example uses only `--grant`.

```sh
mk growth invoke text.stats save '{"showLines":true}'
```

Expect `{"showLines":true}`, read back from the file. The exercise checks persistence alone. `measure` still returns both counts. Since `save` writes a file, do not mark it as read-only if you expose it to agents later.

`$storage` is isolated by the extension’s content digest. A new version starts without the previous settings. Retest the version you plan to ship during [testing and distribution](publish.md).
