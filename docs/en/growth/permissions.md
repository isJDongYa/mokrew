# Isolation and permissions

Start with a separate process. Declare exactly which environment operations the extension needs, then review the corresponding permissions before granting access.

## Scope file access

Add these fields to the declaration to request reads and writes in the component’s own storage.

```json
{
  "environment": [
    { "trait": { "id": "sand.file", "version": 1, "interaction": "call", "operations": ["readFileSync", "atomicWrite"] } }
  ],
  "permissions": { "read": ["$storage"], "write": ["$storage"] }
}
```

Review the request in Growth management or add `--grant` when installing a package whose requested permissions you have checked. Obtain the proxy for the declared Trait. The calls are asynchronous. The root index addresses the corresponding list of granted directories.

```js
const files = wiring.use(wiring.declaration.environment[0].trait)
await files.atomicWrite({ root: 0, path: 'state.txt', text: 'ready' })
const state = await files.readFileSync({ root: 0, path: 'state.txt' })
```

## Other environment capabilities

- `read` and `write` accept existing absolute directories or `$storage` isolated by artifact digest. Text uses UTF-8.
- `sand.network` allows `request({url})` for GET requests to the declared HTTPS origins.
- `sand.process` allows `spawn({index})` for commands listed with the exact executable and arguments. The process runs as the current user.

## Understand trust

Separate processes use Node permissions and IPC. Use additional system isolation for untrusted code. A `local` extension runs JavaScript with host access to files, network and account data. Its `access` declaration governs injected context and cannot restrict all JavaScript behavior. Only grant `--trust` to artifacts you have verified.
