# Traits, tools and views

Declare the public surface in `growth.json` before writing an implementation. Keep the package version and exported entry in `package.json` consistent with the declaration. Use a lowercase letter first in the ID, then lowercase letters, digits, dots or hyphens.

## Define a contract

A Trait describes an interaction by ID, version, interaction type and operations. Declare what your Growth provides and what it requires. Use `wiring.use(trait, provider?)` for a declared capability or `wiring.optional` for an optional one. TypeScript authors can use type-only imports from `@mokrew/growth/sdk`.

| Fields | Purpose |
| --- | --- |
| `activation` | Declare `dynamic`, `startup` or both in the array. Dependencies can still require a restart. |
| `isolation` | New installations default to `process`. Trusted in-process code explicitly declares `local`. |
| `provides`, `needs` | List the contracts implemented and consumed. |
| `environment`, `permissions` | Name environment operations and their permitted scope. |
| `actions` | Expose operations for the workspace or `growth.invoke`. |
| `tools`, `toolDefinitions` | Register tools for agents. Dots and hyphens in the ID become underscores in a generated tool name. |
| `views`, `viewDefinitions` | Map views to operations and optionally provide placement, a shortcut, file extensions or a module. |
| `children`, `resources` | Compose private children, expose specific Traits and read declared resources in a trusted component. |

## Implement an action

Export `start(wiring, context)` and return an object implementing the declared operations. Optionally export `healthy(owner)` and `release(owner)`. Keep process arguments and results JSON-serializable. Standard output belongs to IPC. Normal process dependencies use `call` contracts from other processes.

## Add a view or adapter

A simple view renders the result of a public action. For a full interface, expose a `script` operation through a uniquely keyed `mokrew.web.module` Trait on a browser child. Reference the key in `viewDefinitions[].module`. Export `mount(host, context)` and return a cleanup function if needed. Call `context.invoke(input, operation?)` and release resources on `context.signal`.

A model adapter implements the six operations in `ModelProviders` in `packages/contracts/src/model-providers.ts`. Provide `mokrew.model.adapter` with interaction `mixed` and a unique protocol key. Return the protocol and presets from `catalog()`. See `tests/growth-installation.test.mjs` for working integrations.

## Share across Trees

List only explicitly read-only tool operations in `peerExports`. Use the capability ID from `growth.list` with `peer.invite`. The recipient uses `peer.connect` and `peer.call`. Check the implementation behind each declared read-only action. Grants bind to the specific artifact and stop working after deactivation.
