# Project structure and runtime

Start a third-party Growth project with an installed copy of Mokrew and a folder of your own. The first two sections prepare the text statistics extension. The source map at the end is for changes to Mokrew itself.

## Identify the machine running the extension

Check the host in the lower left of the workbench or run `mk st` in a system terminal. When working over [SSH](../guide/remote.md), prepare both the extension directory and its runtime on the remote machine.

The text statistics example runs in a separate process and requires **Node.js 26 or later** with permission isolation support. Check its version and path under **Management center → Environment**. After installing Node.js, select **Detect again**. If necessary, use **Add program…** to select and verify the executable.

## Prepare the extension folder

Create `text.stats` in your [workspace](../guide/workspace.md). Include only the files the extension needs. The next chapter walks through all three.

| File | Purpose | What to check |
| --- | --- | --- |
| `package.json` | Defines the package name, version and JavaScript entry point. | `exports` points to a file that exists. |
| `growth.json` | Describes loading, operations and permissions. | The version matches `package.json`. Both `entry` and `exports` point to the same file. |
| `entry.mjs` | Implements the counting rule. | The exported `start` function returns the declared operations. |

Reuse the folder if you [created it with an agent](../growth/create.md). The example has no external dependencies, so you can skip `npm install`. For your own TypeScript project, compile the JavaScript entry point before installation. Mokrew loads the compiled files you supply.

You can now [build your first Growth](../growth/first.md) using the installed app alone.

## Find an implementation in Mokrew’s source

For changes to Mokrew itself, start with `tree.json` at the repository root. It lists components, entry points and host access. Choose a directory based on the behavior you want to change.

| Area | Location |
| --- | --- |
| Startup and runtime | `packages/seed`, `packages/tree` |
| Declarations, interfaces and connections | `packages/growth`, `packages/trait`, `packages/bond` |
| Files, network and processes | `packages/soil` composes the environment. `packages/sand.*` provides individual resources. |
| Extension installation, activation and tool registration | `packages/growth.extensions` |
| Desktop, workbench and terminal clients | `packages/growth.desktop`, `packages/growth.web`, `packages/growth.cli`, `packages/growth.tui` |
| Built-in development skill and examples | `packages/growth.skills/skills/growth` |
| Build scripts and integration tests | `scripts/`, `tests/` |

Follow [Build and run from source](build.md) to set up the toolchain.
