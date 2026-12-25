# Build and run from source

Build the complete desktop application and terminal clients when working on Mokrew itself. For a third-party extension, you can create and test the project with [an installed copy of Mokrew](../growth/first.md).

## Prepare the toolchain

Open a system terminal in the Mokrew repository root. Look for `tree.json`, `package.json`, `package-lock.json` and `packages/` together. If you are in the `text.stats` project, change to the Mokrew repository first.

Use the Node.js version specified in `.node-version` and its npm. Local builds use the host architecture. Supported targets are macOS on Apple silicon (ARM64) or Intel (x64), Windows x64, Linux x64 (amd64) and Linux ARM64 (arm64). On macOS, install Xcode Command Line Tools. Native dependencies may require platform-specific compilers.

## Build and launch the desktop app

For the first build, run these commands in order. `npm ci` reinstalls dependencies from the lockfile. Let any other development tasks using those dependencies finish first.

```sh
npm ci
npm run build
npm run desktop
```

The built runtime is in `dist/tree`. In the desktop window, expand the session tree, open a workspace and check the loaded extensions in **Management center → Growth manager**.

## Check the terminal clients

Open a second terminal at the same repository root. Invoke the freshly built CLI directly so you know which version you are testing.

```sh
node dist/cli.js ver
node dist/cli.js --help
node dist/cli.js tui
```

The first two commands show the version and help. The third opens the terminal workbench. Substitute `node dist/cli.js` for `mk` in the [command reference](../guide/reference.md).

## Make and verify a change

Locate the module with the [source map](structure.md). After editing it, check types, rebuild and run the relevant tests. For a change to extension installation, for example, run the following.

```sh
npm run typecheck
npm run build
node --test tests/growth-installation.test.mjs
```

Save your work and finish running tasks before switching builds. Reopen the app and check the affected clients. See [Contributing and versioning](contribute.md) before submitting a change.
