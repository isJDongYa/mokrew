# Build and run

Build the complete desktop app and terminal commands from one checkout. Work in the repository root so the workspace dependencies resolve together.

## Prepare the toolchain

Use the Node.js version in `.node-version` and its npm. The project targets Apple silicon on macOS, x64 Windows and x64 Linux. On macOS install Xcode Command Line Tools. Native dependencies may require a compiler for your platform.

## Run the application

```sh
npm ci
npm run build
npm run desktop
```

`npm ci` installs the locked dependencies into a clean dependency tree. The build creates the runtime in `dist/tree`. Launch the desktop and check that the session tree and workspace open.

## Check the terminal entry points

From the same checkout, run `node dist/cli.js ver` and `node dist/cli.js --help`. Run `node dist/cli.js tui` to open the terminal UI. Replace `mk` in the [command reference](../guide/reference.md) with `node dist/cli.js` when the global command is unavailable.

## Work on a change

Read the [source map](architecture.md), edit the owning package and rebuild. Run `npm run typecheck` and the tests for that package. If an older runtime is active, finish its work and close it before switching builds.
