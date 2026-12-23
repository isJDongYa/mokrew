# Create a Growth

Build a small third-party extension that exposes an action, an agent tool and a view. The generated action runs locally without a model or a network request.

## Generate the project

Complete [Build and run](../development/build.md) first. Use the repository root and an unused directory name. The runtime needs Node 26 for the restricted process. The examples use a POSIX shell and `mk`. For a source checkout substitute `node dist/cli.js` for `mk`.

```sh
npm run growth -- create ./calendar
npm run growth -- verify ./calendar
npm run growth -- pack ./calendar ./calendar.growth
npm run growth -- verify ./calendar.growth
```

The directory name becomes the ID. `entry.mjs` implements `greet`. `growth.json` declares its action, tool and view. `package.json` supplies the version and entry point. Compare the two verification results. Both should identify the same content.

## Install and call it

Start a local runtime with `mk start` if needed. Check `mk st` and run `mk growth inspect ./calendar.growth`. Replace `<SHA-256>` in each command with the verified `evidence` value. Never accept a digest from an unverified download without checking its source.

```sh
mk growth install ./calendar.growth --digest '<SHA-256>'
mk growth invoke calendar greet '{"name":"Mokrew"}'
mk growth list
```

The action returns `Hello, Mokrew`. Look for `calendar` in the installed list. The agent tool is `calendar_greet` and the view is `hello`.

## Check the lifecycle

Disable and re-enable your extension to check that the action returns. The last two commands remove the installed test version. The project directory stays in place.

```sh
mk growth disable '<SHA-256>'
mk growth enable '<SHA-256>'
mk growth disable '<SHA-256>'
mk growth uninstall '<SHA-256>'
```

Continue with [Traits, tools and views](contracts.md) to change the public interface or [test a development mount](publish.md).
