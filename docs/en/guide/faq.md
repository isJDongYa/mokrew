# Troubleshooting

Start with the version, execution host and session state. Use `mk ver` to check the installed command, then `mk st` while the runtime is active.

## Why is the command missing?

On macOS install the CLI from Mokrew’s Tools menu. On Windows and Ubuntu reopen the terminal after installation. Try `mokrew ver`. From a built source checkout, use `node dist/cli.js ver`.

## Why can’t I send a message?

Check that the draft has text, a workspace and a selected model. Run `mk prov test` to test the current provider. Check `mk ap pend` and `mk ss in ls` for actions waiting on you. Resolve them before changing a blocked session.

## Why is work still running?

Leaving the CLI wait does not cancel the turn. Run `mk ss wait` to follow it or `mk ss stop` to stop it. A runtime started with `mk start` stays active until stopped. Check the target and other sessions before using `mk stop`.

## Why is the wrong folder open?

Check the target with `mk st`. Use `mk ws ls` to select the right workspace for a new session. Existing sessions remain associated with their original workspace. Disconnect from SSH if you intended to work locally.

## Why is an extension pending?

Check its dependencies and selected version in Growth management. Some changes need a full restart on the host where you installed the package. See [managing extensions](../growth/install.md).
