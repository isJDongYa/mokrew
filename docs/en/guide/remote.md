# Remote work over SSH

Use a local desktop, browser, CLI or TUI to work with files and tools on another machine. The local runtime manages SSH. The selected remote runtime runs the session.

## Prepare both machines

The local host needs an SSH client. The remote host needs an SSH service and an installation of Mokrew. Check that you can log in normally and run `mokrew ver` in the remote shell. Confirm the host identity before continuing.

## Connect and verify

On desktop or web, open **Management Center → Runtime**, choose SSH and enter the host. Keep using the local browser address. In the TUI use `:connect`. From the local CLI, replace `devbox` with your SSH alias or `user@host`.

```sh
mk start
mk conn devbox
mk st
mk ws ls
```

For a custom port use `ssh://user@host:port`. Mokrew reuses a running remote service or starts the installed runtime. Check the target in `mk st` and select the remote workspace before running a command.

![A spreadsheet and file tree on the connected SSH host](../../assets/screenshots/en/remote.png)

## Know where the work happens

The remote machine needs the project dependencies and any [media tools](media.md). Shell commands use its environment. A persistent terminal also requires a PTY. The local Mokrew account stays on the local host. Model requests still use the configured provider.

## Disconnect

Run `mk disc` in the current CLI context, type `:disconnect` in the TUI or disconnect in the runtime panel. Verify the local target with `mk st`. Stopping the local service closes the connections it owns. To stop the remote service, run `mk stop` on the remote host after checking for other active work.
