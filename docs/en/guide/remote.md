# Connect to a remote host over SSH

When files live on an office computer or a project only runs on a server, control Mokrew from your own device while file operations, commands and tools run on the remote machine.

## Prepare both machines

Your local computer needs an SSH client. The remote machine needs SSH enabled and Mokrew installed. Confirm you can sign in as usual, then run `mokrew ver` in the remote terminal. If the command is missing, check that the command-line entry is installed there.

Have the host alias, `user@host` or `ssh://user@host:port` supplied by your administrator ready. Verify the host identity on your first connection.

## Choose where to connect

**Desktop or web.** Open **Management center → Runtime**. Enter the target in **SSH host**, click **Connect** and follow the SSH authentication prompts. Your browser keeps its local address.

![SSH host and connection status in the Runtime panel](../../assets/screenshots/en/remote-settings.png)

**System terminal.** Run the following locally, replacing `devbox` with your host. Check the connection before listing workspaces.

```sh
mk start
mk conn devbox
mk st
mk ws ls
```

**TUI.** Press Esc to leave text entry, then use `:connect devbox`. Check the connection with `:status` and select a workspace with `:workspace`.

## Confirm which machine holds the files

Look for **Remote** and the hostname at the lower left. Open a familiar file in the remote workspace and check it in **Read only** first. Identically named folders on two machines may contain different versions.

![The connected host is shown at the lower left and the workbook is open from its remote workspace](../../assets/screenshots/en/remote.png)

Project dependencies, media tools and files needed by the task must be on the remote host. When adding a remote workspace from the CLI, use its absolute path, for example `mk ws add "/srv/Office Practice"`. A relative path is resolved on the remote host. Your Mokrew account is managed locally. Model requests go to the configured provider.

## Reconnect or switch back to local

After an unexpected disconnection, reconnect and inspect the original session’s activity. Check whether the action finished before sending it again, especially for file writes.

To return to local work, choose **Disconnect** in the Runtime panel, run `mk disc` in the CLI or use `:disconnect` in the TUI. Check the status and workspace again. Disconnecting leaves the remote service available for other users.
