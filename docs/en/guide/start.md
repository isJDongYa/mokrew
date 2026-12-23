# Get started

Open a folder, connect a model and start a conversation beside your files. You can explore the workspace before signing in or choosing a model.

![The desktop workspace with a session tree, conversation and PDF](../../assets/screenshots/en/desktop.png)

## Install Mokrew

Choose an available installer on the [download page](https://mokrew.com/?lang=en#download). Sign in on the website when prompted. If an installer is pending, see [Build and run](../development/build.md).

| Platform | Installation |
| --- | --- |
| macOS on Apple silicon | Open the DMG and drag Mokrew into Applications. Use the Tools menu to install the command-line entry points. |
| Windows x64 | Run the installer, then open a new terminal to pick up the commands. |
| Ubuntu x64 | Open the DEB with the system package installer. The package provides the terminal commands. |

In a system terminal, run `mk ver` to check the version. For a keyboard-only start, open the [TUI](tui.md) with `mk tui`.

## Set up the workspace

1. Launch Mokrew. The welcome screens cover language, account, theme, model and default workspace. Skip any step and return to it later.
2. Open the folder that contains the files you want to work on. The folder you choose determines where a new session runs.
3. Open **Settings → Model providers**, connect a provider and choose an available model. A Mokrew sign-in and a model connection serve different purposes. Signing in alone does not configure a provider.

## Start a session

Select the workspace in the session tree. Start a new session and attach a file or selection to the draft. Choose **Read-only** for an initial review. Send the message to create the session.

Keep the file open next to the reply. To let the agent make changes with your approval, switch to [approval mode](permissions.md) and review the proposed operation. Reopen the session from the tree to continue.

## Return to setup

Change your language, theme or default workspace under **Settings → General**. Use the account menu to sign in later. If the first run is interrupted, the welcome screens return on the next regular launch.
