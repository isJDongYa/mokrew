# Frequently asked questions

Start by checking the host, workspace and session title. If a file looks wrong, pause further saves and keep both the original and the current copy.

## I signed in. Why can’t I send a message?

Set up the model connection separately from your Mokrew sign-in. Test the connection in **Settings → Model providers**, then choose an available model below the message box. Handle any pending approval or required input first. See [Models and system prompts](models.md).

## Why is an option missing when I type @ or /?

Put the cursor in the message box and type a plain keyboard symbol at the start of a line or after a space. Use `@` for files, `@@` for folders and `/` for skills. Check the workspace for missing files. In the TUI session tree, `/` searches chats. Enter the message box first to choose a skill. See [Messages and references](references.md).

## The agent replied. Why is my file unchanged?

Check whether the reply was a suggestion or the agent saved an edit. Name the working copy and location to change and choose appropriate [session permissions](permissions.md). Expand the activity to check the write result. For typing your own changes, click **Edit** at the lower right of the editor.

## What if the layout changes or content disappears after saving?

Compatibility testing is incomplete. Preserve the current file and stop overwriting it. Open your backup in the original application and check that it is complete. If a local backup exists, restore it to a separate copy first. See [Save, verify and recover files](saving.md).

## Is the agent still working or waiting for me?

Read the most recent activity. Check any **Waiting for approval** request and fill in or decline required forms. Optional questions can wait. If the parent is waiting for a subtask, expand the [child sessions](subagents.md) and check for pending requests.

**Checking** means Mokrew is verifying the turn’s result. For **Auto-continue**, inspect the outstanding [goal](goals.md) requirements before deciding whether to add instructions or pause.

## What if my system terminal cannot find mk?

Try `mokrew ver`. On macOS, install the command-line entry from Mokrew’s **Tools** menu. On Windows or Ubuntu, open a new terminal after installation. Over SSH, check the installation on the machine where you run the command.

## Why did the task keep running after I stopped waiting?

Esc and Ctrl+C leave the CLI waiting screen. The task can continue. Use `mk ss wait` to follow it again and `mk ss stop` to stop the current turn. `mk stop` stops the whole local runtime. See [Manage tasks and sessions](cli-tasks.md).

## Where did my workspace or chat go?

Check the host in the lower left or run `mk st`. Return to the correct [local or remote workspace](remote.md), expand the session tree and check **Archive** if needed. Changing the default workspace leaves old sessions in their original location.

## Can I build extensions with just the installed app?

Yes. In a workspace linked to a folder, type `/growth`, select the built-in skill and describe the feature. The agent can create the project, check the required runtime and ask you to approve installation. Try the [text statistics example](../growth/create.md) first.

## I chose Later. Do I have to install again?

No. Mokrew keeps the selected version, and the original session resumes verification after the runtime restarts. Save files and let other work finish. Open **Management center → Growth manager**, choose **Restart to apply extensions** and confirm. For a remote host, restart the runtime from its original launcher.

If the extension still shows **Pending enable**, ask the agent to check the loaded version and startup errors. If you only changed the project files, review and confirm the update first. See [Install and manage extensions](../growth/install.md).
