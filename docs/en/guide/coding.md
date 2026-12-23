# Code and terminal

Open the project root as your workspace. Keep a conversation, the files being changed and the command output in the same window.

## Set the scope

Reference the relevant directories or select a block of code in the editor. Describe the behavior to preserve and the checks you want to run. Choose read-only mode to investigate, then switch to approval mode when you are ready to edit.

![A project, its conversation and TypeScript editor in Mokrew](../../assets/screenshots/en/code.png)

## Review the change

Read the diff for each file. Compare it with the original request and inspect the affected callers. Expand the activity row to see which tools ran. Edit the code directly or send a follow-up with the relevant selection.

## Verify in the integrated terminal

Open the terminal in the workspace and confirm the working directory and host before running the project's checks. Compare the output with what you expected. Reference the failing lines when you continue the conversation.

![Checks running beside the editor in the integrated terminal](../../assets/screenshots/en/terminal.png)

This terminal runs inside the desktop workspace. On a machine without a graphical session, use [CLI](cli.md) or [TUI](tui.md) from a system shell. For execution on a different computer, see [SSH](remote.md).
