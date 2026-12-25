# Coding and terminals

Use the project root as your workspace. Keep the chat, editor and terminal together as you locate an issue, make changes and run the checks.

## Define the scope

Reference a directory with `@@` or a file with `@`. To discuss a function, select it in the editor, right-click and choose **Add to conversation**. Specify the behavior to preserve, the files the agent may change and the commands that will verify the result.

![The file tree, a coding request and the source file open together](../../assets/screenshots/en/code.png)

## Divide the work

Start with **Read only** to trace callers. Once the plan is clear, switch to **Approval** for edits to the specified files. Expand the activity in the conversation and open the files to continue editing. Use [separate sessions](agents.md) for parallel tasks and assign one writer per file.

## Test in the terminal

Open **Terminal** on the left, check the host and current directory and run the project’s usual checks. Bring failing output and the relevant file back to the chat. To attach a supported external terminal, open **Management center → External terminals**, choose a target and confirm. Disconnect there when finished.

![Project test output in the integrated terminal](../../assets/screenshots/en/terminal.png)

Without a graphical desktop, use the [CLI](cli.md) or [TUI](tui.md) in a system terminal. To work on another host, see [SSH connections](remote.md).
