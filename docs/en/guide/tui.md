# Terminal workspace

Run `mk tui` in a system terminal to work interactively without a graphical desktop. It shares the local runtime with the desktop application.

![Mokrew TUI in macOS Terminal](../../assets/screenshots/en/tui.png)

## Navigate with the keyboard

Search the session tree with `/`. Press Enter to open a session or select a workspace and press `n` to start a draft. Esc returns to navigation. The available commands depend on focus.

| Key | In a session |
| --- | --- |
| F3 | Choose queue, steer or stop while running. Return to the composer and press Enter to send. |
| F4 / F5 | Choose a model or permission mode. |
| F7 / F8 | Answer questions or steer the active turn. |
| F9 | Manage the queue. Enter saves an edit and Esc cancels it. |
| F10 | Show actions for the current selection. |

## Use the command palette

Press `:` to open the palette. Use `:new`, `:switch`, `:search` or `:workspace` to change context. Use `:provider`, `:model` and `:sysprompt` for session configuration. A model chosen on the home screen applies to that workspace’s draft.

`:edit` loads the previous message. Repeat to cancel. `:copy` copies a message, reply or code block when your terminal allows OSC 52. Manage saved approvals with `:approval`.

## Account and exit

Use `:login`, `:logout` and `:status` for the local account. [SSH](remote.md) changes the execution host while account management stays local. Leave with `:quit` or Ctrl+C. To keep a runtime active after you exit, run `mk start` in another terminal first.
