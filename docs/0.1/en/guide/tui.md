# Your first keyboard-only session

The TUI is an interactive workbench in your system terminal. On a machine without a graphical desktop you can browse sessions, draft messages, switch tasks and handle approvals in one window.

## Open the workbench

Run the following in macOS Terminal, Windows Terminal or a Linux terminal. If you want tasks to keep running after you leave the TUI, run `mk start` first to keep the local runtime available.

```sh
mk tui
```

The hints at the bottom change with the current focus. Press F2 for the page menu. Choose **Session tree** to find a workspace or **Chat** to return to a conversation.

![The Mokrew TUI in macOS Terminal with a conversation, a follow-up draft and keyboard hints](../../assets/screenshots/en/tui.png)

## Check where the cursor is

- **Navigating.** Move with the arrow keys and open with Enter. F2 changes pages. F10 shows actions available here.
- **Typing.** Your keystrokes go into the draft. To issue a command, press Esc to leave the editor, then type `:` to open the command palette.
- **In a menu.** Esc closes the current menu first. If the cursor is still in the message box, press Esc again to return to navigation.

## Start a session

1. Press F2, select **Session tree**, move to the workspace and press `n` for a new chat. If needed, add the current directory from a shell with `mk ws add .` first.
2. For a new connection, run `:provider` while navigating the session tree to configure a provider. To choose an existing connection, run `:provider` on the chat page.
3. In the chat, press F4 to choose a model and F5 to select **Read only**. To change the system prompt, run `:sysprompt` before sending your first message.
4. In chat navigation, press `i`. Once you see the text cursor, start entering your draft.

## Reference a file and send

Type `@` and part of a filename in the message box. Use ↑ and ↓ to choose a match and Enter to accept it. Once the file label appears, type “List the three key findings in this file and cite their sources.” Press Enter with the suggestion menu closed to send.

Use `@@` for a directory, `/` for a skill and `^` to choose `^goal`. Ctrl+G switches the file search scope where available. For a line break, use Ctrl+J or Shift+Enter if your terminal supports it.

## Continue or leave

Type a follow-up in the same chat. To return to the tree, leave text entry and press Esc again, or use F2 to choose a page. Use `:quit` to exit. See [Switch sessions and control tasks](tui-tasks.md) to follow work in progress.
