# Keys and command palette

If a key behaves unexpectedly, look for an open dialog or text cursor. Many laptops require Fn to pass function keys to the terminal. Use F10 or the command palette to find an equivalent action.

## Navigation and editing

| Focus | Keys | Action |
| --- | --- | --- |
| Any page | F2 | Open the page menu. |
| Navigation | Tab, Shift+Tab | Move to the next or previous control. |
| Navigation | F6, Shift+F6 | Move forward or backward between areas. |
| Session tree | ↑, ↓, Enter | Move and open a session. |
| Session tree | `/`, `n` | Search sessions or start a chat. |
| Chat navigation | `i`, `:` | Start typing or open the command palette. |
| Message box | Enter, Ctrl+J | Send or insert a line break. Enter selects a suggestion first if the menu is open. |
| Editor or menu | Esc | Close suggestions, leave editing or go back one level. |

## Symbols in the message box

| Type | Select |
| --- | --- |
| `/` | A skill. In the tree this key searches sessions. |
| `@` | A file. |
| `@@` | A directory. Type the symbols together. |
| `^` | An instruction. Choose `^goal` to mark this draft as a goal. |

Move with ↑ and ↓, page with Page Up and Page Down, accept with Enter or Tab and close with Esc. When searching for a file or folder, check the hint for Ctrl+G to change scope.

## Function keys in a chat

| Key | Action |
| --- | --- |
| F3 | Choose queue, add to turn or stop. |
| F4 | Choose a model. |
| F5 | Choose permissions or open a pending approval. |
| F7 | Answer optional questions. |
| F8 | Add the current draft directly to the running turn. |
| F9 | Inspect and manage the queue. |
| F10 | Show actions available at the current focus. |

## Command palette

Leave text entry, press `:`, type the command name and press Enter. If a colon appears in your draft, delete it, press Esc to return to navigation and try again.

| Purpose | Commands |
| --- | --- |
| Create or find a session | `:new`, `:switch`, `:search`, `:workspace` |
| Change pages | `:tree`, `:settings`, `:archive` |
| Choose settings | `:provider`, `:model`, `:permission`, `:sysprompt` |
| Control work | `:goal`, `:queue`, `:stop` |
| Inspect requests | `:approval`, `:question`, `:input` |
| Edit or copy | `:edit`, `:copy` |
| Local account and status | `:login`, `:logout`, `:status` |
| Remote connection | `:connect devbox`, `:disconnect` |
| Exit | `:quit` |

Session commands are available on the chat page. Some commands appear only when a matching request or task exists.
