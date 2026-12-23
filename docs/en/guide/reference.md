# Command reference

Use `mk --help` for top-level commands and `mk ss ct --help` for a specific operation. Full names and aliases can be mixed. Substitute your own list numbers and IDs.

## Sessions and output

| Task | Full command | Short form |
| --- | --- | --- |
| Last turn | `mokrew session content` | `mk ss ct` |
| First turn | `mokrew session content 1` | `mk ss ct 1` |
| Search sessions | `mokrew session list query` | `mk ss ls query` |
| Session tree | `mokrew session tree` | `mk ss tree` |
| Rename a session | `mokrew session rename name` | `mk ss rename name` |
| Move an empty session | `mokrew session move 2` | `mk ss move 2` |
| Show the queue | `mokrew session queue` | `mk ss queue` |
| Full first turn | `mokrew session content 1 --full --json` | `mk ss ct 1 --full --json` |
| Tool output | `mokrew session output <resource-id>` | `mk ss output <resource-id>` |
| All turns | `mokrew session content list` | `mk ss ct ls` |
| Session status | `mokrew session status` | `mk ss st` |
| Approval mode | `mokrew session permission approval` | `mk ss perm ask` |

## Models and prompts

| Task | Full command | Short form |
| --- | --- | --- |
| Providers | `mokrew provider list` | `mk prov ls` |
| All providers | `mokrew provider list --all` | `mk prov ls --all` |
| Test the provider | `mokrew provider test` | `mk prov test` |
| Models | `mokrew session model list` | `mk ss mdl ls` |
| Thinking levels | `mokrew session thinking list` | `mk ss th ls` |
| System prompts | `mokrew sysprompt list` | `mk sp ls` |
| Select prompt 2 | `mokrew sysprompt use 2` | `mk sp use 2` |
| Current prompt | `mokrew sysprompt show` | `mk sp show` |
| Reset prompt | `mokrew sysprompt reset` | `mk sp reset` |

Choose a system prompt on the new-session screen. `mk sp show --body` shows the prompt before variable substitution. `mk sp reset` keeps draft text, references and the goal marker. `mk msg clear` clears the entire draft. The prompt and its language stay bound to the session after the first send.

## Drafts and goals

| Task | Full command | Short form |
| --- | --- | --- |
| Edit last message | `mokrew message edit` | `mk msg edit` |
| Queue the draft | `mokrew message queue` | `mk msg queue` |
| Steer the current turn | `mokrew message steer` | `mk msg steer` |
| Send draft | `mokrew message send` | `mk msg send` |
| Remove reference 1 | `mokrew reference remove 1` | `mk ref rm 1` |
| Pending requests | `mokrew approval pending` | `mk ap pend` |
| Answer questions | `mokrew question answer` | `mk que ans` |
| Archived sessions | `mokrew archive list` | `mk arc ls` |
| Read archive | `mokrew archive show 1` | `mk arc show 1` |
| Pending tool input | `mokrew session input list` | `mk ss in ls` |

`mk msg` shows the draft. Use `mk ref ls` to inspect references and `mk sk ls` to list skills. `mk ref sk 2` requires the selected skill for this turn. Use `mk msg -- send` or `mk ref -- ls` if the text or filename is also a command.

`mk msg edit` restores the previous opening message and references. Change it with `mk msg "new text"` and send to replace and rerun that turn, or clear to cancel editing.

`mk goal set` marks the draft as a goal. `mk goal unset` removes the marker while keeping text and references. `mk msg send` submits the goal with text and follows its checks. Manage it with `mk goal show`, `mk goal edit <text>` or `mk goal clear`.

## Queues and archives

Use `mk ss queue` to obtain stable IDs. Reordering does not change them.

| Action | Command |
| --- | --- |
| Edit in place | `mk ss queue edit Q2 "new text"` |
| Move to front | `mk ss queue move Q2 1` |
| Steer the active turn | `mk ss queue steer Q2` |
| Return to draft | `mk ss queue withdraw S3` |
| Remove one | `mk ss queue remove Q2` |
| Requeue undelivered steering | `mk ss queue recover S3` |
| Pause or resume | `mk ss queue pause`, `mk ss queue resume` |
| Clear ordinary queued messages | `mk ss queue clear` |

Archive with `mk ss shelve`. Find the entry using `mk arc ls`. Restore with `mk arc restore <id>`. **`mk arc delete <id>` permanently deletes it.**

## Answer questions

`mk que ls` shows optional questions. In `mk que ans` use `:g` to refresh, `:g 2` to switch groups, `:s` to skip one, `:send` to submit the group, `:skip` to skip the group or `:q` to discard the answers. A reply during a run steers the next model request. After completion it starts another turn.

For scripts, get IDs with `mk que ls --json`. Submit the group with `mk que ans <id> --from answers.json` or use `--from -` for stdin. Supply an ordered array like `[{"selected":["Engineering"]},{"text":"Next week"},null]`. A null value skips the question. Answering a question never approves an operation. See [permissions](permissions.md).
