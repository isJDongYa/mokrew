# CLI command reference

Use `mokrew` or `mk` and mix long and short command names as needed. Run `mk --help` for categories, `mk ss --help` for session commands and `mk ss ct --help` for a specific action. Replace sample numbers and IDs with your own.

## Runtime, workspaces and sessions

| Action | Command |
| --- | --- |
| Show the version and current connection | `mk ver`, `mk st` |
| Keep the local runtime running or stop it | `mk start`, `mk stop` |
| Sign in, sign in without opening a browser or sign out | `mk login`, `mk login --no-browser`, `mk logout` |
| Connect over SSH or return to the local host | `mk conn devbox`, `mk disc` |
| Open the terminal workbench | `mk tui` |
| Add the current directory, list or select a workspace | `mk ws add .`, `mk ws ls`, `mk ws use 1` |
| Go to Chat home, search sessions or switch sessions | `mk ss new`, `mk ss ls keyword`, `mk ss use 2` |
| Show parent and child sessions or current status | `mk ss tree`, `mk ss st` |
| Rename a session or move an empty session | `mk ss rename Briefing`, `mk ss move 2` |
| Archive, list, inspect or restore a session | `mk ss shelve`, `mk arc ls`, `mk arc show 1`, `mk arc restore 1` |

## Models and system prompts

| Action | Command |
| --- | --- |
| List connected providers or all presets | `mk prov ls`, `mk prov ls --all` |
| Connect, select and test a provider | `mk prov link 1 --key-stdin`, `mk prov use 1`, `mk prov test` |
| List models or choose one | `mk ss mdl ls`, `mk ss mdl use 1` |
| List reasoning levels or choose one | `mk ss th ls`, `mk ss th use 1` |
| List prompts or select one on Chat home | `mk sp ls`, `mk sp use 2` |
| Inspect the prompt, read its text or reset to the default | `mk sp show`, `mk sp show --body`, `mk sp reset` |

## Drafts, references and goals

| Action | Command |
| --- | --- |
| View a draft, set the text or read from standard input | `mk msg`, `mk msg "Message"`, `mk msg --from-stdin` |
| Reference a file or folder | `mk ref ./Report.pdf`, `mk ref ./Reports` |
| List skills or reference one | `mk sk ls`, `mk ref sk document` |
| Inspect references or remove the first | `mk ref ls`, `mk ref rm 1` |
| Mark or unmark a goal draft | `mk goal set`, `mk goal unset` |
| Send the draft and wait for a reply | `mk msg send` |
| View or edit a submitted goal | `mk goal show`, `mk goal edit "All updated requirements"` |
| Pause, resume or clear a goal | `mk goal pause`, `mk goal resume`, `mk goal clear` |
| Load the previous message or clear the draft | `mk msg edit`, `mk msg clear` |

Use `--` if a filename or message matches a subcommand. For example, `mk msg -- send` sets the body to the word “send”. `mk ref -- ls` references a file named “ls”.

## Growth extensions

| Action | Command |
| --- | --- |
| Reference the built-in extension development skill | `mk ref sk growth` |
| Inspect an extension directory or list version states | `mk growth inspect ./text.stats`, `mk growth list` |
| Call the public action in the text statistics example | `mk growth invoke text.stats measure '{"text":"Hi"}'` |

Start by [creating an extension in a chat](../growth/create.md). For manual installation, change confirmation and testing, see [Testing and distribution](../growth/publish.md).

## Queuing, adding instructions and stopping

| Action | Command |
| --- | --- |
| Queue work or add to the current turn | `mk msg queue "Next task"`, `mk msg steer "Additional instructions"` |
| View the queue or move Q2 to the front | `mk ss queue`, `mk ss queue move Q2 1` |
| Edit a queued item or add it to the current turn | `mk ss queue edit Q2 "New text"`, `mk ss queue steer Q2` |
| Return an addition to the draft or requeue an undelivered one | `mk ss queue withdraw S3`, `mk ss queue recover S3` |
| Remove one message or clear the regular queue | `mk ss queue rm Q2`, `mk ss queue clear` |
| Pause or resume the regular queue | `mk ss queue pause`, `mk ss queue resume` |
| Resume waiting or stop the current turn | `mk ss wait`, `mk ss stop` |

Queue commands use message IDs, which stay the same when you move an item. `mk ss queue clear` preserves additions to the current turn, goals and collaboration requests.

## Activity and results

| Action | Command |
| --- | --- |
| Read the latest turn, specific turns or the list of turns | `mk ss ct`, `mk ss ct 1 3`, `mk ss ct ls` |
| Preview tool output or get the full record | `mk ss ct --tools --json`, `mk ss ct --full --json` |
| Read a specific tool result | `mk ss output <resource-id>` |
| Continue from a recoverable failure | `mk ss retry` |

## Permissions, forms and questions

| Action | Command |
| --- | --- |
| Check permissions or switch to Read only or Approval | `mk ss perm`, `mk ss perm ro`, `mk ss perm ask` |
| List pending requests, allow or decline the first | `mk ap pend`, `mk ap allow 1`, `mk ap deny 1` |
| List or revoke session approvals | `mk ap ls`, `mk ap revoke 1` |
| View workspace approvals | `mk ap ls --scope workspace` |
| List required inputs, submit a form or decline | `mk ss in ls`, `mk ss in accept 1 --from form.json`, `mk ss in decline 1` |
| List questions, answer or skip a group | `mk que ls`, `mk que ans 1`, `mk que skip 1` |

When answering, use `:g` to refresh, `:g 2` to switch groups, `:s` to skip a question, `:send` to submit, `:skip` to skip the group and `:q` to discard unsent answers. In scripts, get the question ID with `mk que ls --json` and submit answers in order with `mk que ans <ID> --from answers.json`.
