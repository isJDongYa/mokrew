# Data and permissions

Before you send a message, check the selected host, the model provider and the access granted to the agent. Each controls a different part of the work.

## Files and model requests

Opening a local preview does not itself send that file to a model. Messages, referenced content and tool results used in a model request can be sent to the configured provider. Check attachments and selections before sending. Read-only mode limits changes but can still involve model requests.

Workspace files live at the chosen path. Mokrew normally keeps runtime state in `~/.mokrew`. With [SSH](remote.md), file access and tool execution take place on the selected host. Review [Growth permissions](../growth/permissions.md) separately.

## Choose a session mode

Run `mk ss perm` to check the mode. In the TUI press F5. Choose the narrowest access that lets you complete the work.

| Mode | CLI | When to use it |
| --- | --- | --- |
| Read-only | `mk ss perm ro` | Start by inspecting files. |
| Approval | `mk ss perm ask` | Review requests for operations that require permission. |
| Full | `mk ss perm full` | Allow broader operations only in a workspace you trust. |

## Handle an approval

Only the requesting session pauses. Review the target and scope on desktop or web. In the TUI press Esc to return to the tree and return to the session to resume. In an interactive CLI use Y or N, T to change the target and S to change scope when offered. `mk ss wait` resumes the prompt.

For pipes or JSON output, list requests with `mk ap pend`. After checking the current item, use `mk ap allow 1` or `mk ap deny 1`. Remembered rules default to the session. Inspect workspace rules with `mk ap ls --scope workspace` and revoke them with `mk ap revoke` using the same scope. External terminal connection confirmations do not create a remembered rule.

## Required input and optional questions

Use `mk ss in ls` for required tool input. Submit with `mk ss in accept 1 --from form.json`, confirm an already completed web step with `mk ss in accept 1` or decline with `mk ss in decline 1`. Continue with `mk ss wait`. Optional [agent questions](reference.md) can be answered while the session runs.
