# Data and permissions

Before sending, check the connected machine in the lower left, then the model and permissions under the message box. They determine where your files are processed, who may receive content and which actions the agent can take.

## Choose session permissions

Click the permission name under the message box. Start with **Read only** when exploring an unfamiliar file.

| Mode | When to use it | What to check |
| --- | --- | --- |
| Read only | Reading, checking facts or asking for suggested edits | Changes are restricted. Messages and material can still reach the model. |
| Approval | Asking the agent to edit a copy once you agree on a plan | Inspect the target and scope of actions that require approval. |
| Full access | Working in an environment where you understand the scope of permitted actions | The agent can take a wider range of actions. Back up important material first. |

Session permissions control the agent. Clicking **Edit** in a document changes your editor mode. To have the agent write to a copy, give clear instructions and choose appropriate session permissions.

## Review an approval request

1. Identify the requesting session. Check whether the target is a single file, a directory or an operation.
2. Compare the path with your instructions. If you asked for changes to a copy and the request names the original, decline and give the correct path.
3. Choose **Allow once** for one action. For a remembered rule, check its scope. A workspace rule may apply to other sessions in that workspace.
4. To remove a remembered rule, open **Approvals** on the left and revoke it. This affects future actions. Changes already made remain in place.

[Installing or updating an extension](../growth/create.md) always needs separate confirmation, even with **Full access**. Check the folder, extension name and permissions. If the project changes, the next update needs fresh approval.

Only the session waiting for approval pauses. You can read earlier messages, open files or switch sessions. After responding, repeat any draft or settings change that did not take effect while the request was pending.

## Understand what can leave your computer

Previewing a local file alone does not send it to a model. Once you send a message, the text, referenced content and tool results may go to the configured model service. Prepare a copy with sensitive details removed before sharing client material.

Over [SSH](remote.md), files and tools are on the selected host. Third-party extensions have their own [installation permissions](../growth/install.md). For approvals in a terminal, see [CLI tasks](cli-tasks.md) and [TUI tasks](tui-tasks.md).
