# Add instructions, queue work and stop

While an agent is working, decide whether your new message should change the current task or wait until this turn finishes.

## Choose how to send

| What you want | Desktop or web action | When it takes effect |
| --- | --- | --- |
| Correct the units being used | Type “Report totals in millions” and press ⌘+Enter or Ctrl+Enter to **Add to turn**. | After the current action, the agent receives the update on its next request. |
| Schedule the next task | Type “Once you finish checking, draft the summary” and press Enter to queue it. | After the current turn, when this message reaches the front of the queue. |
| Add a line to the draft | Press Shift+Enter. | Inserts a line break and leaves the message unsent. |

Click the arrow beside the send button or press Alt+↓ to see available actions. If the agent is idle, Enter starts a new turn immediately.

## Change a pending message

Expand the queue summary near the message box. For regular queued messages, edit the text, change the order, remove an item or choose **Return to draft**. Use **Pause queue** to review the entire plan, then resume.

You can withdraw an addition while it shows **Pending**. If it has arrived, send a correction. For **Undelivered**, check the previous turn’s result before returning it to the draft or queuing it again.

## Replace your last request

Click the edit icon beside the most recent editable user message. Its text and references return to the message box. Revise them and choose **Replace and send** to replace the original turn and run it again.

Send a new message if you want to keep the previous reply. Replacing a message leaves earlier writes to disk in place. For a lasting change to the requirements, [edit the goal](goals.md).

## Stop the current turn

When the message box is empty, click the stop button. If you have an unsent draft, open the actions menu and choose **Stop turn** to keep the draft.

Check the queue after stopping. Regular queued messages pause until you resume them. Changes already made remain, so inspect the files before retrying. See [CLI](cli-tasks.md) and [TUI](tui-tasks.md) for terminal controls.
