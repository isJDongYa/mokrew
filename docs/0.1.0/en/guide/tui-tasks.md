# Switch sessions and control tasks

Check the active chat title and the keyboard hints at the bottom before acting. The available actions change with the page, open menu and focus.

## Switch between conversations

Press F2 and choose **Session tree**. Press `/`, type part of a name, select the session and press Enter. You can also run `:switch` from navigation and select by workspace and title. Switching leaves the other task running.

To inspect a subtask, open the child under its parent in the tree. Return to the parent for the combined result. See [multiple agents](agents.md) and [delegating subtasks](subagents.md) to plan a division of work.

## Add instructions while the agent works

1. Return to the running chat, press `i` and type the additional instructions.
2. Press F3, choose **Add to turn**, return to the message box and press Enter. F8 adds the draft to the running turn directly.
3. To wait until the current work finishes, choose the queue option in F3. Confirm the hint at the bottom and press Enter.

Open the queue with F9. Select a message to see actions. When editing, press Enter to save or Esc to cancel. To stop the turn, choose the stop action in F3 and check whether the queue needs to be resumed manually.

## Set and follow a goal

In a main session, type `^` in the message box, choose `^goal`, describe the goal and send. Watch its progress in the chat. From navigation, use `:goal` to pause, resume, edit or clear it as its status allows.

Removing the **Goal** label before sending preserves the draft text and references. If the goal shows **Blocked**, check the latest reply and outstanding requests. See [Set and track a goal](goals.md).

## Respond to three types of requests

| Request | What to do |
| --- | --- |
| Waiting for approval | Check the target, action and scope. Allow or decline. Esc returns to the tree temporarily and the request reappears when you return. |
| Questions | Press F7 to open, Tab to move and Enter to confirm. Answer or skip items and submit the group. |
| A tool needs input | Use F10 for current actions or `:input` to open the request. Complete the required fields and submit. |

Esc leaves the approval pending. To revoke a remembered rule, open the original session and use `:approval`.

## Develop an extension in the TUI

Open a session linked to a folder and press F5 to select **Approval**. Type `/growth`, select the built-in skill and describe what you want using the [text statistics example](../growth/create.md). Check and approve the installation once. Tools that support live loading can then be tested in the same session.

If prompted to restart, save your work. Restart the runtime from the client that launched it and return to the original chat for the verification result. Reconnecting to a runtime that is still running leaves the new version pending.

## Copy a reply or revise the last message

Use `:copy` in chat navigation to select a user message, reply or code block. Copying requires terminal clipboard access through OSC 52. Use `:edit` to load the last editable message into the draft. Run it again to cancel editing. Confirming the replacement reruns that turn.
