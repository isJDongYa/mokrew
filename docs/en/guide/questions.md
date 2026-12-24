# Answer questions and provide information

When a request appears, first check what it needs. A preference, information required by a tool and permission to take an action have different effects.

## Answer an optional question

An agent preparing a briefing may ask who will attend. It can continue with work that does not depend on your answer while you decide.

1. Expand **Questions** above the message box. Select a suggestion or enter your own answer.
2. If the group contains several questions, answer or skip each one and submit the group. Switching groups preserves answers you have entered.
3. While work is running, the answers join the current turn. If the task has finished, submitting starts a new turn.

You can skip the whole group. Collapsing the panel hides it temporarily. Skipping the group closes those questions.

## Provide information a tool needs

A tool may need you to fill in a form or complete a step on a website. Check the requesting session, tool and information requested. Finish the action on the page before returning to confirm. Decline if you cannot supply the information.

The dependent step waits for you. If a parent session is waiting on a subtask, check the child session too. You can switch to another session and continue other work.

## Recognize an approval request

A panel that lists a file path, command or access scope and asks you to allow or decline is an [approval request](permissions.md). Answering a preference question does not grant permission to write a file.

In the TUI, press F7 for optional questions and F10 for current actions. In the CLI use `mk que ls` for questions, `mk ss in ls` for required input and `mk ap pend` for approvals. See [CLI task management](cli-tasks.md).
