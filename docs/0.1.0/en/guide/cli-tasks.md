# Manage tasks and sessions in the CLI

Open separate system terminals to follow different agents on the same machine. Each terminal remembers its workspace, session and draft. Check the active context with `mk st` before acting.

## Find a parent session or subtask

```sh
mk ss ls
mk ss tree
mk ss use 2
mk ss st
mk ss ct ls
```

`mk ss tree` groups sessions in this workspace by parent and subtask. Replace `2` with the number in your tree. Use `mk ss ct 1 3` to inspect turns 1 and 3. To work elsewhere, choose the workspace first with `mk ws use`.

For a second independent chat, choose the workspace in a new terminal and run `mk ss new` to prepare a draft. To delegate, describe the [subtasks](subagents.md) in the parent session. After sending, confirm the child sessions with `mk ss tree`.

## Set a goal

Check that you have selected a main session and that there is no draft you need to keep. This example uses the workspace from [Start in a system terminal](cli.md).

```sh
mk msg "Verify quarterly totals and growth. Cite each cell and list any figures you cannot confirm."
mk ref "./Retail Sales.xlsx"
mk goal set
mk msg
```

Once you see `^goal`, run `mk msg send` to submit and follow the checks and any automatic continuation. Before sending, `mk goal unset` removes the label and keeps the message and references.

| After submission | Command |
| --- | --- |
| Inspect the goal, progress and reasons | `mk goal show` |
| Pause | `mk goal pause` |
| Edit the existing goal | `mk goal edit "Check only the quarterly totals. Return formulas and original values."` |
| Resume a paused or blocked goal | `mk goal resume` |
| Clear the submitted goal | `mk goal clear` |

Edit a paused goal, check the new wording and resume when ready. Follow the running task with `mk ss wait`. Check the state before clearing a goal. Its history and completed file changes remain.

## Add to this turn or queue the next task

Press Esc to return to the command prompt and use `mk ss st` to check the task is running. These messages reach the agent at different times.

```sh
mk msg steer "Keep the units from the workbook, in millions of CNY."
mk msg queue "When the checks finish, write a three-line summary."
mk ss queue
```

`steer` adds to the current turn. `queue` appends a task to the queue. Supplying text directly preserves the existing draft. Omitting it uses the regular draft and its references. Both commands return immediately after submission. Use `mk msg send` for goal and replacement drafts.

For an item labeled `Q2`, run `mk ss queue move Q2 1` to put it first. See the [queue commands](reference.md) for more. After stopping a turn, check whether the regular queue paused and use `mk ss queue resume` when ready.

## Handle approvals and questions

During interactive waiting, press Y to allow or N to decline a request. Where alternatives are available, T changes the target and S changes the scope. Verify the file, directory or action and check carefully for workspace-wide access.

| Request | Inspect | Respond |
| --- | --- | --- |
| Approval | `mk ap pend` | After checking the first item, run `mk ap allow 1` or `mk ap deny 1`. |
| Optional questions | `mk que ls` | Use `mk que ans 1` for the first group or `mk que skip 1` to skip it. |
| Required input | `mk ss in ls` | Submit with `mk ss in accept 1 --from form.json` or decline with `mk ss in decline 1`. |

`mk ss in ls` includes pending input from subtasks. For a request to confirm a web action, complete it on the page first and then run `mk ss in accept 1`. Resume watching with `mk ss wait`.

## Ask an agent to develop an extension

Start a chat in a workspace linked to a folder. Use the built-in `growth` skill to prepare a request for a [text statistics extension](../growth/create.md).

```sh
mk ss perm ask
mk msg "Use the built-in example to create text.stats for character and line counts. Ask before using an existing directory. Test it, request installation and activation, then call the tool to verify it."
mk ref sk growth
mk msg
```

Inspect the draft and submit with `mk msg send`. Check the directory, digest and permissions before approving this installation once.

If the change is saved with JSON status `waiting-restart`, save your work and restart the runtime from the client that launched it. The original session continues verification. Follow with `mk ss wait` without resending the task.

## Check results after an interruption

If submission was unconfirmed, check `mk ss st` and `mk ss ct` before retrying to avoid duplicate work. If the last model request failed and the session can resume, use `mk ss retry`. When a tool’s result is uncertain, inspect the actual file first.
