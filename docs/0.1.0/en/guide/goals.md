# Set and track a goal

A regular message works well for a single question. When you need several figures checked, discrepancies identified and a report returned, set a goal so the agent can check which requirements are still open.

## Set a goal in a main session

1. Open a main session or start a new chat in the workspace. Goals are available in main sessions only.
2. Type `@` and select the [practice workbook](xlsx.md). Type `^` and choose `^goal`. Look for the **Goal** label above the draft.
3. Describe the outcome, limits and evidence you expect. Check the file, model and permissions, then send.

> Verify Q2 and Q3 sales and the growth rate. Cite the sheet, cells and calculation for each figure. Flag anything you cannot verify because a month is missing. Leave the workbook unchanged.

![A draft with the Goal label, Retail Sales.xlsx and instructions to verify the quarterly figures](../../assets/screenshots/en/guide-goal.png)

The label applies to this send only. If the session already has a goal, open it to edit the requirements or start a separate main session.

## Read the check results

Click the goal to see its requirements, progress and check history. Mokrew checks each turn against the goal. When there is more work the agent can do, **Auto-continue** lets it proceed without another copy of your request.

| Status | What to do |
| --- | --- |
| Queued or Working | Check the current turn, queue and pending approvals. |
| Checking | Wait for the result, then compare the evidence with any open items. |
| Complete | Open the answer or file and verify the points that matter most. |
| Partially complete | Check what was skipped and decide whether to supply more material or narrow the scope. |
| Blocked | Read the reason, supply missing files, connections or permissions and resume. |
| Check failed | There is no reliable verdict for this turn. Inspect the activity and use **Retry check** if needed. |

For the workbook, look for `F19`, `F20` and `K7`. Even when the goal is complete, check which quarter the agent used as the baseline.

## Pause, edit and resume

- Open **Goal options → Pause goal** to review the direction. Choose **Resume goal** when ready.
- To add a fact, use [Add to turn](messages.md). If the deliverable changes, choose **Edit goal** and include all requirements that still apply.
- Check whether the button says **Save** or **Save and run**. If you save a paused goal, resume it when ready.

## Remove a label or clear a goal

Before sending, click × beside **Goal** to keep the draft text and references. After sending, choose **Clear goal** in the goal menu. Read the confirmation carefully if clearing the goal will also stop work.

Clearing a goal preserves the history and any changes already written to disk. For terminal controls, see [CLI tasks](cli-tasks.md) or [TUI tasks](tui-tasks.md).
