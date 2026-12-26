# Child sessions and subagents

A lead agent can delegate parts of a task and return one combined result. The main session is the parent. Each delegated task runs in a child session with its own subagent.

## Give the lead agent a plan

Reference the [operations review](docx.md) and [sales workbook](xlsx.md) in the main session. Describe the division of work, the evidence each subagent should return and who may edit the final file.

> Delegate to two subagents. Ask one to read the workbook, check the quarterly totals and growth rate, and return the cell addresses. Ask the other to find the corresponding sentences in the summary and quote them. Once both reply, give me a checklist. Keep both files unchanged.

Expand the activity and look for **Delegate task**. A working agent starts child sessions. Clicking **New chat** yourself creates an independent session.

## See who is doing what

Expand the parent in the session tree. Open a child to see its instructions, progress and reply. Return to the parent for the combined result.

A child inherits the parent’s workspace, initial permissions and model. It has its own instructions and conversation history. Tell the lead agent which files and constraints to pass along with each task.

## Add information or stop a subtask

- Use [Add to turn](messages.md) in the parent to say “Tell the agent checking sales that the figures are in millions of CNY. Keep those units in the reply.”
- If one task is no longer needed, name the subtask to stop and identify the work that should continue.
- If the parent is waiting, check the last activity in the child session. Resolve pending approvals or requests for information before asking the lead agent to collect replies. This helps avoid duplicate assignments.

## Verify the combined result

Check that the parent received each reply. If figures differ, ask for the original values and the conversion. For example, 2,000 million CNY in the workbook equals CNY 2 billion in the document.

For long-running tasks that you will revisit separately, use [independent sessions](agents.md). To track the overall outcome, [set a goal](goals.md) in the parent.
