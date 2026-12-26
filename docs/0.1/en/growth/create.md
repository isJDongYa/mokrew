# Create a Growth extension with an agent

Build a tool or panel directly in your installed copy of Mokrew. Select the built-in `growth` skill and explain what you need. You can start without downloading Mokrew’s source or learning how to package extensions.

## Start with a small tool

Build **Text statistics**, a tool that takes a string and returns character and line counts. You can verify it with two lines of sample text and keep real work files out of the exercise.

1. Start a chat in a [workspace](../guide/workspace.md) linked to a folder. For your first attempt, choose **Add workspace** in the session tree and select an empty folder.
2. [Choose a model with tool support](../guide/models.md) and set permissions to **Approval**.
3. Type `/growth` and select `growth` in the menu. When the skill label appears, paste and send this request.

```text
Use the text statistics example in the built-in growth skill. Create a folder named text.stats in this workspace and build a Growth extension called “Text statistics”.
Give the agent a tool that counts characters and lines. Count line breaks as characters. Return two zeros for empty input. Work only with the supplied text, with no other file access or network calls.
Check the runtime first. Test the extension, request installation and activation, then call the new tool to verify the result. Stop and ask me if the folder already exists.
```

This example runs in a separate process. The machine running Mokrew needs Node.js 26 or later with process isolation support. Check **Management center → Environment** if a runtime is missing. After installing Node.js, choose **Detect again**. If necessary, choose **Add program…**, select the executable and verify it.

## Confirm this installation

The agent creates the project in your workspace and then requests **Install and enable extension**. Permission to write the project files is separate from permission to install the extension.

- Check that the directory is `text.stats` and that the ID and purpose match. This tool needs no access to other files, the network or external programs.
- Choose **Allow once** if the contents match. If the request includes unexpected host access or replacement of an existing extension, decline and ask why.
- Approval covers the content you inspected. Check again if the files changed before confirmation. Declining installation keeps the generated project files.

When live loading is supported, Mokrew enables the extension immediately and the agent can test it in the same chat. You can stay in the conversation throughout.

## Verify it yourself

Copy the request and both lines of input into the original conversation.

```text
Call the newly installed Text statistics tool on the two lines below, with one line break between them and no trailing newline. Return the tool name and raw result.
Hi
A
```

Expect **4 characters and 2 lines**. H, i, the line break and A count as one character each. Expand the tool activity and look for an actual call to `text_stats_measure`. If you see only a written answer, ask the agent to show the tool result.

## Refine the tool in the same chat

```text
Update the text statistics extension. Keep both existing results and add a count of non-whitespace characters. Keep the same extension ID. Check the changes, request an update and test all three results with the same two lines.
```

Expect 4 characters, 2 lines and 3 non-whitespace characters. Mokrew detects changes in the source folder. Wait for the agent’s update request, inspect it and confirm once. For manual edits, review updates in [Growth manager](install.md).

## Respond to a restart prompt

Some extensions load only when the runtime starts. **Installation and restart require separate confirmation.** When the local desktop app started the runtime, it offers two choices.

| Choice | What happens |
| --- | --- |
| Restart now | Mokrew saves the workbench state and restarts. The original session checks the loaded version and continues verification. |
| Later | The current runtime stays as it is. Mokrew keeps your selection and the original session waits for the next runtime start to resume verification. |

A restart can interrupt terminal processes and disconnect other clients. Choose **Later** if you still have work in progress. When your files are saved and other tasks have finished, open **Management center → Growth manager**, click **Restart to apply extensions** and confirm. You can leave the original request in place.

For a remote runtime or one started from the TUI or a persistent service, restart it from the client or service that launched it. If loading fails, ask the agent to check the active version and errors. See [Manage extensions](install.md).

## Describe your own idea

Say who will use the tool, what it receives, what it should return and which actions need permission. To experiment first, add “Create and test the project only. Hold off on installation.”

```text
Build a tool for a list of names I paste into Mokrew. Find duplicates and list their original line numbers. Preserve the order and leave the original file untouched.
Explain the matching rule and wait for me to confirm it before building. Request installation when ready and test with a fictional list.
```

Compare the generated files with the [complete first extension](first.md). You can use the same project to [add a workbench view](contracts.md).
