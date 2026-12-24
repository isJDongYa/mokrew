# Preferences and custom skills

Turn a procedure you often explain to an agent into a skill. Select it with `/` whenever you need it, even when you work with a different file.

## Ask the agent to create a skill

[Connect a model with tool support](models.md) and choose **Approval** below the message box. Send the request below, adapting the checks to your own routine.

```text
Create a custom skill called “Delivery check” with the ID delivery-check.
When I select it and supply a file, check that headings and dates agree, that tables show units and that no placeholders are left to fill in.
List the location, issue and suggested fix for each finding. Mark unclear items for verification. Leave the file unchanged.
Show me how to select the saved skill in a new chat. Ask first if a skill with that name already exists.
```

Check the name and scope in the creation request. Once it is saved, open **Skills** on the left and look for **Delivery check**. Refresh the list if necessary.

## Try the skill on another file

1. Start a new chat in the workspace with your files. Type `/`, search for **Delivery check** or `delivery-check` and select the match.
2. Type `@` and choose a file copy. Check that the draft shows both the skill label and the file label.
3. Send “Use the selected skill to check this file. Show me the three most important issues first.” Follow the locations in the reply back to the source.

For a lasting change, ask the agent to edit the saved skill. Instructions added to one conversation may only apply there.

```text
Update my “Delivery check” skill. Keep the three existing checks and add a check for data sources on charts. Save the skill and list what changed.
```

## Choose the right kind of customization

| What you want | What to use |
| --- | --- |
| Consistent answers throughout a chat | Ask the agent to create a [system prompt](models.md) and select it before the first send. |
| A procedure you run on demand | Create a skill and select it with `/`. The built-in `document` skill handles office files. |
| Information from an existing business system | Ask the agent to [connect an MCP server](mcp.md) and confirm which tools to enable. |
| A new calculation tool or workbench panel | Select the built-in `growth` skill and [develop an extension with the agent](../growth/create.md). |

## Inspect skills and adjust the interface

Expand a skill in **Skills** and open `SKILL.md` to read its steps. You can edit custom skills. Built-in skills are read-only, so ask the agent to make a custom copy if you want to adapt one.

Use the profile menu to reach language, theme and layout controls. Under **Settings → General**, choose the language, theme and default workspace. Changing the default leaves existing sessions where they are. Use **Docks and layouts** to restore the workbench layout.

If text looks small, first identify whether you are reading a chat, a terminal or a file preview. For office documents, zoom in to read. Changing the font size in the document alters its layout.
