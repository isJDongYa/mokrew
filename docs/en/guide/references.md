# Messages, references and instructions

Type `@`, `@@`, `/` or `^` in the message box to open a menu. Pick an item and check the label that appears in your draft. You can combine several selections before sending.

## Use @ to reference a file

1. Type `@` followed by part of a filename, such as `@Sales`. If there is already text in the box, type a space first.
2. Check the path in **Reference files**. Click a match, or use ↑ and ↓ and press Enter or Tab to select it.
3. Once the file label appears, type “How was the third-quarter growth rate calculated?” Press Enter to send. The first Enter while the menu is open only accepts the selection.

![Typing @Sales finds Retail Sales.xlsx in the Office Practice workspace](../../assets/screenshots/en/guide-references.png)

You can also right-click a file in the tree and choose **Add to conversation**. In the code editor, select a few lines first and use the same action to narrow the reference to those lines.

## Use @@ to reference a folder

Type two `@` signs together and part of a folder name, for example `@@Reports`. Select the folder and specify which files matter. Try “Read this month’s three weekly reports in this folder and list unresolved items by date.”

For two specific files, add each one with `@`. Check for private material before sharing a folder. Selecting a directory does not mean the agent has read every file in it.

## Use / to choose a skill for this turn

Type `/` and search by skill name or description. For an office task, type `/doc` and select the built-in `document` skill. The screenshot shows a custom **Delivery check** skill that checks dates, headings, units and totals.

![The skill picker shows a custom Delivery check skill after typing /deli](../../assets/screenshots/en/guide-skills.png)

Add a file with `@` in the same draft and specify a limit such as “Change only the title on page 1. Keep the rest of the formatting.” For a check you repeat, [ask the agent to create a skill](settings.md) and select it with `/` next time.

To add a new tool to Mokrew, type `/growth`, select the built-in `growth` skill and describe the feature. See [Create a Growth extension with an agent](../growth/create.md).

## Use ^ for instructions and ^goal for a goal

Type `^` and select `^goal` in the menu. Once the **Goal** label appears, describe the outcome and how to verify it. Sending the draft submits the goal. Simply mentioning the word in a message does not activate it.

Before sending, click × beside **Goal** to remove the label while keeping your text and references. Manage a submitted goal in [goal details](goals.md).

## Find a missing suggestion

- **The menu stays closed.** Use the plain keyboard symbol at the start of a line or after a space, with no text selected. Esc closes the menu.
- **The file is missing.** Check the workspace. Where switching is available, click **In workspace** or press Ctrl+G to switch to **Global**. Use quotes for paths with spaces, as in `@"Meeting notes"`.
- **You picked the wrong item.** Click × on its label. This changes only the draft and leaves the file on disk.

## Use references in a terminal

The [TUI](tui-keys.md) accepts these symbols in the message box. When the session tree has focus, `/` searches sessions. In the [CLI](cli.md), use `mk ref` for files or directories, `mk ref sk` for a skill and `mk goal set` for a goal.
