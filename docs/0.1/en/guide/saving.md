# Save, verify and recover files

Keep the original, working copy and final delivery file separate. If anything goes wrong, you can return to the last version you checked.

> [!WARNING]
> **Back up your original files and related data before using Mokrew to prevent data loss.**
>
> Compatibility testing between Mokrew’s own DOCX, XLSX, PPTX and PDF engines and other office software is still incomplete. Opening, editing or saving a file may change or remove content, formatting, formulas or charts.
>
> Work on a copy. Before sharing it or replacing the original, reopen the copy in the original application and check that everything is intact.

## Set the original aside

1. Close the file in other editors. Use your computer’s file manager to make a separate backup. Include related data, linked workbooks and folders containing images.
2. Give the working copy a distinctive name such as **Operations Review - working.docx**. Put it in the workspace and store the backup elsewhere.
3. Check the name again after selecting it with `@`. For several files, specify which may be changed and which are for reference only.

## Distinguish a suggestion from a saved edit

“Give me a summary” may only produce text in the conversation. To update the file, specify which file and paragraph to replace and ask the agent to save it. Expand the activity to verify the filename, then open the file and check the result.

For manual edits, use **Save** at the top. If the version on disk has changed, first copy your unsaved text to a safe place or use **Save a copy** where available. Compare the two versions before merging so that recent work survives.

## Check each file type

| File | What to inspect after reopening |
| --- | --- |
| [DOCX](docx.md) | Heading levels, page breaks, table borders, images, headers, footers and comments. |
| [XLSX](xlsx.md) | All sheets, formulas in key cells, units, totals and the ranges used by charts. |
| [PPTX](pptx.md) | Run through every slide. Check font substitutions, overlapping elements, images, charts, animations and speaker notes. |
| [PDF](pdf.md) | Page count and order, fonts, annotations and form values. Keep the signed original of any signed file. |

Check the file in the recipient’s application. Share the version you verified once the content, data and layout are correct.

## Stop if something looks wrong

- **You just made a mistake.** Use **Undo** and check that the content has returned before continuing.
- **A local draft appears when you reopen the file.** Inspect it first. Save it as a separate copy if useful and compare the versions before choosing one.
- **Content is missing after saving.** Stop writing and keep the current file. If the **File** menu offers local backups or backup management, check the timestamps and restore a separate backup copy for inspection.
- **No local backup is available.** Make a fresh copy of the original you set aside. Stopping the agent, clearing a goal or restoring a chat does not recover a file.
