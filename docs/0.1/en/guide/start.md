# Get started with Mokrew

Read a short report with an agent, find three figures and check them against the original page.

> [!WARNING]
> **Back up your original files and related data before using Mokrew to prevent data loss.**
>
> Compatibility testing between Mokrew’s own DOCX, XLSX, PPTX and PDF engines and other office software is still incomplete. Opening, editing or saving a file may change or remove content, formatting, formulas or charts.
>
> Work on a copy. Before sharing it or replacing the original, reopen the copy in the original application and check that everything is intact.

## Choose a starting point

- **Work on a file.** Try the [office exercises](office.md) or go straight to [documents](docx.md), [spreadsheets](xlsx.md), [presentations](pptx.md) or [PDFs](pdf.md).
- **Give an agent a task.** [Reference files and skills](references.md), [set a goal](goals.md) or [divide the work among agents](agents.md).
- **Make Mokrew your own.** Ask an agent to [create a skill](settings.md), [connect an MCP server](mcp.md) or [build a new tool](../growth/create.md).
- **Work on a project or server.** Explore [coding](coding.md), the [CLI](cli.md), the [TUI](tui.md) or [remote connections over SSH](remote.md).

## Install and open the app

Go to the [download page](https://mokrew.com/?lang=en#download) and sign in when prompted. Choose a package that matches your computer. Check the page for currently available builds.

Choose **Check for updates** in **Settings → About Mokrew** to see your installed version and release notes. Back up important files before using a development release. When your installed version is marked stable, there is no need to download it again.

| Computer | Installation |
| --- | --- |
| Mac | Choose the Apple silicon (ARM64) or Intel (x64) DMG. Open it, drag Mokrew into Applications and open it from there. |
| Windows x64 | Run the installer, follow the prompts and open Mokrew from the Start menu. |
| Debian or Ubuntu | Open the DEB package for x64 (amd64) or ARM64 (arm64) with your software installer. After installation, launch Mokrew from the applications list. |

On first launch, choose a language, theme and default workspace. A workspace is a folder containing the files you want to work with. Create a folder called **Office Practice** so you can easily find the files in this guide.

## Connect a model

Your Mokrew account lets you sign in. For an agent to reply, connect a model provider. Skip this step if you already connected one during setup.

1. Open **Settings → Model providers** and choose your service.
2. Enter the API key from your provider and select **Test connection**. Keep the key in settings and out of your messages.
3. Once the connection succeeds, check that a model is available. Return to the chat and choose a model with tool support below the message box.

See [Models and system prompts](models.md) if you need a key, have a custom service address or see an empty model list.

## Ask about a report

1. Download [Retail Outlook.pdf](../../assets/examples/en/retail-demand-research.pdf) into **Office Practice**.
2. In **Session tree**, choose **Add workspace** and select that folder. If it is already listed, choose **New chat** beside it.
3. Open **Files** on the left. Right-click the PDF and choose **Add to conversation**. Check the filename in the draft and set permissions to **Read only**.
4. Type the request below and press Enter. After your first message, the session appears in the tree.

> Find the three demand growth scenarios in this report. Give the range and page number for each one. Leave the file unchanged.

![The session tree, three demand forecasts in the conversation and page 2 of the report in the dark workbench](../../assets/screenshots/en/desktop.png)

## Check the source and follow up

Open the PDF and go to page 2. Compare the answer with the three colored boxes near the top. The downside range is 1–3%, the base case is 4–6% and the upside range is 7–9%.

In the same chat, ask “What conditions favor the base case or the upside scenario?” Reopen the session from the tree whenever you want to return to the questions and answers.

To leave feedback on the report, try [Reading and annotating PDFs](pdf.md). If you cannot connect or send, check the [FAQ](faq.md).
