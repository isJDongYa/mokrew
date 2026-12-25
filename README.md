<h1 align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="docs/0.1.0/assets/brand/en-paper.svg">
    <img width="242" src="docs/0.1.0/assets/brand/en-ink.svg" alt="Mokrew">
  </picture>
</h1>

<p align="center"><strong>Mokrew · An AI workbench where you and your agents create together</strong></p>

<p align="center">
  <a href="package.json"><img src="docs/0.1.0/assets/brand/version.svg" alt="Source version 0.1.0"></a>
  <a href="LICENSE"><img src="docs/0.1.0/assets/brand/license.svg" alt="Mokrew License 1.0"></a>
  <a href=".github/workflows/build.yml"><img src="docs/0.1.0/assets/brand/build.svg" alt="Build workflow on GitHub Actions"></a>
  <a href="docs/0.1.0/en/guide/start.md"><img src="docs/0.1.0/assets/brand/platforms.svg" alt="macOS, Windows and Linux"></a>
</p>

<p align="center">
  <strong>English</strong> · <a href="README.zh-CN.md" lang="zh-CN">简体中文</a>
</p>

<p align="center">
  <a href="https://mokrew.com/?lang=en">Website</a> ·
  <a href="https://mokrew.com/?lang=en#download">Download</a> ·
  <a href="docs/0.1.0/en/README.md">Guide</a> ·
  <a href="docs/0.1.0/en/development/architecture.md">Developers</a> ·
  <a href="https://github.com/isJDongYa/seed-growth-tree">Architecture</a>
</p>

## A workspace you share with your agents

**Office work and software development come together in Mokrew.** Arrange conversations, documents, code and terminals side by side. Follow an agent’s work against the source material and pick up the edits yourself at any point.

<p align="center">
  <picture>
    <source media="(max-width: 640px)" srcset="docs/0.1.0/assets/screenshots/en/workspace-portrait.png">
    <img src="docs/0.1.0/assets/screenshots/en/workspace.png" alt="Mokrew checks a route map against field notes, with the conversation, artwork and terminal open in the dark workbench">
  </picture>
</p>

- **Give an agent the right context.** Bring a file, a folder or a selection of code into the conversation. Open the activity history to see what the agent read and changed.
- **Put several agents to work.** Run independent sessions in parallel and let agents exchange findings. For a task with one deliverable, a lead agent can delegate parts of the work to subagents and bring the results together.
- **Set a goal and follow its progress.** Define what counts as done. Mokrew checks the result after each round, and the agent can keep working on outstanding items. Add a requirement, pause the task or change direction as you go.

[Arrange the workbench](docs/0.1.0/en/guide/workspace.md) · [Coordinate agents](docs/0.1.0/en/guide/agents.md) · [Delegate to subagents](docs/0.1.0/en/guide/subagents.md) · [Set a goal](docs/0.1.0/en/guide/goals.md)

## AI for office work · Edit the same file together

**Mokrew has its own native engines for documents, spreadsheets, presentations and PDFs.** You and your agent work directly in the same file. Refine the layout of a paragraph the agent drafted, follow a formula back to its source cells or adjust a single element on a slide.

![An agent suggests a stronger executive summary alongside the editable operations review and its sales table](docs/0.1.0/assets/screenshots/en/office-word.png)

| Format | What you can do together |
| --- | --- |
| [DOCX](docs/0.1.0/en/guide/docx.md) | **Documents** · Shape the outline and refine the wording. Apply consistent headings, adjust paragraph spacing and check how tables break across pages. |
| [XLSX](docs/0.1.0/en/guide/xlsx.md) | **Spreadsheets** · Have an agent organize data, write formulas and build charts. Trace cell references and verify the results yourself. |
| [PPTX](docs/0.1.0/en/guide/pptx.md) | **Presentations** · Plan the story and lay out the slides. Edit text, shapes and charts individually, and keep the spoken details in speaker notes. |
| [PDF](docs/0.1.0/en/guide/pdf.md) | **Reading and annotation** · Search with an agent and check each citation on the original page. Edit text, fill in forms, highlight passages and add comments. |

<details>
<summary>See the spreadsheet, presentation and PDF editors</summary>

**Spreadsheets · Formulas and charts**

![An explanation of quarterly growth beside the workbook, formula bar and chart](docs/0.1.0/assets/screenshots/en/office-excel.png)

**Presentations · Slides and speaker notes**

![An agent helps prepare a talk alongside a slide comparing three locations](docs/0.1.0/assets/screenshots/en/office-powerpoint.png)

**PDFs · Find and verify sources**

![A response cites the demand scenarios on the PDF page open beside it](docs/0.1.0/assets/screenshots/en/office-pdf.png)

</details>

> [!WARNING]
> **Back up your original files and data before using Mokrew to prevent data loss.** Compatibility testing with other office software is still incomplete for DOCX, XLSX, PPTX and PDF. Work on a copy and reopen it in the original application to check it before sharing it or replacing the original. [Saving and recovery](docs/0.1.0/en/guide/saving.md)

## AI for coding · From reading code to testing changes

You and your agent work in the same codebase with the same development tools. Trace a call across modules, implement a feature across files and run the project’s tests from the workbench.

![The agent’s findings, the test source and the passing test run in Mokrew’s integrated terminal](docs/0.1.0/assets/screenshots/en/coding-verify.png)

1. **Understand the project.** Select a few lines or give the agent a directory to explore. Follow dependencies to identify the affected modules and the behavior you need to preserve.
2. **Develop together.** Ask the agent to change the implementation and add tests. Continue in the editor or refine the approach in the conversation.
3. **Verify the result.** Build, run and test with your existing toolchain in the [integrated terminal](docs/0.1.0/assets/screenshots/en/terminal.png). Bring failures back to the same conversation to investigate together.

<details>
<summary>See how an agent explores and edits a project</summary>

**Tracing the code**

![The project tree, the agent’s investigation and the relevant entry point side by side](docs/0.1.0/assets/screenshots/en/coding-explore.png)

**Changing the implementation**

![An agent updates the implementation and tests while the editor and terminal show the changes](docs/0.1.0/assets/screenshots/en/coding-edit.png)

</details>

## Terminals and remote hosts

Use Mokrew in a system terminal on machines without a graphical desktop. When your project lives on another machine, connect from your own device and use the files, tools and computing resources on that host.

**[Command line (CLI)](docs/0.1.0/en/guide/cli.md)** · Start a task from a script, track progress and pass structured results to the next step in your workflow.

**[Terminal workbench (TUI)](docs/0.1.0/en/guide/tui.md)** · Keep a conversation going over SSH. Switch workspaces and sessions, add instructions, handle approvals and inspect activity using the keyboard.

**[Remote connections over SSH](docs/0.1.0/en/guide/remote.md)** · Connect from the desktop app, CLI or TUI to another machine running Mokrew. You stay at your local controls while the agent reads files, edits and runs commands on the remote host.

<details>
<summary>See the CLI, TUI and remote workspace</summary>

![Mokrew CLI in macOS Terminal listing sessions, reading a reply and sending a follow-up](docs/0.1.0/assets/screenshots/en/cli.png)

![Mokrew TUI in macOS Terminal with a conversation and a follow-up ready to send](docs/0.1.0/assets/screenshots/en/tui.png)

![A remote workspace and spreadsheet open over SSH in Mokrew](docs/0.1.0/assets/screenshots/en/remote.png)

</details>

## Get started

1. [Download Mokrew](https://mokrew.com/?lang=en#download) for macOS, Windows or Linux.
2. Open **Settings → Model providers**, enter your provider credentials and test the connection. Choose a model with tool support if you want your agent to edit files or run commands.
3. In the session tree, choose **Add workspace**, select a folder of documents or code and start a session there.

In the message box, type `@` for a file, `@@` for a folder or `/` for a skill. Type `^` to open the instruction menu and select `^goal` to set a goal. Describe the result you want and send the message.

[First conversation](docs/0.1.0/en/guide/start.md) · [Office practice files](docs/0.1.0/en/guide/office.md) · [Coding and terminals](docs/0.1.0/en/guide/coding.md) · [FAQ](docs/0.1.0/en/guide/faq.md)

## Data and permissions

Choose permissions for each session. Start with **Read only** to explore files and code. Use **Approval** to review actions that need your permission. **Full access** lets the agent perform a wider range of actions. Installing or updating a Growth extension still requires separate confirmation.

Your messages, referenced content and tool results may be sent to the model provider you choose. Check the active host, provider and permissions before working with sensitive material. [Data and permissions](docs/0.1.0/en/guide/permissions.md)

## Architecture

Mokrew uses the **Seed · Growth · Tree** architecture. Developers can build capabilities independently. You decide where each one runs, which version to use and what it can access.

- **Seed** starts the application locally, verifies authorization and asks you to confirm changes.
- **Growth** is a component that can be developed, combined and replaced independently. It declares the capabilities it provides and requires through Traits.
- **Tree** assembles the selected components into a runnable application and manages their lifecycles.

[How Mokrew applies the architecture](docs/0.1.0/en/development/architecture.md) · [Seed · Growth · Tree architecture repository](https://github.com/isJDongYa/seed-growth-tree)

## Skills, MCP and Growth extensions

Ask an agent to save a recurring workflow as a [custom skill](docs/0.1.0/en/guide/settings.md). To connect an existing service, give the agent the setup instructions for its [MCP server](docs/0.1.0/en/guide/mcp.md) and complete sign-in and authorization yourself.

You can develop a **Growth extension** directly in an installed copy of Mokrew. In a session linked to a folder, type `/growth`, select the built-in skill and describe the tool, workbench panel or model protocol you need. Specify the permissions it should have. The agent creates a project in your workspace, tests it and requests approval to install it.

Extensions that support live loading are ready after confirmation. If the desktop app started the host and a restart is required, Mokrew asks first. Choose **Later** to keep working. The original session resumes verification after the next start.

[Create with an agent](docs/0.1.0/en/growth/create.md) · [Build your first Growth](docs/0.1.0/en/growth/first.md) · [Isolation and permissions](docs/0.1.0/en/growth/permissions.md) · [Testing and distribution](docs/0.1.0/en/growth/publish.md)

## Build and run from source

To work on Mokrew itself, use the Node.js version in `.node-version`. On macOS, install Xcode Command Line Tools. From the repository root, build and launch the complete application.

```sh
npm ci
npm run build
npm run desktop
```

After the build, run `node dist/cli.js --help` to explore the command line or `node dist/cli.js tui` to open the terminal workbench.

The root `tree.json` lists components, entry points and access scopes.

- `packages/seed` and `packages/tree` handle startup, authorization and host management.
- `packages/growth.*` contains sessions, office engines, development tools and user interfaces.
- `scripts/` contains build scripts. Integration tests live in `tests/`.

## Contributing

When reporting an issue, include your operating system, Mokrew version, steps to reproduce and expected result. Remove credentials and private material from logs and screenshots.

Read the [contribution guide](CONTRIBUTING.md), run `npm run typecheck`, `npm run license:check` and the relevant tests, and update the documentation for any changes in behavior.

[Project structure and runtime](docs/0.1.0/en/development/structure.md) · [Build from source](docs/0.1.0/en/development/build.md) · [Contributing and versioning](docs/0.1.0/en/development/contribute.md)

## License

© 2026 Chen Jiandong. Mokrew’s own code and assets in this version are covered by the [Mokrew License 1.0](LICENSE). Personal noncommercial use is free. Commercial use requires prior authorization. Third-party materials retain their own terms.

[License in Chinese](LICENSE.zh-CN) · [Notices](NOTICE) · [Commercial terms](LICENSES/commercial/Commercial-Grants.txt) · [Licensing contact](mailto:jidon.j.chen@gmail.com) · [Official repository](https://github.com/isJDongYa/mokrew)
