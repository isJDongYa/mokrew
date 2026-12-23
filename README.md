<h1 align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="docs/assets/brand/en-paper.svg">
    <img width="242" src="docs/assets/brand/en-ink.svg" alt="Mokrew">
  </picture>
</h1>

<p align="center"><strong>One workspace. Humans and agents, working together.</strong></p>

<p align="center">
  <a href="package.json"><img src="docs/assets/brand/version.svg" alt="Source version 0.5.0"></a>
  <a href="LICENSE"><img src="docs/assets/brand/license.svg" alt="Mokrew License 1.0"></a>
  <a href=".github/workflows/build.yml"><img src="docs/assets/brand/build.svg" alt="Build workflow on GitHub Actions"></a>
  <a href="docs/en/guide/start.md"><img src="docs/assets/brand/platforms.svg" alt="macOS, Windows and Linux"></a>
</p>

<p align="center">
  <strong>English</strong> · <a href="README.zh-CN.md" lang="zh-CN">简体中文</a>
</p>

<p align="center">
  <a href="https://mokrew.com/?lang=en">Website</a> ·
  <a href="https://mokrew.com/?lang=en#download">Download</a> ·
  <a href="docs/en/README.md">Guide</a> ·
  <a href="docs/en/development/build.md">Developers</a> ·
  <a href="https://github.com/isJDongYa/seed-growth-tree">Architecture</a>
</p>

![Mokrew desktop with the session tree, an agent conversation and the open PDF side by side](docs/assets/screenshots/en/desktop.png)

## Why Mokrew?

Mokrew brings office work and software development into one AI workspace. Keep the conversation beside the file, follow the changes as your agent works and take over in the editor whenever you like.

- **Edit the original.** You and your agent work on the same document, workbook, presentation or PDF.
- **Keep the context.** Bring a file, a folder or a precise selection into a session. Review changes alongside the conversation that led to them.
- **Choose where to work.** Use the desktop, a browser, a terminal or a remote machine over SSH.

## Native editing for office files

Mokrew builds its own engines for documents, spreadsheets, presentations and PDFs. Work directly with paragraphs and tables, formulas and charts, slide layouts and PDF annotations. Move between an agent’s edits and your own without leaving the file.

![A spreadsheet conversation alongside the workbook in Mokrew](docs/assets/screenshots/en/excel.png)

[Documents](docs/assets/screenshots/en/word.png) · [Spreadsheets](docs/assets/screenshots/en/excel.png) · [Presentations](docs/assets/screenshots/en/powerpoint.png) · [PDFs](docs/assets/screenshots/en/pdf.png) · [Editing guide](docs/en/guide/office.md)

## Code with your agent

Keep the code, the diff and the conversation in view. Inspect changes across files, refine a selection yourself and run checks in the integrated terminal.

![Mokrew showing a coding conversation alongside the TypeScript source](docs/assets/screenshots/en/code.png)

## Beyond the desktop

| Environment | How to work |
| --- | --- |
| [CLI](docs/en/guide/cli.md) | Script agent tasks and read structured results on machines without a graphical interface. |
| [TUI](docs/en/guide/tui.md) | Navigate sessions, review requests and steer work from the keyboard in a system terminal. |
| [SSH](docs/en/guide/remote.md) | Connect to a remote runtime. Keep files, tools and execution on the host that owns the workspace. |

<details>
<summary>View the CLI, TUI and remote workspace</summary>

![CLI running in the system terminal](docs/assets/screenshots/en/cli.png)

![Interactive TUI running in the system terminal](docs/assets/screenshots/en/tui.png)

![A remote workspace connected over SSH](docs/assets/screenshots/en/remote.png)

</details>

## Get started

1. [Choose your platform](https://mokrew.com/?lang=en#download) or [build Mokrew from source](docs/en/development/build.md).
2. Open a folder as your workspace and connect a model provider in Settings.
3. Start a session, select a model and choose what your agent can do.

[First session](docs/en/guide/start.md) · [All guides](docs/en/README.md) · [Troubleshooting](docs/en/guide/faq.md)

## Data and permissions

Choose read-only access, review requests as they arise or grant full access for a session. The selected model provider can receive content used in a request. Review the execution host and extension permissions before working with sensitive files. [Data and permissions](docs/en/guide/permissions.md)

## Architecture

Mokrew uses **Seed · Growth · Tree**. Seed starts the system, Growth components declare the capabilities they offer or need, and Tree manages the running composition. [How Mokrew fits together](docs/en/development/architecture.md) · [Architecture repository](https://github.com/isJDongYa/seed-growth-tree)

## Build a Growth

A Growth is a Mokrew extension. Add a tool for an agent, a view for the workspace or an adapter for a model provider. [Create your first Growth](docs/en/growth/create.md) · [Interfaces and permissions](docs/en/growth/contracts.md)

## Development and contributions

[Build and run](docs/en/development/build.md) · [Project map](docs/en/development/architecture.md) · [Contributing](CONTRIBUTING.md)

## License

© 2026 Chen Jiandong. Mokrew’s own code and assets in this version are covered by the [Mokrew License 1.0](LICENSE). Personal noncommercial use is free. Commercial use requires prior authorization. Third-party materials retain their own terms.

[License in Chinese](LICENSE.zh-CN) · [Notices](NOTICE) · [Commercial terms](LICENSES/commercial/Commercial-Grants.txt) · [Licensing contact](mailto:jidon.j.chen@gmail.com) · [Official repository](https://github.com/isJDongYa/mokrew)
