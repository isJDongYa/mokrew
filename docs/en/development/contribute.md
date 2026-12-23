# Contributions and versions

Match the source, guide and running version before reporting a problem or preparing a change.

## Check your version

Use `mk ver` on the host that runs the task. Compare it with the package version in your checkout and the guide version on the website. For an SSH session, check both machines. Download availability is listed separately on the [website](https://mokrew.com/?lang=en#download).

## Report a problem

Include the platform, entry point, version, a small reproducible case, the expected result and what happened. Redact keys, private paths, session contents and customer files. Only share material you are entitled to disclose.

## Contribute a change

Read `CONTRIBUTING.md`, `LICENSE` and the contributor materials in `LICENSES/contributor` before submitting. State the origin of the change, relevant rights and required approvals. Run `npm run license:check` and the affected tests. Keep behavior changes and documentation in sync.

## Maintain the guides

The two indexes at `docs/en/README.md` and `docs/zh-CN/README.md` define chapter order. Keep matching files in both languages. Use relative Markdown links. Store English captures in `docs/assets/screenshots/en/` and Chinese captures in `docs/assets/screenshots/zh-CN/`. Check the interface, conversation and file content in each language. The website generates its navigation and articles from these indexes.
