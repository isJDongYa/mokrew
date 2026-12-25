# Contributing and versioning

When reporting a problem, prepare a small example without private information so someone else can reproduce it on the same version.

## Distinguish app, extension and interface versions

| Version | Where to check |
| --- | --- |
| Mokrew application | Run `mk ver` on the machine doing the work. For a source build, use `node dist/cli.js ver`. |
| Growth extension | Use `mk growth list` to check the active version and content digest. Update both `package.json` and `growth.json` for a new release. |
| Trait interface | Compare the ID, version and operations in `provides` and `needs`. Consider contract changes separately from implementation updates. |

For example, the [text statistics extension](../growth/first.md) has package version `1.0.0` and interface version `1` for `text.stats.api`. A wording change can ship in a new package with the same interface. A change to inputs or return values calls for checking the tools and extensions that use it.

For problems over SSH, record both local and remote application versions. See the [website](https://mokrew.com/?lang=en#download) for available downloads.

## Report a problem

Include the operating system, software version and client. Give the steps in order, the expected result and what happened. For a problem specific to a file, try to reproduce it with the [office practice files](../guide/office.md).

Remove credentials, private paths, conversation content and customer files before sharing screenshots or logs.

## Contribute a change

Before submitting to the Mokrew repository, read `CONTRIBUTING.md`, `LICENSE` and the contributor documents in `LICENSES/contributor`. Explain the origin of the change, rights ownership and any required consent. Follow [Build and run from source](build.md), run `npm run license:check` and the relevant tests, and update the documentation for behavior changes.

For an independently published extension, follow the [distribution checklist](../growth/publish.md).

## Maintain the bilingual guide

`docs/0.1.0/en/README.md` and `docs/0.1.0/zh-CN/README.md` set the chapter order. Keep paths and the order of sections within each chapter aligned across languages. Use relative Markdown links between chapters. Place English screenshots in `docs/0.1.0/assets/screenshots/en/` and Chinese screenshots in `docs/0.1.0/assets/screenshots/zh-CN/`. Check the language of the interface, conversation and file contents in each image. The website builds its navigation and articles from these two indexes and their chapters.
