# Test and distribute an extension

Before sharing the [text statistics extension](first.md), check that the active version matches the files you intend to distribute. Then test the tools, views and permissions together.

## Ask an agent to check the loaded version

```text
Compare the selected and running versions of text.stats and their content digests. If they differ, explain why and give the next step. Do not reinstall or restart for me.
If the intended version is running, call text_stats_measure with two lines, an empty string and a missing text field. Show each input, expected result and actual result.
```

Use one line break between the two lines. Empty text should return zero characters and zero lines. A missing `text` field should be rejected. If the extension includes a view, open the panel in the workbench and try it too.

## Verify independently in a system terminal

For a local runtime, start in the parent of `text.stats`. Over SSH, replace `./text.stats` below with the absolute path on the remote host.

```sh
mk growth inspect ./text.stats
mk growth list
mk growth invoke text.stats measure '{"text":"Hi\nA"}'
```

Find `text.stats` in the list. The `selected` field identifies the chosen version and `live` indicates whether it is running. Check that both are `true` and that `evidence` matches the digest returned by `inspect`. The call should return `codePoints` of 4 and `lines` of 2.

If you added the [Usage view](contracts.md), open it to check the displayed example. If you completed the [preference exercise](permissions.md), save `true` and `false` in turn and verify each returned value.

If an older version is running, check **Growth manager** for pending changes and startup errors. If you need to restart, see [Install and manage extensions](install.md). Edits to the project folder require confirmation before new code takes effect.

## Mount a development folder manually

For installations requested by an agent, Mokrew keeps a verified copy and watches the workspace folder for changes. Continue editing those projects in the same chat.

To debug in place, use a development folder. The commands below assume there is no selected extension with the same ID. Replace the placeholder with the digest you inspected in the first command.

```sh
mk growth inspect ./text.stats --dev
mk growth install ./text.stats --dev --digest '<verified-digest>'
```

These commands apply to the basic example without additional permissions. For the preference exercise, check the read and write access to `$storage` before adding `--grant` to the install command.

After editing, check the update in **Growth manager** and approve activation. To replace an existing selection from the CLI, add `--replace '<currently-selected-digest>'` to the install command. To install without activating, add `--inactive`.

## Deliver an extension folder

1. Ask the agent to compare the versions in `package.json` and `growth.json` and check the entry point, runtime dependencies and assets. Include compiled files and dependencies before installing.
2. Exclude keys, personal configuration, development caches and test data. Remove symbolic links from the directory. Run `mk growth inspect` again on the final folder and record its digest.
3. Verify the [folder installation](install.md) on a test host. Supply the folder with the supported Mokrew version, environment requirements, purpose of each permission, license and digest. Keep the previous working version for rollback.

## Optional packaging as a .growth file

For a single `.growth` file, use the packaging script in the Mokrew repository. Prepare the [source build environment](../development/build.md) and run these commands from the repository root. Replace the project path with your own. Choose a new output file outside the extension folder.

```sh
npm run growth -- verify /path/to/text.stats
npm run growth -- pack /path/to/text.stats ./text.stats.growth
npm run growth -- verify ./text.stats.growth
```

Test the finished package before distributing it and give recipients the digest of the package itself.
