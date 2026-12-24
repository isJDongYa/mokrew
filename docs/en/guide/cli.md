# Start in a system terminal

Use `mokrew` or its shorter name `mk` on a server, over SSH or in a script. This walkthrough connects a model and builds a draft you can inspect and change before sending it.

## Check the command and runtime

Run these commands in your system terminal. On macOS, if `mk` is missing, install the command-line entry from Mokrew’s **Tools** menu. On Windows and Ubuntu, reopen the terminal after installation.

```sh
mk ver
mk start
mk st
```

The first command shows the version offline. The second keeps a local runtime running or reuses an existing one. The third shows the current connection and workspace. If it points to a remote host, confirm that is where you want to work. Keep the address printed at startup private.

## Connect a model for the first time

Run `mk prov ls` to see saved connections. If you have a working one, skip to the next section. Otherwise, run `mk prov ls --all` to find your service. In Bash or Zsh, replace `1` below with its number in your list.

```sh
printf 'Enter the provider API key and press Return\n'
read -rs MOKREW_KEY
printf '%s' "$MOKREW_KEY" | mk prov link 1 --key-stdin
unset MOKREW_KEY
```

This passes the key through standard input and keeps it out of the script and command history. For custom service URLs, protocols and model options, see `mk prov link --help`.

## Select the workspace and model

For a local runtime, change into the folder with your files and run `mk ws ls`. If you have not added it yet, run `mk ws add . --name "Office Practice"` once. When connected to a [remote runtime](remote.md), replace `.` with the folder’s absolute path on that host.

```sh
mk ws use "Office Practice"
mk ss new
mk prov ls
```

`mk ss new` takes you to Chat home for the current workspace. The example assumes the first connection and first model. Use the numbers from your own lists.

```sh
mk prov use 1
mk prov test
mk ss mdl ls
mk ss mdl use 1
mk ss perm ro
```

To choose a system prompt, run `mk sp ls` before the first send, then `mk sp use 2` for the second item. In an existing session you can inspect the bound prompt. Use `mk ss th ls` for supported reasoning levels.

## Build a draft with references

Download [Retail Sales.xlsx](../../assets/examples/en/retail-sales-performance.xlsx) into this workspace. If the download has a different name, rename the copy to match the command below. Substitute the path and instructions if using your own file.

```sh
mk msg "Verify both quarterly sales totals and the growth rate. Show the calculation."
mk ref "./Retail Sales.xlsx"
mk sk ls
mk ref sk document
mk msg
```

The final command only displays the draft. Look for the message, one `file` reference and one `skill` reference. Relative paths start at the selected workspace. Use `mk ref ./Reports` for a directory and quote paths containing spaces.

Use `mk ref ls` to see reference numbers and `mk ref rm 1` to remove the first item. `mk msg "Updated wording"` keeps references. `mk msg clear` also clears references, the goal label and the prompt selection on Chat home.

## Send and retrieve a reply

```sh
mk msg send
mk ss st
mk ss ct
```

The first successful submission creates the session. `mk msg send` waits for the reply, `mk ss st` shows progress and `mk ss ct` retrieves the latest turn. For the workbook, check for 1,740, 2,000 and approximately 14.9%.

To work toward a [goal](cli-tasks.md), run `mk goal set` before sending. Check the `^goal` label with `mk msg`. You can also select an existing session and read the last reply before following up, as shown below.

![Mokrew CLI in macOS Terminal selects a session, reads a reply and asks for another test](../../assets/screenshots/en/cli.png)

## Leave and resume

- Press Esc or Ctrl+C to stop waiting. Work continues on the runtime. Use `mk ss wait` to follow it again or `mk ss stop` to stop the turn.
- In a new terminal use `mk ws ls`, `mk ws use`, `mk ss ls` and `mk ss use` to find the same session.
- `mk stop` shuts down the local runtime and closes its SSH connections. Check that other sessions and clients no longer depend on it first.

Continue to [task management](cli-tasks.md), [scripting](cli-automation.md) or the [command reference](reference.md).
