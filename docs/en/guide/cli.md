# Command line

Use `mokrew` or its alias `mk` in the system shell. The CLI fits scripts, automation and servers without a graphical desktop. For an interactive session, open the [TUI](tui.md).

![Mokrew CLI in the macOS system terminal](../../assets/screenshots/en/cli.png)

## Start the runtime

`mk ver` works offline. Run `mk start` to start the local runtime in the background, then `mk st` to check its target and state. Open the address printed at startup for browser access. Treat it as private.

Use `mk prov ls --all` to see providers. For a new connection run `mk prov link <provider> --key-stdin` with the key supplied on standard input. A custom provider also needs `--url`, `--protocol` and `--model`. Check `mk prov link --help` for details.

## Send a draft

Use the numbers from your own lists. Replace `./brief.md` with an existing file. A new session is created only when the first message is sent successfully.

```sh
mk ws ls
mk ws use 1
mk ss new
mk prov ls
mk prov use 1
mk ss mdl ls
mk ss mdl use 1
mk msg "Summarize this file"
mk ref ./brief.md
mk msg send
```

Use `mk ss ls` and `mk ss use 2` to return to a session. `mk ss th ls` lists thinking levels and `mk ss th use 1` selects one. Each terminal remembers its workspace, provider, session, draft and list numbers. Set the same `MOKREW_CLI_CONTEXT` for processes that should share them.

## Follow a running turn

- `mk msg send` waits. Esc or Ctrl+C leaves the wait while the runtime keeps working. Resume with `mk ss wait`. Use `mk ss stop` to stop the turn.
- `mk msg queue` schedules a follow-up. `mk msg steer` supplies information to the running turn. Both return immediately. Without text they use the draft and references. With text they preserve the existing draft.
- `mk ss ct` shows the last turn. Use `mk ss ct 1 3` for selected turns, `mk ss ct --tools --json` for tool previews and `mk ss ct --full --json` for the complete recorded steps.

## Use scripts

Add `--json` for structured output. Pipes and JSON mode do not prompt for approval. Check `mk ap pend` and [handle requests](permissions.md) explicitly. See the [command reference](reference.md) for drafts, goals and queues.

Some human-readable CLI labels are in Chinese. With a session selected, use `mk ss ct --json` to read the original reply without those labels. On macOS you can extract just the last reply with the built-in `plutil` command.

```sh
mk ss ct --json | plutil -extract 0.reply raw -
```

An explicit `mk start` keeps the runtime active after the desktop or TUI closes. `mk stop` stops the local service and disconnects its SSH connections. Check for other users of the runtime first.
