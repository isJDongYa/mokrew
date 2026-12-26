# Scripts and automation

Start with a script that produces an inspectable draft. Check the workspace, references and model before adding the send step.

## Give each task its own context

Each terminal remembers its selections. Set the same `MOKREW_CLI_CONTEXT` for processes that continue one task. Give parallel tasks different values so they cannot accidentally switch each other’s drafts or sessions.

In Bash or Zsh, start with **Office Practice**, the connected model and **Retail Sales.xlsx** from the [CLI walkthrough](cli.md).

```sh
export MOKREW_CLI_CONTEXT=quarter-report
mk ws use "Office Practice"
mk ss new
mk ss perm ro
mk msg --from-stdin <<'END'
Verify the quarterly sales totals.
List the source cells, totals and any discrepancies.
END
mk ref "./Retail Sales.xlsx"
mk msg --json
```

The last line returns a draft. Check that `body` contains both lines and `references` contains only the intended workbook. Find the provider ID with `mk prov ls --json` and select it with `mk prov use <provider-id>`. List models using `mk ss mdl ls --json` and choose one with `mk ss mdl use <model-id>`. Use list numbers only immediately after displaying a list.

## Check the draft in a script

Run this in the same terminal. It uses Python 3 to inspect the JSON without making a model request.

```sh
mk msg --json | python3 -c '
import json, sys
draft = json.load(sys.stdin)
files = [item["reference"] for item in draft.get("references", [])]
if len(files) != 1 or files[0].get("name") != "Retail Sales.xlsx":
    sys.exit("Check the references")
print(draft["body"])
'
```

If you see “Check the references”, run `mk ref ls` and inspect the path. For production work, also verify the host, workspace and full file path.

## Check the status after submission

Once you have selected the model, run `mk msg send --json`. For a regular task that can wait, use `mk msg queue --json` to put it at the end of the queue instead. Submit only once.

Pipes and JSON mode have no interactive approval prompt. Inspect `mk ss st --json`. Check `mk ap pend --json` for approvals, `mk ss in ls --json` for required input and `mk que ls --json` for questions. Leave permission decisions that require judgment to a person.

## Extract replies and tool output

Return to the same session and wait for completion. This script prints the reply in the first returned record and flags an empty result.

```sh
mk ss ct --json | python3 -c '
import json, sys
turns = json.load(sys.stdin)
if not isinstance(turns, list) or not turns or not turns[0].get("reply"):
    sys.exit("No reply yet. Check the session status.")
print(turns[0]["reply"])
'
```

Use `mk ss ct --tools --json` for tool previews or `mk ss ct 1 --full --json` for the full record of a specific turn. Full records can contain source text, paths and tool results. Remove sensitive material before logging them.
