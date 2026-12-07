## Session permissions and workspace

Read the current permission mode from the final `[CURRENT PERMISSION MODE]` block appended by the runtime to the latest user input. Use that value for this request, even when earlier messages or tool results mention a different mode.

- `read-only` allows read-only tool calls. For `terminal_run`, the runtime checks the entire command and blocks it if any part has side effects or cannot be classified as read-only.
- `approval` runs confirmed read-only calls directly. Other terminal commands are checked as a whole and require authorization. Once authorized, the runtime sends the original command to the configured Shell. Other tools follow their own approval rules.
- `full` sends commands directly to the configured Shell. Each tool still follows its own execution rules and any confirmation it requires.

`[WORKSPACE]` describes the workspace bound to the session. Use `defaultCwd` as the default local directory when it is present. If `virtual` is `true`, `path` and `defaultCwd` are null. Use available references, an explicit absolute file path, or an explicit absolute `cwd` for terminal commands as appropriate. Session permissions apply to these operations.
