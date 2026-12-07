# Mokrew TUI framework

This package contains the reusable Echo Code WS TUI toolkit, imported as TypeScript source with its tests. The kit exports terminal input, ANSI drawing, event scheduling, layout, focus, forms, overlays, text, Markdown, and scrolling widgets. The framework Growth provides a host-local surface over the TTY Sand, while the Mokrew TUI entry owns the application views.

The kit also works with an injected terminal outside a Mokrew application. For example, a terminal adapter can render a small counter with the public surface API:

```ts
import { Surface } from '@mokrew/growth.tui.framework/kit';

const surface = new Surface(tty);
const lifetime = new AbortController();
let counter = 0;
await surface.run({
  render: frame => frame.put(0, 0, String(counter), frame.columns),
  input: event => {
    if (event.kind !== 'key') return;
    if (event.name === 'escape') lifetime.abort();
    if (event.name === 'up') {
      counter += 1;
      surface.repaint('input');
    }
  },
}, lifetime.signal);
```

Run the imported and framework integration tests from the Mokrew checkout:

```sh
npm run build
npm test -w @mokrew/growth.tui.framework
node scripts/bench-tui.mjs dist/tree --assert
```

The benchmark launches the built CLI in a PTY, seeds 1,000 and 10,000 messages in an isolated runtime, and applies streamed text while measuring input and scroll changes on the reconstructed terminal screen. Pass the path to another built Tree to use it as a baseline. Set `MOKREW_TUI_SOAK_MS` to extend the 10,000-message run with resource sampling. Set `MOKREW_TUI_REMOTE_DELAY_MS` to connect over loopback HTTP and inject delay into snapshot and draft requests.
