/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
import { finite, reader, shape, text } from '@mokrew/contracts/response-checks';
import type { Workbench } from '@mokrew/growth.web/ui/web';

const readDocumentId = reader(shape({id: text, revision: finite}), 'presentation');

type Client = { client: string; id: string; revision: number };

// The source list only owns views acquired from its file picker. Tabs keep
// their own clients, even if the same path is selected again in a dialog.
export function presentationSources(app: Pick<Workbench, 'api'>, scope: Record<string, unknown>,
    dialog: HTMLDialogElement, parent: AbortSignal, stop: () => void) {
  parent.throwIfAborted();
  const clients = new Map<string, Client>();
  const lifetime = new AbortController();
  const { signal } = lifetime;
  const release = (item: Client) =>
    app.api('document.releasePptxEditor', { ...scope, ...item }).catch(() => undefined);

  function remove(id: string) {
    const item = clients.get(id);
    if (!item) return;
    clients.delete(id);
    void release(item);
  }

  async function add(path: string, enlist: (id: string) => Promise<boolean>) {
    signal.throwIfAborted();
    const client = crypto.randomUUID();
    const cancel = () => { void app.api('document.cancelPptxOpen', { ...scope, path, client }).catch(() => undefined) };
    signal.addEventListener('abort', cancel, { once: true });
    // An open can succeed just as the user cancels. Keep the reply so that
    // this particular client can still be released in that case.
    const { id, revision } = await app.api('document.open',
      { ...scope, path, editor: true, pptxEditorClient: client }).then(readDocumentId).finally(() => signal.removeEventListener('abort', cancel));
    const item = { id, revision, client };
    try {
      signal.throwIfAborted();
      const added = await enlist(id);
      signal.throwIfAborted();
      if (added && !clients.has(id)) clients.set(id, item);
    } finally {
      if (clients.get(id) !== item) await release(item);
    }
  }

  function close() {
    // A browser close event is queued. Retire the old view immediately so
    // another output action in the same turn sees only its own dialog.
    if (signal.aborted) return;
    lifetime.abort();
    parent.removeEventListener('abort', close);
    stop();
    for (const id of clients.keys()) remove(id);
    if (dialog.open) dialog.close();
    dialog.remove();
  }
  parent.addEventListener('abort', close, { once: true });
  dialog.oncancel = event => { event.preventDefault(); close() };
  dialog.onclose = close;
  return { signal, add, remove, close };
}
