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
import { loadDocumentClient, type Interfaces } from '@mokrew/workbench/ui/document-modules';

type Client = Interfaces[keyof Interfaces];
const mounted = new WeakMap<Document, Map<Client, { style: HTMLStyleElement; views: number }>>();

function mountStyles(owner: Document, client: Client, format: string) {
  let styles = mounted.get(owner);
  if (!styles) mounted.set(owner, styles = new Map<Client, { style: HTMLStyleElement; views: number }>());
  let shared = styles.get(client);
  if (!shared) {
    if (!client.stylesheet) throw new Error('缺少文档控件样式 ' + format);
    const style = owner.createElement('style');
    style.dataset.documentUi = format;
    style.textContent = client.stylesheet;
    const base = owner.head.querySelector('link[href="/panels.css"]');
    owner.head.insertBefore(style, base?.nextSibling ?? null);
    styles.set(client, shared = { style, views: 0 });
  }
  shared.views++;
  return () => {
    if (--shared.views === 0) {
      shared.style.remove();
      styles.delete(client);
    }
  };
}

export function documentInterface(owner: Document) {
  let release: (() => void) | undefined;
  let generation = 0;
  let active: keyof Interfaces | undefined;
  let module: Interfaces[keyof Interfaces] | undefined;
  return {
    async attach(format: keyof Interfaces, signal: AbortSignal) {
      if (signal.aborted) return;
      const request = ++generation;
      if (format === active) return;
      const implementation = await loadDocumentClient(format);
      if (signal.aborted || generation !== request) return;
      const next = mountStyles(owner, implementation, format);
      release?.();
      release = next;
      active = format;
      module = implementation;
    },
    async project<F extends keyof Interfaces, T>(format: F, signal: AbortSignal,
      render: (client: Interfaces[F]) => Promise<T>) {
      signal.throwIfAborted();
      const client = await loadDocumentClient(format);
      signal.throwIfAborted();
      const release = mountStyles(owner, client, format);
      try {
        const result = await render(client);
        signal.throwIfAborted();
        return result;
      } finally { release() }
    },
    async preview<F extends keyof Interfaces>(format: F, signal: AbortSignal,
      show: (client: Interfaces[F]) => HTMLDialogElement | undefined) {
      signal.throwIfAborted();
      const client = await loadDocumentClient(format);
      signal.throwIfAborted();
      const unmount = mountStyles(owner, client, format);
      let dialog: HTMLDialogElement | undefined;
      const close = () => {
        signal.removeEventListener('abort', close);
        dialog?.removeEventListener('close', close);
        unmount();
      };
      try {
        dialog = show(client);
        if (!dialog?.open || signal.aborted) close();
        else {
          signal.addEventListener('abort', close, { once: true });
          dialog.addEventListener('close', close, { once: true });
        }
      } catch (error) {
        close();
        throw error;
      }
    },
    get<F extends keyof Interfaces>(format: F): Interfaces[F] {
      if (active !== format || !module) throw new Error('文档界面尚未挂载 ' + format);
      return module as Interfaces[F];
    },
    detach() {
      generation++;
      release?.();
      release = undefined;
      active = undefined;
      module = undefined;
    },
  };
}
