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
export async function installWindowStyles(source: Document, child: Window, format: string): Promise<boolean> {
  const doc = child.document;
  const events = new AbortController();
  const pending: Promise<boolean>[] = [];
  const options = { once: true, signal: events.signal };
  try {
    // Copy in cascade order. Each view keeps its own sheet when the source
    // is unmounted or another format becomes active.
    for (const original of source.head.querySelectorAll<HTMLLinkElement | HTMLStyleElement>(
      'link[rel="stylesheet"], style[data-document-ui]')) {
      if (original.tagName === 'STYLE' && original.dataset.documentUi !== format) continue;
      const copy = doc.importNode(original, true);
      if (original instanceof HTMLLinkElement) {
        copy.setAttribute('href', original.href);
        pending.push(new Promise(resolve => {
          copy.addEventListener('load', () => resolve(true), options);
          copy.addEventListener('error', () => resolve(false), options);
        }));
      }
      doc.head.append(copy);
    }
    const hidden = new Promise<boolean>(resolve =>
      child.addEventListener('pagehide', () => resolve(false), options));
    return await Promise.race([hidden, Promise.all(pending).then(values => values.every(Boolean))]);
  } finally {
    events.abort();
  }
}
