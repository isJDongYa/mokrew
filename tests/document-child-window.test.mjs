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
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { installed } from '../scripts/document-check.mjs';

const { installWindowStyles } = await installed('document/dist/ui/child-window-styles.js');

class Link extends EventTarget {
  tagName = 'LINK';
  constructor(href) { super(); this.href = href }
  setAttribute(name, value) { assert.equal(name, 'href'); this.href = value }
}

function openView(t, format) {
  const original = Object.getOwnPropertyDescriptor(globalThis, 'HTMLLinkElement');
  Object.defineProperty(globalThis, 'HTMLLinkElement', { value: Link, configurable: true });
  t.after(() => {
    if (original) Object.defineProperty(globalThis, 'HTMLLinkElement', original);
    else delete globalThis.HTMLLinkElement;
  });
  const inline = name => ({ tagName: 'STYLE', dataset: { documentUi: name }, textContent: name });
  const sheets = [new Link('https://app.invalid/base.css'), inline('pptx'), inline('docx'), new Link('https://app.invalid/panel.css')];
  const source = { head: { querySelectorAll: () => sheets } };
  const inserted = [];
  const child = Object.assign(new EventTarget(), {
    document: {
      head: { append: element => inserted.push(element) },
      importNode(element, deep) {
        assert.equal(deep, true);
        return element instanceof Link ? new Link('') : structuredClone(element);
      },
    },
  });
  const ready = installWindowStyles(source, child, format);
  return { ready, child, inserted, sheets };
}

test('each document child owns only its format styles in cascade order and waits for every linked sheet', async t => {
  const { ready, inserted, sheets } = openView(t, 'pptx');
  sheets[1].textContent = '';
  assert.deepEqual(inserted.map(node => node.href ?? node.textContent),
    ['https://app.invalid/base.css', 'pptx', 'https://app.invalid/panel.css']);
  let settled = false;
  void ready.then(() => { settled = true });
  inserted[2].dispatchEvent(new Event('load'));
  await new Promise(resolve => setImmediate(resolve));
  assert.equal(settled, false);
  inserted[0].dispatchEvent(new Event('load'));
  assert.equal(await ready, true);
});

test('a failed stylesheet prevents mounting the new document window', async t => {
  const { ready, inserted } = openView(t, 'docx');
  assert.equal(inserted[1].textContent, 'docx');
  inserted[0].dispatchEvent(new Event('load'));
  inserted[2].dispatchEvent(new Event('error'));
  assert.equal(await ready, false);
});

test('closing the child aborts pending styles without waiting for outstanding loads', { timeout: 2000 }, async t => {
  const { ready, child } = openView(t, 'docx');
  child.dispatchEvent(new Event('pagehide'));
  assert.equal(await ready, false);
});
