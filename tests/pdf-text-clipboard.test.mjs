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
import { createPdfTextClipboard } from '../dist/tree/node_modules/@mokrew/growth.document.pdf/dist/ui/pdf-text-clipboard.js';

function fixture(t) {
  const lifetime = new AbortController();
  const request = new AbortController();
  const edits = [];
  const tasks = [];
  const target = { documentId: 'doc', nodeId: 'text', streamIndex: 1, textOperandIndex: 2 };
  const doc = { id: 'doc', name: 'text.pdf', mode: 'edit', revision: 5 };
  const selection = { text: { text: 'abcde', textBlockId: 'block', editTarget: target },
    textRange: { start: 1, end: 4 }, page: 1 };
  const host = new EventTarget();
  const clipboard = {};
  const original = Object.getOwnPropertyDescriptor(navigator, 'clipboard');
  const element = Object.getOwnPropertyDescriptor(globalThis, 'Element');
  Object.defineProperty(globalThis, 'Element', { value: EventTarget, configurable: true });
  Object.defineProperty(navigator, 'clipboard', { value: clipboard, configurable: true });
  t.after(() => {
    lifetime.abort();
    if (original) Object.defineProperty(navigator, 'clipboard', original);
    else delete navigator.clipboard;
    if (element) Object.defineProperty(globalThis, 'Element', element);
    else delete globalThis.Element;
  });
  host.closest = () => null;
  const view = {
    app: { act: run => { tasks.push(run()); } }, document: doc, selection, page: 1,
    snapshot: {}, documentRoot: { dataset: {} }, host, signal: request.signal, lifetime: lifetime.signal,
    apply: async edit => { edits.push(edit); },
  };
  const { commands } = createPdfTextClipboard(view, {});
  function send(type, text = '') {
    const event = new Event(type, { cancelable: true });
    event.clipboardData = { setData: (_, next) => { text = next; }, getData: () => text };
    host.dispatchEvent(event);
    return { handled: event.defaultPrevented, text };
  }
  return { view, edits, tasks, target, commands, send, clipboard, request, lifetime };
}

test('PDF native text commands apply the same editing restrictions to keyboard and ribbon', async t => {
  const { view, edits, commands, send, tasks, target, lifetime } = fixture(t);
  for (const snapshot of [{ pdfAccess: { modify: false } }, { pdfCertifiedAnnotationsOnly: true },
    { pdfLegacyPageReorderOnly: true }]) {
    view.snapshot = snapshot;
    assert.equal(commands().cutSelection, undefined);
    assert.equal(commands().pasteText, undefined);
    assert.deepEqual(send('cut'), { handled: false, text: '' });
    assert.equal(send('paste', 'new').handled, false);
  }
  view.snapshot = { pdfAccess: { copy: false } };
  assert.equal(commands().cutSelection, undefined);
  assert.deepEqual(send('cut'), { handled: false, text: '' });
  assert.equal(send('paste', 'new').handled, true);
  view.snapshot = {};
  assert.deepEqual(send('cut'), { handled: true, text: 'bcd' });
  view.host.closest = () => ({});
  assert.equal(send('paste', 'input').handled, false);
  view.host.closest = () => null;
  lifetime.abort();
  assert.equal(send('cut').handled, false);
  await Promise.all(tasks);
  assert.deepEqual(edits, ['new', ''].map(text => ({
    operation: 'replaceText', pageNumber: 1, target, replacements: [{ start: 1, end: 4, text }],
  })));
});

test('PDF clipboard operations cannot apply to a replaced view, stale revision or cancelled request', async t => {
  const { view, edits, commands, tasks, clipboard, request } = fixture(t);
  const copied = Promise.withResolvers();
  clipboard.writeText = value => { assert.equal(value, 'bcd'); return copied.promise; };
  commands().cutSelection();
  view.document.revision++;
  copied.resolve();
  await tasks.shift();
  for (const change of [
    () => { view.document = { ...view.document, id: 'other' }; },
    () => { view.snapshot.pdfAccess = { modify: false }; },
    () => { request.abort(); },
  ]) {
    view.snapshot = {};
    const read = Promise.withResolvers();
    clipboard.readText = () => read.promise;
    commands().pasteText();
    change();
    read.resolve('new');
    await tasks.shift();
  }
  assert.deepEqual(edits, []);
});

test('PDF multiline paste checks the projected block and replaces only the selected native characters', async t => {
  const { view, edits, target, tasks, send } = fixture(t);
  const block = { id: 'block', canEditText: true, text: 'xxabcdeyy', target: { nodeId: 'block' } };
  const projection = { document: { ...view.document }, content: { pages: [{
    textBlocks: [block], textItems: [{ editTarget: target, textBlockId: block.id, textBlockStart: 2 }],
  }] } };
  view.read = async () => projection;
  assert.equal(send('paste', 'A\r\nB').handled, true);
  await tasks.shift();
  projection.document.revision++;
  assert.equal(send('paste', 'X\nY').handled, true);
  await tasks.shift();
  assert.deepEqual(edits, [{ operation: 'setTextBlockGeometry', pageNumber: 1, target: block.target, text: 'xxaA\nBeyy' }]);
});
