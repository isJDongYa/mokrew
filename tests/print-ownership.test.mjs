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
import test from 'node:test';
import { createPrintPreviews } from '../dist/tree/node_modules/@mokrew/document/dist/ui/office-print.js';
import { sheetPrintReader, sheetPrintSeries } from '../dist/tree/node_modules/@mokrew/growth.document.xlsx/dist/ui/sheet-print-series.js';

// HTMLDialogElement.close clears the flag before its queued close event.
class QueuedDialog extends EventTarget {
  open = true;
  close() {
    assert.equal(this.open, true);
    this.open = false;
  }
  notify() {
    assert.equal(this.open, false);
    this.dispatchEvent(new Event('close'));
  }
}

test('a queued close cannot restore focus or clear the next preview in this view', () => {
  const owner = createPrintPreviews({});
  const events = [];
  const first = new QueuedDialog(), next = new QueuedDialog();
  owner.own(first, { close: active => events.push(['first', active]) });
  first.close();
  assert.equal(owner.visible, false);
  owner.own(next, { close: active => events.push(['next', active]) });
  first.notify();
  assert.equal(owner.visible, true);
  owner.dispose();
  owner.dispose();
  next.notify();
  assert.deepEqual(events, [['first', false], ['next', true]]);
  assert.equal(owner.visible, false);
});

test('only an accepted publication survives disposal and has no remaining view to focus', () => {
  for (const accepted of [true, false]) {
    const owner = createPrintPreviews({});
    const dialog = new QueuedDialog();
    const events = [];
    owner.own(dialog, {
      detach() { events.push('detach'); return accepted },
      close(active) { events.push(active) },
    });
    owner.dispose();
    owner.dispose();
    assert.equal(owner.visible, false);
    assert.equal(dialog.open, accepted);
    if (accepted) dialog.close();
    dialog.notify();
    assert.deepEqual(events, ['detach', !accepted]);
  }
});

test('a second view cannot close another view’s preview or detach a cancelled job', () => {
  const a = createPrintPreviews({}), b = createPrintPreviews({});
  const first = new QueuedDialog(), second = new QueuedDialog();
  a.own(first, { detach() { assert.fail('cancelled output must not be detached') } });
  b.own(second);
  first.close();
  a.dispose();
  first.notify();
  assert.equal(b.visible, true);
  b.dispose();
  assert.equal(second.open, false);
  second.notify();
});

test('print source rejects a changed service version, a superseded view and in-flight cancellation', async () => {
  for (const reason of ['revision', 'view', 'cancel', 'expired']) {
    const gate = Promise.withResolvers();
    const controller = new AbortController();
    let current = reason !== 'expired';
    let calls = 0;
    const { read } = sheetPrintReader({
      revision: 4, valid: () => current,
      async read(fields, signal) {
        assert.equal(signal, controller.signal);
        calls++;
        return gate.promise;
      },
    }, 'changed');
    const pending = read({ view: 'print' }, controller.signal);
    if (reason === 'view') current = false;
    if (reason === 'cancel') controller.abort();
    gate.resolve({ document: { revision: reason === 'revision' ? 5 : 4 }, content: { count: 2 } });
    await assert.rejects(pending, reason === 'cancel' ? { name: 'AbortError' } : /changed/);
    assert.equal(calls, reason === 'expired' ? 0 : 1);
  }
});

test('print ranges reuse page one and fetch only the requested sheets and pages', async () => {
  const requests = [];
  const { read } = sheetPrintReader({
    revision: 7, valid: () => true,
    async read(fields) {
      requests.push(fields);
      return { document: { revision: 7 }, content: { count: 5, number: fields.page } };
    },
  }, 'changed');
  const signal = new AbortController().signal;
  const series = await sheetPrintSeries(fields => read(fields, signal), 'A', 'D2:G80');
  assert.equal(series.count, 5);
  assert.equal((await series.page(1)).number, 1);
  assert.equal((await series.page(4)).number, 4);
  const other = await sheetPrintSeries(fields => read(fields, signal), 'B');
  assert.equal((await other.page(1)).number, 1);
  assert.deepEqual(requests, [
    { view: 'print', sheet: 'A', page: 1, range: 'D2:G80' },
    { view: 'print', sheet: 'A', page: 4, range: 'D2:G80' },
    { view: 'print', sheet: 'B', page: 1 },
  ]);
});
