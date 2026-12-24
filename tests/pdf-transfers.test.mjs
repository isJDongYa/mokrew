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
import { createPdfTransfers } from '../dist/tree/node_modules/@mokrew/growth.document.pdf/dist/ui/pdf-transfers.js';

function fixture() {
  const lifetime = new AbortController();
  const request = new AbortController();
  const response = Promise.withResolvers();
  const reads = [], writes = [];
  const document = { id: 'invoice', revision: 3, astRevision: 5, mode: 'edit', name: 'invoice.pdf' };
  const host = {
    app: { language: 'en' }, lifetime: lifetime.signal, signal: request.signal, document, snapshot: {},
    page: 1, pending: Promise.resolve(), commit: async () => {},
    read(fields) { reads.push(fields); return response.promise; },
    apply(edit) { writes.push(edit); },
  };
  return { host, document, lifetime, request, reads, writes, response, controls: createPdfTransfers(host) };
}

test('PDF transfers read permissions when building the ribbon', () => {
  const { host, controls } = fixture();
  assert.equal(typeof controls().previewPageImport, 'function');
  host.snapshot = { pdfAccess: { annotate: false, form: false } };
  assert.equal(controls().importAnnotations, undefined);
  assert.equal(controls().importFormData, undefined);
  assert.equal(controls().flattenFormCopy, undefined);
  host.snapshot = { metadata: { encrypted: true } };
  assert.equal(typeof controls().importAnnotations, 'function');
  assert.equal(typeof controls().importFormData, 'function');
  assert.equal(controls().flattenFormCopy, undefined);
});

test('a late field preview cannot open or edit a different document, mode or AST', async () => {
  for (const change of [{ id: 'other' }, { mode: 'read' }, { astRevision: 6 }, { revision: 4 }]) {
    const { controls, host, document, reads, response, writes } = fixture();
    const preview = controls().importFormData({ name: 'input.xfdf', base64: 'YWJj' }, () => {});
    assert.deepEqual(reads, [{ view: 'form-data-import-preview', dataBase64: 'YWJj' }]);
    host.document = { ...document, ...change };
    response.resolve({ document, content: { ready: true, rows: [] } });
    await assert.rejects(preview, /form changed/);
    assert.deepEqual(writes, []);
  }
});

test('closing either scope cancels the form import before a dialog can be attached', async () => {
  for (const key of ['request', 'lifetime']) {
    const f = fixture();
    const preview = f.controls().importFormData({ name: 'input.fdf', base64: 'YWJj' }, () => {});
    f[key].abort();
    f.response.resolve({ document: f.document, content: {} });
    await assert.rejects(preview, { name: 'AbortError' });
    assert.deepEqual(f.writes, []);
  }
});

test('a changed PDF cannot publish a copy from an old field or annotation selection', async () => {
  const f = fixture();
  const pending = Promise.withResolvers();
  f.host.pending = pending.promise;
  const copy = f.controls().flattenFormCopy(['customer']);
  f.host.document = { ...f.document, revision: 4 };
  pending.resolve();
  await assert.rejects(copy, /form changed/);
  assert.deepEqual(f.reads, []);
  const g = fixture();
  g.host.read = async fields => {
    g.reads.push(fields);
    g.host.document = { ...g.document, id: 'replacement' };
    return { document: g.document, content: { base64: 'YWJj' } };
  };
  await assert.rejects(g.controls().flattenFormCopy(['note'], 2, true), /form changed/);
  assert.deepEqual(g.reads, [{ view: 'annotation-flatten-copy', pageNumber: 2, annotationIds: ['note'], includeLinkBorder: true }]);
  assert.deepEqual(g.writes, []);
});
