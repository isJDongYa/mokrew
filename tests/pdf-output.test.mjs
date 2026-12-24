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
import { documentEditorFixture } from './document-editor-fixture.mjs';

let createPdfOutput;
test.before(async t => {
  documentEditorFixture(t, { pdf: ['.pdf'] });
  ({ createPdfOutput } = await import('../dist/tree/node_modules/@mokrew/growth.document.pdf/dist/ui/pdf-output.js'));
});

function fixture() {
  const request = new AbortController();
  const lifetime = new AbortController();
  const result = Promise.withResolvers();
  const document = { mode: 'edit', format: 'pdf', id: 'invoice', revision: 3, astRevision: 5, name: 'invoice.pdf' };
  const calls = [], edits = [];
  const host = {
    document, app: { language: 'en' }, snapshot: {}, signal: request.signal, lifetime: lifetime.signal,
    page: 1, pending: Promise.resolve(), commit() {},
    read(fields, signal) { calls.push({ fields, signal }); return result.promise; },
    status() { return result.promise; },
    apply(edit) { edits.push(edit); },
  };
  return { host, document, request, lifetime, result, calls, edits, output: createPdfOutput(host) };
}

test('PDF copy dialogs and redaction previews discard responses for a different file or AST', async () => {
  for (const action of ['cleanCopy', 'fastWebCopy', 'conformanceCopy', 'resourceCleanup', 'previewRedaction', 'applyRedaction']) {
    for (const patch of [{ id: 'another' }, { astRevision: 6 }, { revision: 4 }]) {
      const { output, host, result, document, calls } = fixture();
      const preview = output.copies[action](1, 'redaction-1');
      assert.equal(calls.length, 1);
      host.document = { ...document, ...patch };
      result.resolve({ document, content: {} });
      await assert.rejects(preview, /changed|again/i);
    }
  }
});

test('PDF catalog reads respect access, both abort signals and the returned AST revision', async () => {
  const { host, output, result, document } = fixture();
  host.snapshot.pdfAccess = { copy: false };
  assert.equal(output.production.tools().readThumbnail, undefined);
  assert.equal(output.production.tools().readAlternatePresentation, undefined);
  host.snapshot.pdfAccess.copy = true;
  const preview = output.production.tools().readThumbnail(1, new AbortController().signal);
  result.resolve({ document: { ...document, astRevision: 9 }, content: {} });
  await assert.rejects(preview, /changed/i);
  for (const source of ['lifetime', 'request', 'popup']) {
    const f = fixture();
    const popup = new AbortController();
    const read = f.output.production.tools().readAlternatePresentation('deck', popup.signal);
    (source === 'popup' ? popup : f[source]).abort();
    assert.equal(f.calls[0].signal.aborted, true);
    f.result.resolve({ document: f.document, content: {} });
    await assert.rejects(read, { name: 'AbortError' });
  }
});

test('PDF table adjustments use the reviewed AST edit and reject stale status or a switch to read mode', async () => {
  const { output, document, result, calls, edits } = fixture();
  assert.equal(output.tableReview().exportTable, undefined);
  // planPdfTableColumns returns one vector transform per adjusted cell frame.
  const edit = { operation: 'batch', edits: [{
    operation: 'transformVectorShape', pageNumber: 1, pageTransform: [1.2, 0, 0, 1, -2, 0],
    target: { streamObjectNumber: 3, streamGenerationNumber: 0, startOperatorIndex: 0, operatorIndex: 1, start: 0, end: 8 },
  }] };
  const resize = output.tableReview().resize(1, 'grid', [12, 48], 3, new AbortController().signal);
  assert.deepEqual(calls[0].fields, { view: 'table-boundary-review', page: 1, tableId: 'grid', columnEdges: [12, 48] });
  result.resolve({ document, content: { edit } });
  await resize;
  assert.deepEqual(edits, [edit]);
  for (const patch of [{ id: 'other' }, { astRevision: 7 }, { revision: 4 }, { mode: 'read' }]) {
    const f = fixture();
    const commit = f.output.tableReview().commit(edit, 3, new AbortController().signal);
    if (patch.mode) f.host.document = { ...f.document, ...patch };
    f.result.resolve({ ...f.document, ...patch });
    await assert.rejects(commit, /changed/i);
    assert.deepEqual(f.edits, []);
  }
});
