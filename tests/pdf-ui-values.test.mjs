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
import { pdfTextMarkupQuad } from '../dist/tree/node_modules/@mokrew/growth.document.pdf/dist/ui/pdf-text-markup.js';
import { pdfAnnotationVertices } from '../dist/tree/node_modules/@mokrew/growth.document.pdf/dist/ui/pdf-polygon-handles.js';
import { PdfWorkQueue } from '../dist/tree/node_modules/@mokrew/growth.document.pdf/dist/ui/pdf-work-queue.js';

test('PDF partial markup uses glyph advances and declines inconsistent runs', () => {
  const item = { text: 'AB', width: 40, height: 10, x: 10, y: 5, advances: [['A', 1], ['B', 3]] };
  assert.deepEqual(pdfTextMarkupQuad(item, 1, 2).map(p => p.x), [20, 50, 20, 50]);
  const broken = { ...item, advances: [['A', 1], null] };
  assert.equal(pdfTextMarkupQuad(broken, 1, 2), undefined);
  assert.deepEqual(pdfTextMarkupQuad(broken, 0, 2).map(p => p.x), [10, 50, 10, 50]);
  assert.deepEqual(pdfAnnotationVertices([1, 2, 3, 4, 5, 6]), [{x:1,y:2}, {x:3,y:4}, {x:5,y:6}]);
  assert.equal(pdfAnnotationVertices([1, 2, 3, 4, 5, NaN]), undefined);
});

test('PDF clean copy validates signed and ordinary previews and all attachment details', async t => {
  documentEditorFixture(t, { pdf: ['.pdf'] });
  const { isPdfCleanCopyOptions } = await import('../dist/tree/node_modules/@mokrew/growth.document.pdf/dist/ui/pdf-clean-copy.js');
  const options = { xmp: false, revisions: 2, metadataKeys: [], attachments: [] };
  const file = { id: 'embedded-1', names: ['name'], streams: 1 };
  assert.equal(isPdfCleanCopyOptions({ ...options, signatureImpact: 'invalidated' }), true);
  assert.equal(isPdfCleanCopyOptions({ ...options, scopes: { name: 1 }, attachments: [file] }), true);
  assert.equal(isPdfCleanCopyOptions({ ...options, attachments: [{ ...file, names: [42] }] }), false);
  assert.equal(isPdfCleanCopyOptions({ ...options, scopes: { name: '1' } }), false);
});

test('PDF cancellation preserves the original reason for input and queued reads', async () => {
  const queue = new PdfWorkQueue();
  const reason = new Error('cancelled');
  for (const kind of ['input', 'prefetch']) {
    const signal = AbortSignal.abort(reason);
    await assert.rejects(queue.run(kind, 1, signal, () => assert.fail('cancelled read')), error => error === reason);
  }
  assert.equal(await queue.run('visible', 1, undefined, async () => true), true);
});
