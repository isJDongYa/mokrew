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
import { comparisonPlan } from '../dist/tree/node_modules/@mokrew/growth.document.pdf/dist/compare-ast.js';
import { capturedPage, tokenizePdfComparison } from '../dist/tree/node_modules/@mokrew/growth.document.pdf/dist/compare.js';
import { imagePlacements } from '../dist/tree/node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime/document/pdfOcrGeometry.js';
import { needsPdfShaping } from '../dist/tree/node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime/editing/pdfTextShaping.js';

test('PDF comparison checks the projected plan, page and each glyph before use', () => {
  const page = {
    page: 1, handle: { documentId: 'A', revision: 1, nodeId: 'p1' }, text: 'hello', words: ['hello'],
    textNodes: [{ nodeId: 'n1', key: 'key' }], objects: [], appearance: '', content: '', encoding: '', environment: '', size: '',
  };
  const plan = { source: 'source', pages: [page] };
  assert.deepEqual(comparisonPlan(plan), plan);
  assert.throws(() => comparisonPlan({ ...plan, pages: [{ ...page, words: [null] }] }), TypeError);
  const run = { transform: [1, 0, 0, 1, 12, 40], fontSize: 12, advances: [['A', 8, 8], ['B', '8', 8], null, ['C', 7, 7]] };
  const tokens = tokenizePdfComparison([run], 100, 100);
  assert.equal(tokens.map(t => t.text).join(''), 'AC');
  const projection = { name: 'A', total: 1, page: 1, width: 100, height: 100, tokens };
  assert.equal(capturedPage(projection).tokens, tokens);
  assert.throws(() => capturedPage({ ...projection, tokens: [{ text: 'x', box: [1, 2, 3] }] }), TypeError);
});

test('PDF OCR recovers dimensions from drawing operations and skips unusable placements', () => {
  const image = { occurrenceId: 'id', resourceId: 'bitmap', transform: [20, 0, 0, 10, 0, 0] };
  const draw = { type: 'drawImage', resourceId: 'bitmap', width: 40, height: 30 };
  const placements = imagePlacements([null, image, { ...image, transform: [0, 0, 0, 0, 0, 0] }], [draw, null]);
  assert.equal(placements.length, 1);
  assert.equal(placements[0].width, 40);
  assert.equal(placements[0].height, 30);
  assert.ok(placements[0].pageToPixel.every(Number.isFinite));
  assert.deepEqual(imagePlacements([image], [{ ...draw, width: '40' }]), []);
});

test('PDF text shaping initializes the bidi factory and recognizes mixed scripts', () => {
  assert.equal(needsPdfShaping('PDF 123'), false);
  assert.equal(needsPdfShaping('PDF שלום'), true);
});
