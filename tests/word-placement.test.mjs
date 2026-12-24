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
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { wordAnchorParagraphAt, wordPlacementBox, wordPlacementChange }
  from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/ui/word-placement.js';

const page = { left: 20, top: 30, right: 820, bottom: 1230 };
const start = { clientX: 120, clientY: 230 };

test('box click uses point sizes independent of zoom and keeps the original paragraph', () => {
  for (const factor of [0.25, 0.75, 1.5]) {
    for (const vertical of [false, true]) {
      const result = wordPlacementChange(page, factor, start, undefined, 'p42', vertical);
      assert.deepEqual(result, {
        editInsertedTextBox: true, selectPlacedDrawing: false,
        command: {
          kind: 'word.insertTextBox', afterParagraphId: 'p42', placement: 'floating',
          direction: vertical ? 'eaVert' : 'horz', horizontalOffset: 100 * factor, verticalOffset: 200 * factor,
          width: vertical ? 64 : 180, height: vertical ? 180 : 64,
        },
      });
    }
  }
});

test('backwards drag clips to page and positions the drawing using the same box as the preview', () => {
  const end = { clientX: -20, clientY: -180 };
  assert.deepEqual(wordPlacementBox(page, 0.75, start, end), { left: 20, top: 30, width: 100, height: 200 });
  const drawing = Object.freeze({ kind: 'word.insertImage', mimeType: 'image/png', base64: 'abc', width: 220, height: 33 });
  const result = wordPlacementChange(page, 0.75, start, end, 'p1', false, drawing);
  assert.deepEqual(result, {
    selectPlacedDrawing: true, editInsertedTextBox: false,
    command: { ...drawing, afterParagraphId: 'p1', placement: 'floating', horizontalOffset: 0, verticalOffset: 0, width: 75, height: 150 },
  });
  const click = wordPlacementChange(page, 0.75, start, undefined, 'p1', false, drawing).command;
  assert.deepEqual([click.width, click.height], [220, 33]);
});

test('short drag and oversized pages respect drawing size limits in points', () => {
  const shape = { kind: 'word.insertShape', geometry: 'rect' };
  const { command } = wordPlacementChange(page, 2, start, { clientX: 121, clientY: 2000 }, 'p2', false, shape);
  assert.equal(command.width, 24);
  assert.equal(command.height, 1200);
  assert.equal(command.geometry, 'rect');
});

test('anchors skip a different view and paragraphs no longer in the current AST', () => {
  const make = id => ({ dataset: { paragraph: id }, closest() { return this; } });
  const other = make('p1'), stale = make('p2'), local = make('p1');
  const root = { ownerDocument: { elementsFromPoint: () => [other, stale, local] }, contains: node => node !== other };
  const nodes = new Map([['p1', {}]]);
  assert.equal(wordAnchorParagraphAt(root, nodes, 12, 19), local);
  nodes.clear();
  assert.equal(wordAnchorParagraphAt(root, nodes, 12, 19), undefined);
});
