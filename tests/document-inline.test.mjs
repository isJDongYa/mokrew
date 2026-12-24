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
import { replaceRunText, textReplacement } from '../dist/tree/node_modules/@mokrew/document/dist/ui/document-inline.js';

test('native edit targets distinguish equal characters with independent run styles', () => {
  for (const glyph of ['甲', '𝄞', '👩‍💻']) {
    const n = glyph.length;
    for (const start of [0, n]) {
      const end = start + n;
      assert.deepEqual(textReplacement(glyph + glyph, glyph, { start, end }), { start, end, text: '' });
      assert.deepEqual(textReplacement(glyph, glyph + glyph, { start, end: start }), { start, end: start, text: glyph });
    }
    assert.deepEqual(textReplacement(glyph.repeat(3), glyph.repeat(2), { start: 0, end: 2*n }),
      { start: 0, end: 2*n, text: glyph });
  }
});

test('invalid and stale targets cannot overwrite a different portion of the paragraph', () => {
  for (const target of [{ start: -1, end: 0 }, { start: 3, end: 2 }, { start: 0, end: 6 },
    { start: 0, end: 1 }, { start: 2, end: 3 }, undefined]) {
    assert.deepEqual(textReplacement('甲💎乙', '甲💚乙', target), { start: 1, end: 3, text: '💚' });
  }
});

test('inline text keeps run metadata and Unicode boundaries when inserting and clearing text', () => {
  const runs = [{ text: '甲𝄞', bold: true }, { text: '乙', color: '#012345' }]
  assert.equal(replaceRunText(runs, '甲𝄞乙'), runs)
  assert.deepEqual(replaceRunText(runs, '甲😀乙'), [
    { text: '甲', bold: true }, { text: '😀', bold: true }, { text: '乙', color: '#012345' },
  ])
  assert.deepEqual(replaceRunText([], '起'), [{ text: '起' }])
  assert.deepEqual(replaceRunText(runs, ''), [{ text: '', bold: true }])
  assert.deepEqual(replaceRunText([{ bold: true }], ''), [{ bold: true, text: '' }])
})
