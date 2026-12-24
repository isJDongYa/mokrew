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
import test from 'node:test';
import assert from 'node:assert/strict';
import {
  alignRect,
  fill,
  length,
  percent,
  rect,
  splitHorizontal,
  splitVertical,
} from '../dist/index.js';

test('splits horizontal space using fixed and fill constraints', () => {
  assert.deepEqual(splitHorizontal(rect(0, 0, 100, 20), [
    length(20),
    fill(1),
    length(10),
  ]), [
    rect(0, 0, 20, 20),
    rect(20, 0, 70, 20),
    rect(90, 0, 10, 20),
  ]);
});

test('splits vertical space using fixed, percent, and fill constraints', () => {
  assert.deepEqual(splitVertical(rect(0, 0, 80, 30), [
    length(3),
    percent(50),
    fill(1),
  ]), [
    rect(0, 0, 80, 3),
    rect(0, 3, 80, 15),
    rect(0, 18, 80, 12),
  ]);
});

test('aligns overlay rectangles inside a parent and clamps oversized overlays', () => {
  assert.deepEqual(alignRect(rect(0, 0, 100, 20), {
    width: 30,
    height: 10,
    horizontal: 'center',
    vertical: 'middle',
  }), rect(35, 5, 30, 10));

  assert.deepEqual(alignRect(rect(5, 2, 20, 6), {
    width: 40,
    height: 10,
    horizontal: 'right',
    vertical: 'bottom',
  }), rect(5, 2, 20, 6));
});
