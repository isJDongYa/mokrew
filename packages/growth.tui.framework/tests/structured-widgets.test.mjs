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
  Buffer,
  Overlay,
  Picker,
  ScrollView,
  Table,
  Tree,
  TreeNode,
  rect,
  style,
} from '../dist/index.js';

test('scroll view renders a viewport over long content', () => {
  const buffer = Buffer.empty(8, 3);

  new ScrollView({
    lines: ['one', 'two', 'three', 'four'],
    offset: 1,
  }).render(buffer, rect(0, 0, 8, 3));

  assert.deepEqual(buffer.toPlainTextLines(), [
    'two     ',
    'three   ',
    'four    ',
  ]);
});

test('overlay renders child at aligned layer rectangle', () => {
  const buffer = Buffer.empty(12, 5);

  new Overlay({
    width: 6,
    height: 3,
    horizontal: 'center',
    vertical: 'middle',
    child: new Picker({
      items: ['one', 'two'],
      selectedIndex: 1,
      selectedStyle: style({ inverse: true }),
    }),
  }).render(buffer, rect(0, 0, 12, 5));

  assert.deepEqual(buffer.toPlainTextLines(), [
    '            ',
    '   one      ',
    '   two      ',
    '            ',
    '            ',
  ]);
  assert.equal(buffer.cellAt(3, 2).style.inverse, true);
});

test('tree renders expanded nodes with selection state', () => {
  const buffer = Buffer.empty(16, 4);
  const tree = new Tree({
    nodes: [
      new TreeNode('src', { expanded: true, children: [
        new TreeNode('index.ts'),
        new TreeNode('view.ts'),
      ] }),
      new TreeNode('tests'),
    ],
    selectedPath: [0, 1],
    selectedStyle: style({ inverse: true }),
  });

  tree.render(buffer, rect(0, 0, 16, 4));

  assert.deepEqual(buffer.toPlainTextLines(), [
    'v src           ',
    '  - index.ts    ',
    '  - view.ts     ',
    '- tests         ',
  ]);
  assert.equal(buffer.cellAt(2, 2).style.inverse, true);
});

test('table renders headers, rows, and selected row style', () => {
  const buffer = Buffer.empty(20, 4);

  new Table({
    columns: [
      { title: 'Name', width: 8 },
      { title: 'State', width: 8 },
    ],
    rows: [
      ['alpha', 'on'],
      ['beta', 'off'],
    ],
    selectedRow: 1,
    selectedStyle: style({ inverse: true }),
  }).render(buffer, rect(0, 0, 20, 4));

  assert.deepEqual(buffer.toPlainTextLines(), [
    'Name     State      ',
    'alpha    on         ',
    'beta     off        ',
    '                    ',
  ]);
  assert.equal(buffer.cellAt(0, 2).style.inverse, true);
});
