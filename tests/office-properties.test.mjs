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
import { officePropertyRows } from '../dist/tree/node_modules/@mokrew/document/dist/ui/office-properties.js';

test('document metadata preserves distinct core, application and same-named custom values', () => {
  const metadata = {
    core: {title:'Tide register',creator:'Editor',subject:'Gates',created:'2026-01-01',modified:'2026-03-02'},
    extended: {Application:'Desktop',Company:'Harbor'},
    custom: [
      {name:'Title',value:'Custom'}, {name:'Open',value:false}, {name:'Count',value:0},
      {name:'Codes',value:['private']}, {name:'Null',value:null}, {name:'',value:'unnamed'},
    ],
  };
  const before = structuredClone(metadata);
  const rows = officePropertyRows(metadata);
  assert.deepEqual(rows.identity, [[['标题','Title'],'Tide register'],[['作者','Author'],'Editor']]);
  assert.deepEqual(rows.details.map(([label, value]) => [label[1], value]), [
    ['Subject','Gates'], ['Created','2026-01-01'], ['Modified','2026-03-02'], ['Application','Desktop'],
  ]);
  assert.deepEqual(rows.custom, [
    [['Title','Title'],'Custom'], [['Open','Open'],'false'], [['Count','Count'],'0'],
  ]);
  assert.deepEqual(metadata, before);
});

test('missing property parts yield empty values and no stale data from other documents', () => {
  const rows = officePropertyRows({core:null, extended:[], custom:[null, 1]});
  assert.ok([...rows.identity, ...rows.details].every(([, value]) => value === ''));
  assert.deepEqual(rows.custom, []);
});
