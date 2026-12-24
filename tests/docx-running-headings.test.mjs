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
import {wordRunningHeading} from '../dist/tree/node_modules/@mokrew/docx-shared/dist/pagination.js';

const styles=[{id:'Heading1',name:'Heading 1'},{id:'Heading2',name:'Heading 2'}];
const headings=[
  {page:2,styleId:'Heading1',text:'Start'},
  {page:2,styleId:'Heading2',text:'Details'},
  {page:2,styleId:'Heading1',text:'End'},
  {page:5,styleId:'Heading1',text:'Next section'},
];

test('running titles follow page order without rewriting the shared field cache',()=>{
  const read=(page,code='STYLEREF "Heading 1"')=>wordRunningHeading(code,page,styles,headings);
  assert.equal(read(1),'Start');
  assert.equal(read(2),'Start');
  assert.equal(read(2,'STYLEREF "heading 1" \\l'),'End');
  assert.equal(read(2,'STYLEREF Heading2 \\* MERGEFORMAT'),'Details');
  assert.equal(read(4),'End');
  assert.equal(read(5),'Next section');
  assert.equal(read(6),'Next section');
  assert.equal(read(4,'STYLEREF "Heading 3"'),undefined);
  assert.equal(read(4,'STYLEREF Heading1 \\n'),undefined);
  assert.equal(read(2),'Start');
});
