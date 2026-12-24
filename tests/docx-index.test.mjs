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
import {test} from 'node:test';
import assert from 'node:assert/strict';
import {wordReferenceFieldResult as index,wordIndexInstruction,wordIndexColumns} from '../dist/tree/node_modules/@mokrew/docx-shared/dist/reference-entries.js';

const source = {
  paragraphs: [{id:'a'},{id:'b'}], bookmarks: [],
  fields: [
    {paragraphId:'a',instruction:'XE "阿"'},
    {paragraphId:'b',instruction:'XE "一"'},
    {paragraphId:'b',instruction:'XE "阿:子"'},
  ],
  pages: {a:{label:'1'},b:{label:'2'}},
};

test('INDEX keeps stroke sorting, indented subentries and the page-number tab independent of pinyin',()=>{
  assert.equal(index('INDEX \\z "133124" \\c "2" \\e "\t"',source),'一\t2\n阿\t1\n  子\t2');
  assert.equal(index('INDEX \\z "2052" \\r',source),'阿, 1: 子, 2\n一, 2');
});

test('INDEX refuses to recalculate caches with unsupported sort codes or column counts',()=>{
  assert.equal(index('INDEX \\z "987654"',source),undefined);
  assert.equal(index('INDEX \\c "6"',source),undefined);
});

test('the DOCX index preview and writer agree on column count, page alignment and sorting',()=>{
  const spec=wordIndexInstruction({sortBy:'stroke',columns:2,rightAlign:true,identifier:''},true);
  assert.equal(wordIndexColumns(spec),2);
  assert.equal(index(spec,source),'一\t2\n阿\t1\n  子\t2');
  const runIn=wordIndexInstruction({sortBy:'pinyin',columns:3,rightAlign:true,runIn:true},true);
  assert.equal(wordIndexColumns(runIn),3);assert.equal(index(runIn,source),'阿, 1: 子, 2\n一, 2');
  assert.equal(wordIndexColumns('INDEX \\c "5"'),1);
  assert.equal(wordIndexColumns('TOC \\c "2"'),1);
});
