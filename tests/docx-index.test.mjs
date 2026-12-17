import {test} from 'node:test';
import assert from 'node:assert/strict';
import {wordReferenceFieldResult as index} from '../packages/growth.document.docx/dist/engine/docxRuntime/wordReferenceEntries.js';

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
