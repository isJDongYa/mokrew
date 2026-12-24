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
import { documentCheck, installed } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { unzipSync } from 'fflate';

const checkFiles = documentCheck('docx', 'footnote-numbering');
const { createDocxDocumentSession } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { wordFootnoteCounter, wordFootnotesRestartByPage } = await installed('docx-shared/dist/note-numbering.js');

const test1 = checkFiles.root;
assert.ok(test1, 'pass the test1 directory');
const folder = join(test1,'__echoink_document_fixtures__','docx');
const cases = [
  ['comparison-layout-defaults-and-note-numbering.docx', [{restart:'eachSect'}]],
  ['comparison-footnote-numbering-scopes.docx', [
    undefined, {start:7,format:'upperLetter',restart:'eachSect'}, {start:10,format:'decimal',restart:'eachSect'},
    {start:19,format:'decimal',restart:'continuous'},
  ]],
];

for (const [name, sections] of cases) test('DOCX-P172 preserves native footnote numbering rules in ' + name, () => {
  const input = readFileSync(join(folder,name));
  const document = createDocxDocumentSession(name,input);
  const check = ({ noteNumbering, sections: authored }) => {
    assert.deepEqual(noteNumbering.footnote,{start:4,format:'lowerRoman',restart:'eachPage'});
    assert.deepEqual(authored.map(section=>section.noteNumbering?.footnote),sections);
  };
  check(document.ast().word);
  const first = document.ast().word.blocks[0];
  const result = document.apply({kind:'word.setRunFormat',paragraphId:first.id,startOffset:0,endOffset:1,format:{color:'#2357a1'}});
  assert.deepEqual(result.changedParts,['word/document.xml']);
  const bytes = document.serialize();
  const saved = unzipSync(bytes), source = unzipSync(input);
  assert.deepEqual(saved['word/settings.xml'],source['word/settings.xml']);
  assert.deepEqual(saved['word/footnotes.xml'],source['word/footnotes.xml']);
  const after = createDocxDocumentSession(name,bytes).ast().word;
  check(after);
  assert.equal(after.blocks[0].runs[0].color,'#2357A1');
});

test('DOCX-P172 chooses effective numbering independently of displayed folios', () => {
  const section = props => props ? {noteNumbering:{footnote:props}} : {};
  const word = section({start:4,format:'lowerRoman',restart:'eachPage'});
  const documentWide = section();
  const lettered = section({start:7,format:'upperLetter',restart:'eachSect'});
  const decimal = section({start:10,format:'decimal',restart:'eachSect'});
  const continuous = section({start:19,format:'decimal',restart:'continuous'});
  assert.equal(wordFootnotesRestartByPage(word,[lettered,decimal]),false);
  assert.equal(wordFootnotesRestartByPage(word,[documentWide,lettered,decimal]),true);
  const next = wordFootnoteCounter(word);
  const labels = [
    [documentWide,1],[documentWide,1],[documentWide,2],[documentWide,2],
    [lettered,8],[lettered,9],[decimal,9],[continuous,10],[continuous,11],
  ].map(([section,page])=>next({section,page}));
  assert.deepEqual(labels.map(label=>label.value),[4,5,4,5,7,8,10,11,12]);
  assert.deepEqual(labels.map(label=>label.format),[
    'lowerRoman','lowerRoman','lowerRoman','lowerRoman','upperLetter','upperLetter','decimal','decimal','decimal',
  ]);
});
