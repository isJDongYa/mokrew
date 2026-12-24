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
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { documentCheck, installed } from '../document-check.mjs';

const { fixtures, output } = documentCheck('docx', 'story-graphemes');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { compileDocxArchive } = await installed('growth.document.docx/dist/engine/docxRuntime/compiler/package.js');
const { readDocxArchive } = await installed('growth.document.docx/dist/engine/docxRuntime/opc/archiveLimits.js');
const name = 'docx-90-spillway-separate-stories.docx';
const original = readFileSync(join(fixtures, name));
const accent = 'e\u0301', family = '👨‍👩‍👧‍👦';
function target(session, kind) {
  const story = session.read({scope:'stories', limit:100}).word.items.find(s => s.kind === kind);
  const rows = () => session.read({scope:'stories', id:story.id, limit:100}).word.items;
  const location = kind === 'text-box' ? {kind:'word.editTextBoxParagraph', drawingId:story.frames[0].drawingId, paragraphIndex:0}
    : kind === 'footnote' || kind === 'endnote' ? {kind:'word.editNoteRange', noteType:kind, noteId:story.id.split(':').at(-1), paragraph:0}
    : {kind:'word.editPageStory', sectionId:story.references[0].sectionId, story:kind, type:'default', action:'editRange', paragraph:0};
  const edit = (startOffset, endOffset, changes) => ({
    ...location, startOffset, endOffset, ...(kind === 'text-box' ? {} : {expectedLength:rows()[0].length}), ...changes,
  });
  return {rows, edit};
}

function rejected(s, command, pattern = /grapheme cluster/) {
  const ast = s.ast(), state = s.state();
  assert.throws(() => s.apply(command), pattern);
  assert.equal(s.ast(), ast);
  assert.deepEqual(s.state(), state);
}

for (const kind of ['header', 'footer', 'footnote', 'endnote', 'text-box']) {
  test(kind + ' preserves a cluster across formatting runs, history and both writes', t => {
    const s = open(name, original);
    t.after(() => s.close());
    const {rows, edit} = target(s, kind);
    const initial = rows()[0].preview, start = initial.length, mid = start + accent.length, end = mid + family.length;
    const payload = accent + family + '.';
    assert.ok(s.apply(edit(start, start, {text:payload})).changed);
    const plain = s.ast();
    rejected(s, edit(start + 1, mid, {text:''}));
    rejected(s, edit(mid, mid + 2, {text:'X'}));
    // A run can style one scalar while edits to the text must use whole graphemes.
    assert.ok(s.apply(edit(start + 1, mid, {format:{italic:true}})).changed);
    assert.ok(s.apply(edit(mid, mid + 2, {format:{bold:true}})).changed);
    assert.equal(rows()[0].preview, initial + payload);
    const styled = s.ast();
    rejected(s, edit(mid, mid + 1, {format:{italic:true}}), /split inside a Unicode character/);
    rejected(s, edit(start, start + 1, {text:'X'}));
    rejected(s, edit(start + 1, mid, {text:''}));
    rejected(s, edit(mid + 2, end, {text:''}));
    rejected(s, edit(mid, mid + 2, {text:'X'}));
    rejected(s, edit(mid + 2, mid + 2, {text:'!'}));
    rejected(s, edit(start + 1, start + 1, {split:true, text:''}));
    rejected(s, edit(mid + 1, end, {text:''}));
    rejected(s, {kind:'document.batch', commands:[
      edit(end, end + 1, {text:'!'}), edit(mid + 2, end, {text:''}),
    ]}, e => e.commandIndex === 1 && /grapheme cluster/.test(e.message));
    s.undo(); s.undo();
    assert.equal(s.ast(), plain);
    s.redo(); s.redo();
    assert.equal(s.ast(), styled);
    const compressed = new Map();
    const entries = readDocxArchive(original, undefined, undefined, (path, part) => compressed.set(path, part));
    for (const mode of ['incremental', 'full']) {
      const bytes = compileDocxArchive(styled, s.entries(), mode, {entries, compressed});
      const parts = unzipSync(bytes);
      const xml = Object.entries(parts).filter(([path]) => path.endsWith('.xml')).map(([,v]) => strFromU8(v));
      assert.equal(xml.filter(v => /<w:i\/><w:iCs\/><\/w:rPr><w:t\b[^>]*>\u0301<\/w:t>/.test(v)
        && /<w:b\/><w:bCs\/><\/w:rPr><w:t\b[^>]*>👨<\/w:t>/.test(v)).length, 1);
      const path = join(output, kind + '-' + mode + '.docx');
      writeFileSync(path, bytes);
      const cold = open(name, readFileSync(path));
      try {
        const next = target(cold, kind);
        assert.equal(next.rows()[0].preview, initial + payload);
        rejected(cold, next.edit(start + 1, mid, {text:''}));
        rejected(cold, next.edit(mid, mid + 2, {text:'X'}));
        assert.ok(cold.apply(next.edit(mid, end, {text:''})).changed);
        assert.ok(cold.apply(next.edit(start, mid, {text:'É'})).changed);
        assert.equal(next.rows()[0].preview, initial + 'É.');
        const last = open(name, cold.serialize());
        try { assert.equal(target(last, kind).rows()[0].preview, initial + 'É.'); }
        finally { last.close(); }
      } finally { cold.close(); }
    }
  });
}

test('text box selection checks the original two paragraphs before joining', t => {
  const s = open(name, original);
  t.after(() => s.close());
  const {edit, rows} = target(s, 'text-box');
  const initial = rows()[0].preview, at = initial.length;
  s.apply(edit(at, at, {text:accent + 'e'}));
  const left = rows()[0].length;
  s.apply(edit(left, left, {split:true, text:''}));
  const tail = '\u0301.' + accent;
  s.apply({kind:'word.editTextBoxParagraph', drawingId:edit(0, 0, {}).drawingId,
    paragraphIndex:1, startOffset:0, endOffset:0, text:tail});
  const joinAt = (start, end) => edit(start, end, {endParagraphIndex:1, text:'/'});
  rejected(s, joinAt(at + 1, 0));
  rejected(s, joinAt(left, tail.length - 1));
  assert.ok(s.apply(joinAt(left, 0)).changed);
  assert.equal(rows()[0].preview, initial + accent + 'e/' + tail);
});

for (const [type, field] of [
  ['empty', '<w:fldSimple w:instr=" AUTHOR "/>'],
  ['simple', '<w:fldSimple w:instr=" AUTHOR "><w:r><w:t>Jane</w:t></w:r></w:fldSimple>'],
  ['complex', '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> AUTHOR </w:instrText></w:r>' +
    '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>Jane</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>'],
]) {
  test('header field result and following text stay separate: ' + type, t => {
    const parts = unzipSync(original), header = 'word/header1.xml';
    const suffix = '\u0301.' + accent;
    parts[header] = strToU8(strFromU8(parts[header]).replace('</w:p>',
      field + '<w:r><w:t>' + suffix + '</w:t></w:r></w:p>'));
    const s = open(name, zipSync(parts));
    t.after(() => s.close());
    const {edit, rows} = target(s, 'header');
    const p = rows()[0].preview;
    assert.ok(p.endsWith((type === 'empty' ? 'header' : 'Jane') + suffix));
    const start = p.length - suffix.length;
    rejected(s, edit(p.length - 1, p.length, {text:''}));
    assert.ok(s.apply(edit(start, start + 1, {text:'!'})).changed);
    assert.equal(rows()[0].preview, p.slice(0, start) + '!.' + accent);
    assert.ok(strFromU8(unzipSync(s.serialize())[header]).includes(field));
  });
}
