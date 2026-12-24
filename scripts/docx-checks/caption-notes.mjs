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
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { unzipSync } from 'fflate';
import { captionNoteFixtures, chartCaption, noteLink, noteText, pictureCaption } from '../docx-caption-note-cases.mjs';

const checkFiles = documentCheck('docx', 'caption-notes');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');

const fixtureRoot = checkFiles.root;
const savedRoot = checkFiles.output;
const [file] = captionNoteFixtures;
const bytes = readFileSync(join(fixtureRoot, '__echoink_document_fixtures__', 'docx', file));
const original = unzipSync(bytes);
const paragraph = (session, prefix) => session.ast().word.blocks.find(block => block.text?.startsWith(prefix));
const field = (session, prefix, opcode) => session.ast().word.fields
  .find(field => field.paragraphId === paragraph(session, prefix)?.id && field.instruction.startsWith(opcode));
const imageAnchor = (session, kind) => {
  for (const paragraph of session.ast().word.blocks) {
    const media = paragraph.runs?.map(run => run.image).find(image => image?.drawingId && (image.drawingKind === 'chart') === (kind === 'chart'));
    if (media) return { paragraph, media };
  }
  assert.fail(kind + ' anchor missing');
};
function caption(session, kind, title, label = 'Figure', placement = 'after') {
  const { paragraph, media } = imageAnchor(session, kind);
  return session.apply({ kind: 'word.insertCaption', paragraphId: paragraph.id, objectKind: kind,
    objectId: media.drawingId, label, text: title, placement });
}
function assertParts(saved, changed, added = []) {
  const after = unzipSync(saved);
  assert.deepEqual(Object.keys(after).sort(), [...Object.keys(original), ...added].sort());
  for (const name of Object.keys(original).filter(name => !changed.includes(name))) assert.deepEqual(after[name], original[name], name);
  return after;
}

test('DOCX-E203 inserts correct native Figure SEQ captions below the picture and the selected chart', () => {
  const session = open(file, bytes);
  const picture = imageAnchor(session, 'picture');
  const chart = imageAnchor(session, 'chart');
  assert.equal(chart.media.partPath, 'word/charts/inspection-pressure.xml');
  assert.deepEqual(caption(session, 'picture', 'Control console close-up').changedParts, ['word/document.xml']);
  assert.deepEqual(caption(session, 'chart', 'Inspection pressure chart').changedParts, ['word/document.xml']);
  const table = session.ast().word.blocks.find(block => block.type === 'table');
  const firstCell = table.rows[0].cells[0].blocks[0];
  session.apply({ kind: 'word.insertCaption', paragraphId: firstCell.id, objectKind: 'table',
    objectId: table.id, label: 'Table', text: 'Control register', placement: 'before' });
  const saved = session.save();
  const result = open(file, saved);
  const word = result.ast().word;
  assert.equal(field(result, pictureCaption, 'SEQ').result, '4');
  assert.equal(field(result, chartCaption, 'SEQ').result, '5');
  assert.equal(field(result, 'Table 1', 'SEQ').result, '1');
  const position = id => word.blocks.findIndex(block => block.id === id);
  assert.ok(position(paragraph(result, pictureCaption).id) > position(picture.paragraph.id));
  assert.ok(position(paragraph(result, chartCaption).id) > position(chart.paragraph.id));
  assert.equal(position(paragraph(result, 'Table 1').id) + 1, position(table.id));
  assert.equal(word.bookmarks.filter(bookmark => bookmark.name.startsWith('_RefCaption')).length, 3);
  const doc = Buffer.from(assertParts(saved, ['word/document.xml'])['word/document.xml']).toString();
  assert.match(doc, /w:instr="SEQ Figure \\\* ARABIC"/u);
  assert.match(doc, /w:instr="SEQ Table \\\* ARABIC"/u);
});

test('DOCX-E204 inserts a native REF to the selected caption and re-evaluates the bookmark after editing', () => {
  const session = open(file, bytes);
  caption(session, 'picture', 'Control console close-up');
  const current = field(session, pictureCaption, 'SEQ');
  const target = paragraph(session, 'For the inspection see: ');
  session.apply({ kind: 'word.insertCaptionReference', paragraphId: target.id, offset: target.text.length, captionFieldId: current.id });
  const first = field(session, 'For the inspection see: ', 'REF');
  assert.equal(first.result, pictureCaption);
  const existing = session.ast().word.bookmarks.find(mark => mark.startParagraphId === current.paragraphId);
  assert.equal(first.instruction, 'REF ' + existing.name + ' \\h');
  assert.equal(first.href, '#' + existing.name);
  session.apply({ kind: 'word.updateField', fieldId: current.id, result: '14' });
  session.apply({ kind: 'word.refreshFields', fieldIds: [first.id] });
  const saved = session.save();
  const result = open(file, saved);
  const reopened = field(result, 'For the inspection see: ', 'REF');
  assert.equal(reopened.result, 'Figure 14 — Control console close-up');
  assert.equal(reopened.href, first.href);
  assert.equal(paragraph(result, reopened.result).id, current.paragraphId);
  assert.match(Buffer.from(assertParts(saved, ['word/document.xml'])['word/document.xml']).toString(),
    /w:instr="REF _RefCaption[0-9A-F]+ \\h"/u);
});

test('DOCX-E207 converts the selected rich footnote to an endnote with its styles, links and existing ids', () => {
  const session = open(file, bytes);
  const operation = session.apply({ kind: 'word.convertFootnoteToEndnote', noteId: '7' });
  assert.deepEqual([...operation.changedParts].sort(), ['word/_rels/endnotes.xml.rels', 'word/document.xml', 'word/endnotes.xml', 'word/footnotes.xml']);
  assert.ok(session.undo());
  assert.deepEqual(session.serialize(), bytes);
  assert.ok(session.redo());
  const saved = session.save();
  const result = open(file, saved);
  assert.deepEqual(result.ast().word.footnotes.map(note => note.id), ['8']);
  assert.deepEqual(result.ast().word.endnotes.map(note => note.id), ['7', '8']);
  const converted = result.ast().word.endnotes.find(note => note.id === '8');
  assert.equal(converted.text, noteText);
  assert.equal(converted.paragraphId, paragraph(result, 'Use the archived').id);
  assert.equal(converted.blocks[0].styleId, 'EndnoteText');
  assert.equal(converted.blocks[0].runs.find(run => run.text.startsWith('Quality assurance')).bold, true);
  assert.equal(converted.blocks[0].runs.find(run => run.text === 'Field review source').href, noteLink);
  const parts = assertParts(saved, ['word/document.xml', 'word/endnotes.xml', 'word/footnotes.xml'], ['word/_rels/endnotes.xml.rels']);
  assert.match(Buffer.from(parts['word/document.xml']).toString(), /<w:endnoteReference w:id="8"\/>/u);
  const notePart = Buffer.from(parts['word/endnotes.xml']).toString();
  const extension = Buffer.from(original['word/footnotes.xml']).toString().match(/xmlns:ext="[^"]+"/u)?.[0];
  assert.ok(extension && notePart.includes(extension), 'conversion retains the exact source extension namespace');
  assert.match(notePart, /ext:ledger="QA-21"/u);
  assert.match(notePart, /<w:endnoteRef\/>/u);
  assert.match(Buffer.from(parts['word/_rels/endnotes.xml.rels']).toString(), /Target="https:\/\/example.org\/inspection-note" TargetMode="External"/u);
  writeFileSync(join(savedRoot, 'caption-note-register-native-saved.docx'), saved);
});
