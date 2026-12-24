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

const checkFiles = documentCheck('docx', 'inspection');

const fixtures = checkFiles.fixtures;
const output = checkFiles.output;
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { create } = await installed('growth.document.docx/dist/format.js');
const { compileDocxArchive } = await installed('growth.document.docx/dist/engine/docxRuntime/compiler/package.js');
const { readOoxmlArchive } = await installed('document/dist/opc/opc/package.js');
const body = 'word/document.xml';
const review = 'docx-54-inspection-register.docx';
const ranges = 'docx-54-editable-ranges.docx';
const legacy = 'docx-54-legacy-removal.docx';
const strict = 'docx-37-canal-service-notice-strict.docx';
const read = name => readFileSync(join(fixtures, name));
const source = name => open(name, read(name));
const nativeWord = session => session.preview().word;
const meta = session => session.preview().wordPackage.properties;
function apply(session, command) {
  const receipt = session.apply(command);
  assert.equal(receipt.changed, true);
  return receipt;
}
function save(name, session, tag = 'native') {
  const path = join(output, tag + '-' + name);
  writeFileSync(path, session.save());
  return open(name, readFileSync(path));
}

test('DOCX-E262 inspects authored comments and tracked changes while final view suppresses the markers', async () => {
  const session = source(review);
  const initial = nativeWord(session);
  assert.ok(initial.comments.length > 0);
  assert.ok(initial.revisions.length > 0);
  apply(session, { kind: 'word.setCustomProperty', name: 'Inspection State', valueType: 'lpwstr', value: 'Logged' });
  const reopened = save(review, session, 'inspection');
  assert.deepEqual(nativeWord(reopened).comments.map(item => item.id), initial.comments.map(item => item.id));
  assert.deepEqual(nativeWord(reopened).revisions.map(item => item.id), initial.revisions.map(item => item.id));
  assert.ok(!reopened.preview({ reviewMode: 'final' }).word.blocks.some(block => block.runs?.some(run => run.revision)));
  const driver = create();
  try {
    await driver.open({ id: 'inspection', name: review, bytes: reopened.serialize(), history: [], cleanCursor: 0, cursor: 0 });
    const report = await driver.project('inspection', { view: 'word-document-inspection', reviewMode: 'final' });
    assert.deepEqual(report.comments.map(({ id, author, text }) => ({ id, author, text })),
      initial.comments.map(({ id, author, text }) => ({ id, author, text })));
    assert.deepEqual(report.revisions.map(({ id, text }) => ({ id, text })),
      initial.revisions.map(({ id, text }) => ({ id, text: text ?? '' })));
  } finally { await driver.release() }
});

test('DOCX-E263 edits typed custom properties and saves valid Strict and Transitional property parts', async () => {
  const values = [
    ['Inspection Desk Code', 'lpwstr', 'Gate 54 / approved'],
    ['Previous Readings', 'i4', 54],
    ['Certified', 'bool', true],
    ['Observed UTC', 'filetime', '2026-12-02T11:54:00+08:00'],
  ];
  for (const name of [ranges, strict]) {
    const session = source(name);
    const initial = session.ast();
    for (const [name, valueType, value] of values) apply(session, { kind: 'word.setCustomProperty', name, valueType, value });
    apply(session, { kind: 'word.setCustomProperty', name: 'Inspection Desk Code', valueType: 'lpwstr', value: 'Gate 54 / checked' });
    assert.ok(session.undo());
    assert.ok(session.redo());
    const snapshot = session.ast();
    const partPath = snapshot.container.propertyParts.custom;
    assert.equal(snapshot.mainPart, initial.mainPart);
    for (const path of [partPath, '_rels/.rels', '[Content_Types].xml']) {
      assert.equal(snapshot.xmlParts.find(part => part.path === path)?.modified, true, path);
    }
    assert.deepEqual(snapshot.container.properties.custom.map(({ name, valueType, value }) => [name, valueType, value]),
      meta(session).custom.map(({ name, valueType, value }) => [name, valueType, value]));
    const revision = session.state().revision;
    assert.equal(session.apply({ kind: 'word.setCustomProperty', name: 'Inspection Desk Code', valueType: 'lpwstr', value: 'Gate 54 / checked' }).changed, false);
    assert.equal(session.state().revision, revision);
    assert.equal(session.ast(), snapshot);
    const reopened = save(name, session, 'custom');
    assert.deepEqual(unzipSync(compileDocxArchive(snapshot, readOoxmlArchive(read(name)))), unzipSync(reopened.serialize()));
    const actual = meta(reopened).custom.map(({ name, valueType, value }) => [name, valueType, value]);
    assert.ok(actual.some(([name, type, value]) => name === 'Inspection Desk Code' && type === 'lpwstr' && value === 'Gate 54 / checked'));
    assert.ok(actual.some(([name, type, value]) => name === 'Previous Readings' && type === 'i4' && value === 54));
    assert.ok(actual.some(([name, type, value]) => name === 'Certified' && type === 'bool' && value === true));
    assert.ok(actual.some(([name, type, value]) => name === 'Observed UTC' && type === 'filetime' && value === '2026-12-02T03:54:00.000Z'));
    const parts = unzipSync(reopened.serialize());
    assert.ok(parts['docProps/custom.xml']);
    if (name === strict) assert.match(Buffer.from(parts['docProps/custom.xml']).toString(), /http:\/\/purl\.oclc\.org\/ooxml\/officeDocument\/customProperties/u);
    assert.deepEqual((await reopened.validateSchema()).issues, []);
    apply(reopened, { kind:'word.setCustomProperty', name:'Certified', remove:true });
    assert.equal(meta(save(name, reopened, 'custom-remove')).custom.some(item => item.name === 'Certified'), false);
  }
});

test('DOCX-P223/E264 parses and preserves paired editable ranges and gates edits with read-only protection', () => {
  const session = source(ranges);
  const paragraph = nativeWord(session).blocks.find(block => block.text?.startsWith('Protected text.'));
  const from = paragraph.text.indexOf('Flow'), to = paragraph.text.indexOf('. Locked tail.');
  const range = { start:{ paragraphId:paragraph.id, offset:from }, end:{ paragraphId:paragraph.id, offset:to } };
  apply(session, { kind:'word.setEditableRange', range });
  const [staged] = nativeWord(session).editableRanges;
  assert.deepEqual({ start: staged.start, end: staged.end }, range);
  apply(session, { kind:'word.setDocumentProtection', protection:{ edit:'readOnly', enforcement:true, formatting:false } });
  const edit = (startOffset, endOffset, text) => ({ kind:'word.editTextSelection', paragraphId:paragraph.id, startOffset, endOffset, text });
  assert.throws(() => session.apply(edit(0, 9, 'Unexpected')), /超出了允许编辑/u);
  assert.throws(() => session.apply(edit(from, to + 2, 'Unexpected')), /超出了允许编辑/u);
  apply(session, edit(from,to,'Dwell time verified'));
  const liveRanges = nativeWord(session).editableRanges;
  const reopened = save(ranges, session, 'range');
  assert.deepEqual(nativeWord(reopened).editableRanges, liveRanges);
  const [allowed] = nativeWord(reopened).editableRanges;
  assert.deepEqual([allowed.group, allowed.start, allowed.end],
    ['everyone', range.start, { paragraphId:paragraph.id, offset:from + 'Dwell time verified'.length }]);
  const xml = reopened.readPart(body).toString();
  assert.match(xml, /<w:permStart w:id="\d+" w:edGrp="everyone"\/><w:r[^>]*>[\s\S]*?Dwell time verified[\s\S]*?<w:permEnd w:id="\d+"\/>/u);
  assert.ok(nativeWord(reopened).blocks.some(block => block.text === 'Protected text. Dwell time verified. Locked tail.'));
  assert.throws(() => reopened.apply(edit(0,1,'X')), /超出了允许编辑/u);
  apply(reopened, { kind:'word.setDocumentProtection', protection:null });
  apply(reopened, { kind:'word.setEditableRange', remove:true, id:allowed.id });
  assert.deepEqual(nativeWord(save(ranges, reopened, 'range-remove')).editableRanges, []);

  const multi = source(ranges);
  const second = nativeWord(multi).blocks.find(block => block.text?.startsWith('Next private paragraph.'));
  const cross = { start:{ paragraphId:paragraph.id, offset:from }, end:{ paragraphId:second.id, offset:4 } };
  apply(multi, { kind:'word.setEditableRange', range:cross });
  apply(multi, { kind:'word.setDocumentProtection', protection:{ edit:'readOnly', enforcement:true, formatting:false } });
  assert.throws(() => multi.apply({ kind:'word.editTextSelection', paragraphId:second.id, startOffset:3, endOffset:5, text:'Outside' }),
    /超出了允许编辑/u);
  apply(multi, { kind:'word.editTextSelection', paragraphId:second.id, startOffset:0, endOffset:4, text:'Final' });
  const crossSaved = save(ranges, multi, 'cross-paragraph');
  assert.deepEqual(nativeWord(crossSaved).editableRanges[0].end, { paragraphId:second.id, offset:5 });
  assert.ok(nativeWord(crossSaved).blocks.some(block => block.text?.startsWith('Final private paragraph.')));
});

test('DOCX-E275 deletes the selected legacy drawing, preserves shared preview bytes and reopens', () => {
  const session = source(legacy);
  const selected = nativeWord(session).blocks.find(block => block.drawingKind === 'embedded-object');
  assert.equal(selected.drawingId, 'archive-capsule-preview');
  const png = session.readPart('word/media/image1.png');
  apply(session, { kind:'word.deleteDrawing', drawingId:selected.drawingId });
  assert.ok(session.undo());
  assert.ok(nativeWord(session).blocks.some(block => block.drawingId === selected.drawingId));
  assert.ok(session.redo());
  const reopened = save(legacy, session, 'legacy-removal');
  assert.ok(!nativeWord(reopened).blocks.some(block => block.drawingId === selected.drawingId));
  assert.deepEqual(reopened.readPart('word/media/image1.png'), png);
  assert.throws(() => reopened.readPart(selected.partPath), /OOXML part is missing/u);
  assert.doesNotMatch(reopened.readPart('word/_rels/document.xml.rels').toString(), /rOpaqueCapsule|rOpaquePreview/u);
  assert.ok(reopened.readPart('word/embeddings/river-reading.xlsx').length > 100);
});
