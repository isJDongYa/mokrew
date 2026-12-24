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
import { createHash } from 'node:crypto';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';

const checkFiles = documentCheck('docx', 'ast-fidelity');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { readDocxAgentView } = await installed('growth.document.docx/dist/engine/docxRuntime/ast/agentView.js');

const fixtureRoot = checkFiles.root;
const folder = join(fixtureRoot, '__echoink_document_fixtures__', 'docx');
const output = checkFiles.output;

const sourceName = 'docx-36-north-weir-package-ledger.docx';
const revisedName = 'docx-05-tracked-changes-comments.docx';
const fieldName = 'docx-39-west-reach-calibration-release.docx';
const strictName = 'docx-37-canal-service-notice-strict.docx';
const corruptedName = 'docx-103-truncated-package-directory.docx';
const file = name => readFileSync(join(folder, name));
const load = name => open(name, file(name));
const word = session => session.ast().word;
const hash = bytes => createHash('sha256').update(bytes).digest('hex');
const save = (name, session) => {
  const bytes = session.save();
  writeFileSync(join(output, name), bytes);
  return open(name, bytes);
};
const bodyIds = session => word(session).blocks.map(block => block.meta?.nodeId);

test('DOCX-P403 P407 P408 P411 A002 V509 reads exact source identity, format profile, and opaque package structure before and after saving', () => {
  const source = load(sourceName);
  const sameBytes = open(sourceName, file(sourceName));
  assert.equal(source.state().sourceHash, hash(file(sourceName)));
  assert.equal(sameBytes.state().sourceHash, source.state().sourceHash);
  assert.deepEqual(bodyIds(sameBytes), bodyIds(source));
  const paragraphIds = word(source).blocks.filter(block => block.type === 'paragraph').map(block => block.meta.nodeId);
  assert.equal(new Set(paragraphIds).size, paragraphIds.length);
  const table = load('docx-03-repeated-table-headers.docx').ast().word.blocks.find(block => block.type === 'table');
  const rowIds = table.rows.map(row => row.meta.nodeId);
  assert.equal(new Set(rowIds).size, rowIds.length);
  for (const row of table.rows) assert.equal(new Set(row.cells.map(cell => cell.meta.nodeId)).size, row.cells.length);

  const read = (session, request = {}) => readDocxAgentView(session.ast(), { scope: 'package', ...request }).word;
  const versions = [
    { part: 1, edition: 5, published: '2016-12' },
    { part: 2, edition: 5, published: '2021-12' },
    { part: 3, edition: 5, published: '2015-12' },
    { part: 4, edition: 5, published: '2016-12' },
  ];
  assert.deepEqual(read(source, { limit: 1 }).standard, { name: 'ECMA-376', profile: 'transitional', applicableParts: versions });
  assert.deepEqual(read(load(strictName)).standard, { name: 'ECMA-376', profile: 'strict', applicableParts: versions.slice(0, 3) });
  const partPath = source.ast().mainPart.path;
  const opaque = read(source, { id: partPath }).items.find(item => item.name === 'old:record');
  assert.equal(opaque.kind, 'opaque-xml');
  assert.match(source.readPart(partPath).toString().slice(opaque.sourceSpan.start, opaque.sourceSpan.end), /<old:detail sequence="2">Serial proof 489-C<\/old:detail>/u);
  const sourceTree = opaque.path.reduce((node, index) => node.children[index], source.ast().mainPart.tree);
  assert.equal(sourceTree.name.namespaceUri, opaque.namespace);
  assert.equal(sourceTree.children[0].name.qualifiedName, 'old:detail');
  const deferred = load('docx-23-valve-marker-pictures.docx');
  assert.equal(read(deferred).items.find(part => part.path === 'word/media/image1.png').representation, 'deferred-resource');
  assert.equal(deferred.ast().xmlParts.some(part => part.path === 'word/media/image1.png'), false);
  assert.equal(read(deferred).items.find(part => part.path === 'word/document.xml').representation, 'xml-ast');
  assert.deepEqual(deferred.readPreviewResource('word/media/image1.png').bytes, deferred.readPart('word/media/image1.png'));
  assert.equal(read(source).items.find(part => part.path === 'ledger/scan-index.bin').representation, 'opaque-part');

  source.apply({ kind: 'word.insertParagraph', text: 'Audit annotation for the archived gate register.' });
  const reopened = save('docx-36-native-opaque-fidelity.docx', source);
  assert.equal(hash(reopened.readPart('ledger/scan-index.bin')), hash(sameBytes.readPart('ledger/scan-index.bin')));
  const after = read(reopened, { id: partPath }).items.find(item => item.name === opaque.name);
  assert.equal(after.namespace, opaque.namespace);
  assert.match(reopened.readPart(partPath).toString().slice(after.sourceSpan.start, after.sourceSpan.end), /Serial proof 489-C/u);
  assert.deepEqual(bodyIds(reopened).slice(0, bodyIds(sameBytes).length), bodyIds(sameBytes));
});

test('DOCX-P406 reports the exact byte offset at the missing ZIP trailer in a truncated test1 package', () => {
  const valid = file(sourceName);
  const bad = file(corruptedName);
  assert.deepEqual(bad, valid.subarray(0, -8));
  assert.throws(() => open(corruptedName, bad), {
    code: 'ooxml-zip-central-directory', offset: bad.length, message: 'Invalid OOXML ZIP central directory at byte ' + bad.length,
  });
});

test('DOCX-P226 P227 E515 preserves insertions, deletions, a comment and a bookmark through native range splitting and reopening', () => {
  const session = load(revisedName);
  const baseline = word(session);
  const inserts = baseline.revisions.filter(value => value.type === 'insert');
  const deletions = baseline.revisions.filter(value => value.type === 'delete');
  assert.ok(inserts.some(value => value.text.includes('复核通过')));
  assert.ok(deletions.some(value => value.text.includes('未复核')));
  const note = baseline.comments[0];
  const paragraphId = note.startParagraphId;
  const next = 'word:para:050000CC';
  const originalText = baseline.blocks.find(block => block.id === paragraphId).text;
  if (baseline.trackChanges) session.apply({kind: 'word.setTrackChanges', enabled: false});
  session.apply({ kind: 'word.insertBookmark', name: 'HandoverRange', startParagraphId: paragraphId,
    endParagraphId: paragraphId, startOffset: 5, endOffset: 14 });
  const anchor = word(session).bookmarks.find(value => value.name === 'HandoverRange');
  const unchangedComments = session.readPart('word/comments.xml');
  const before = session.ast();
  const offset = 9;
  const changed = session.apply({ kind: 'word.splitAtSelection', paragraphId, startOffset: offset, endOffset: offset, newParagraphId: next });
  assert.deepEqual(changed.changedParts, ['word/document.xml']);
  assert.notEqual(session.ast(), before);
  function assertSplit(current) {
    const after = word(current);
    assert.equal(after.blocks.find(block => block.id === paragraphId).text, originalText.slice(0, offset));
    assert.equal(after.blocks.find(block => block.id === next).text, originalText.slice(offset));
    const comment = after.comments.find(value => value.id === note.id);
    const bookmark = after.bookmarks.find(value => value.id === anchor.id);
    assert.deepEqual([comment.startParagraphId, comment.startOffset, comment.endParagraphId, comment.endOffset,
      comment.referenceParagraphId, comment.referenceOffset], [paragraphId, note.startOffset, next, note.endOffset - offset, next, note.referenceOffset - offset]);
    assert.deepEqual([bookmark.startParagraphId, bookmark.startOffset, bookmark.endParagraphId, bookmark.endOffset],
      [paragraphId, anchor.startOffset, next, anchor.endOffset - offset]);
    assert.deepEqual(after.revisions.filter(value => value.type === 'insert'), inserts);
    assert.deepEqual(after.revisions.filter(value => value.type === 'delete'), deletions);
    assert.deepEqual(current.readPart('word/comments.xml'), unchangedComments);
  }
  assertSplit(session);
  assert.equal(session.undo(), true);
  assert.strictEqual(session.ast(), before);
  assert.equal(session.redo(), true);
  assertSplit(save('docx-05-cross-paragraph-annotations.docx', session));
  assert.equal(session.undo(), true);
  assert.strictEqual(session.ast(), before);
  session.apply({ kind: 'word.splitAtSelection', paragraphId, startOffset: 5, endOffset: 12, newParagraphId: next });
  const replacement = save('docx-05-selected-cross-paragraph-annotations.docx', session);
  const collapsedComment = word(replacement).comments.find(value => value.id === note.id);
  const widerBookmark = word(replacement).bookmarks.find(value => value.id === anchor.id);
  assert.deepEqual([collapsedComment.startParagraphId, collapsedComment.startOffset, collapsedComment.endParagraphId,
    collapsedComment.endOffset, collapsedComment.referenceParagraphId], [paragraphId, 5, paragraphId, 5, paragraphId]);
  assert.deepEqual([widerBookmark.startParagraphId, widerBookmark.startOffset, widerBookmark.endParagraphId, widerBookmark.endOffset],
    [paragraphId, 5, next, 2]);
});

test('DOCX-A025 E520 edits a nested instruction and reopens the same field boundaries and displayed cache', () => {
  const session = load(fieldName);
  const original = word(session).fields.find(field => field.instructionSegments?.some(segment => typeof segment !== 'string'));
  const child = word(session).fields.find(field => field.id === original.nestedFieldIds[0]);
  assert.equal(child.instruction, 'PAGE');
  const fieldRead = session => readDocxAgentView(session.ast(), { scope: 'fields', id: original.id }).word;
  const before = fieldRead(session);
  assert.equal(before.field.result, 'Release recorded');
  assert.deepEqual(before.syntax.items.map(item => item.kind), ['text', 'field', 'text']);
  assert.deepEqual(before.syntax.boundaries.map(item => item.kind), ['begin', 'separate', 'end']);
  const receipt = session.apply({ kind: 'word.updateField', fieldId: child.id, instruction: 'NUMPAGES' });
  assert.deepEqual(receipt.changedParts, ['word/document.xml']);
  for (const current of [session, save('docx-39-nested-field-code-edited.docx', session)]) {
    const after = fieldRead(current);
    assert.deepEqual(after.syntax, before.syntax);
    assert.equal(after.field.result, before.field.result);
    assert.match(after.field.code, /\{ NUMPAGES \}/u);
    const updated = word(current).fields.find(field => field.id === child.id);
    assert.equal(updated.instruction, 'NUMPAGES');
    assert.equal(updated.result, child.result);
    assert.deepEqual(updated.boundaries.map(item => item.kind), child.boundaries.map(item => item.kind));
  }
});

test('DOCX-A018 A022 V511 keeps explicit style and numbering references apart from inherited and displayed values', () => {
  const styled = load('docx-18-named-style-inheritance.docx');
  const byPrefix = (session, prefix) => word(session).blocks.find(block => block.text?.startsWith(prefix));
  const local = byPrefix(styled, 'Transfer entry');
  const inherited = byPrefix(styled, 'Sibling transfer entry');
  const unrelated = byPrefix(styled, 'Unstyled dispatch');
  const definition = session => word(session).styleSheet.styles.find(style => style.id === 'TransferNote');
  assert.equal(definition(styled).basedOn, 'MeasurementBase');
  assert.equal(local.directParagraphFormat.spaceAfter, 5);
  assert.equal(inherited.directParagraphFormat.spaceAfter, undefined);
  assert.equal(inherited.paragraphFormat.spaceAfter, 18);
  styled.apply({ kind: 'word.updateStyle', styleId: 'TransferNote', paragraphFormat: { spaceAfter: 24 } });
  for (const current of [styled, save('docx-18-inheritance-and-direct-values.docx', styled)]) {
    const override = byPrefix(current, 'Transfer entry');
    const computed = byPrefix(current, 'Sibling transfer entry');
    assert.deepEqual(override.directParagraphFormat, local.directParagraphFormat);
    assert.equal(override.paragraphFormat.spaceAfter, 5);
    assert.equal(computed.directParagraphFormat.styleId, 'TransferNote');
    assert.equal(computed.directParagraphFormat.spaceAfter, undefined);
    assert.equal(definition(current).paragraphFormat.spaceAfter, 24);
    assert.equal(computed.paragraphFormat.spaceAfter, 24);
    assert.deepEqual(byPrefix(current, 'Unstyled dispatch').paragraphFormat, unrelated.paragraphFormat);
  }
  const numbered = load('docx-19-operating-procedures-numbering.docx');
  const numberPart = numbered.readPart('word/numbering.xml');
  numbered.apply({ kind: 'word.insertParagraph', text: 'Retain the original references to list definitions.' });
  const reopened = save('docx-19-retained-list-reference.docx', numbered);
  for (const current of [numbered, reopened]) {
    const item = byPrefix(current, 'Verify the isolation');
    const instance = word(current).numbering.instances.find(value => value.id === item.directParagraphFormat.numberingId);
    assert.deepEqual(item.directParagraphFormat, { numberingId: '201', numberingLevel: 0 });
    assert.equal(instance.abstractId, '91');
    assert.equal(item.paragraphFormat.hangingIndent, 21);
    assert.equal(item.listMarker.text, '1.');
    assert.deepEqual(current.readPart('word/numbering.xml'), numberPart);
  }
});
