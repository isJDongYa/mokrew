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
import { clearance, currentConditions, externalContents, linkedFieldFixtures } from '../docx-linked-field-cases.mjs';

const checkFiles = documentCheck('docx', 'linked-fields');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');

const input = checkFiles.root;
const output = checkFiles.output;
const directory = join(input, '__echoink_document_fixtures__', 'docx');
const [master, appendix, picture, notes] = linkedFieldFixtures;
const bytes = name => readFileSync(join(directory, name));
const original = bytes(master);
const sample = () => open(master, original, {clock:{now:()=>new Date('2026-02-03T04:05:06Z')}});
const selectedField = (session, command, source) => session.ast().word.fields.find(field => field.instruction.startsWith(command + ' ') && field.linked?.name === source);
const command = (session, opcode, source) => ({
  kind: 'word.refreshLinkedField', fieldId: selectedField(session, opcode, source).id,
  sourceName: source, base64: bytes(source).toString('base64'),
});
const savedTest = (session, name) => {
  const saved = session.save();
  writeFileSync(join(output, name), saved);
  return open(master, saved);
};

test('DOCX-V047 writes a native field picture cache and normal DrawingML relationship while retaining its linked instruction', async () => {
  const session = sample();
  const pictureCommand = command(session, 'INCLUDEPICTURE', picture);
  assert.throws(() => session.apply({ ...pictureCommand, sourceName: 'elsewhere.png' }), /named in the DOCX/u);
  assert.throws(() => session.apply({ ...pictureCommand, base64: Buffer.from('not a picture').toString('base64') }), /valid PNG/u);
  assert.deepEqual(session.serialize(), original);
  session.apply(pictureCommand);
  session.apply(pictureCommand);
  const reopened = savedTest(session, 'docx-72-linked-picture-native.docx');
  const field = selectedField(reopened, 'INCLUDEPICTURE', picture);
  const paragraph = reopened.ast().word.blocks.find(block => block.id === field.paragraphId);
  const image = paragraph.runs[0].image;
  assert.equal(image.width, 320);
  assert.ok(Math.abs(image.height - 320 * 270 / 510) < 0.001);
  assert.deepEqual(reopened.readPart(image.resourceId), bytes(picture));
  assert.equal(Object.keys(unzipSync(reopened.serialize())).filter(part => part.startsWith('word/media/')).length, 1);
  assert.equal((await reopened.validateSchema()).issueCount, 0);
  assert.match(reopened.readPart('word/document.xml').toString(), /<w:fldSimple w:instr="INCLUDEPICTURE[^>]+><w:r><w:drawing/u);
});

test('DOCX-V048 refreshes a bookmarked Word excerpt and local line-broken text as editable native cached runs', async () => {
  const session = sample();
  session.apply(command(session, 'INCLUDETEXT', appendix));
  session.apply(command(session, 'INCLUDETEXT', notes));
  const reopened = savedTest(session, 'docx-72-linked-text-native.docx');
  const field = selectedField(reopened, 'INCLUDETEXT', appendix);
  assert.equal(field.result, clearance);
  assert.equal(field.instruction, 'INCLUDETEXT "' + appendix + '" ClearanceExtract \\!');
  const paragraph = reopened.ast().word.blocks.find(block => block.id === field.paragraphId);
  assert.equal(paragraph.runs.find(run => run.text === 'South gangway').bold, true);
  assert.equal(paragraph.runs.find(run => run.text === ' opens at 07:15.').italic, true);
  assert.equal(selectedField(reopened, 'INCLUDETEXT', notes).result.trim(), currentConditions);
  assert.doesNotMatch(paragraph.text, /outside the cleared section/u);
  assert.equal((await reopened.validateSchema()).issueCount, 0);
});

test('DOCX-V052 refreshes a Word.Document.12 text-only LINK cache, keeping both source and bookmark', async () => {
  const session = sample();
  session.apply(command(session, 'LINK', appendix));
  const reopened = savedTest(session, 'docx-72-word-link-native.docx');
  const linked = selectedField(reopened, 'LINK', appendix);
  assert.equal(linked.result, clearance);
  assert.equal(linked.instruction, 'LINK Word.Document.12 "' + appendix + '" ClearanceExtract \\t');
  const paragraph = reopened.ast().word.blocks.find(block => block.id === linked.paragraphId);
  assert.ok(paragraph.runs.every(run => !run.bold && !run.italic));
  assert.equal((await reopened.validateSchema()).issueCount, 0);
});

test('DOCX-V070 brings headings and reference document page starts into the native TOC while the RD field remains hidden', async () => {
  const session = sample();
  const [table] = session.ast().word.contentsTables;
  const source = command(session, 'RD', appendix);
  const referenced = session.previewReferencedWord(source).word;
  const sourceHeadings = referenced.blocks.filter(block => block.outlineLevel >= 0);
  assert.equal(referenced.pageLayout.pageNumberStart, 41);
  assert.deepEqual(sourceHeadings.map(block => block.text), externalContents.map(text => text.split('\t')[0]));
  const localHeadings = session.ast().word.blocks.filter(block => block.outlineLevel >= 0);
  const labelsFor = (blocks, labels) => ({
    paragraphs: Object.fromEntries(blocks.map((block, index) => [block.id, { label: labels[index] }])),
  });
  const masterPagination = labelsFor(localHeadings, ['1', '1']);
  assert.throws(() => session.apply({ kind: 'word.updateHeadingContents', scope: 'all', tableId: table.id, pagination: masterPagination }), /Select the linked/u);
  session.apply({ ...source, kind: 'word.refreshReferencedContents', tableId: table.id, pagination: masterPagination,
    referencePagination: labelsFor(sourceHeadings, ['41', '42']) });
  const reopened = savedTest(session, 'docx-72-referenced-contents-native.docx');
  const content = reopened.ast().word.blocks.map(item => item.text);
  for (const row of externalContents) assert.ok(content.includes(row), row);
  assert.ok(content.includes('Route diagram\t1'));
  assert.equal(selectedField(reopened, 'RD', appendix).result, '');
  assert.match(reopened.readPart('word/document.xml').toString(), /w:instr="RD [^>]+><w:r><w:rPr><w:vanish/u);
  assert.equal((await reopened.validateSchema()).issueCount, 0);
});
