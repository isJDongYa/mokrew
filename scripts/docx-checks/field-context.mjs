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
import { contextExpected, expectedFileSizeFields, fieldContextFixtures } from '../docx-field-context-cases.mjs';

const checkFiles = documentCheck('docx', 'field-context');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');

const root = checkFiles.root;
const output = checkFiles.output;
const [file] = fieldContextFixtures;
const input = readFileSync(join(root, '__echoink_document_fixtures__', 'docx', file));

function entry(session, label) {
  const word = session.ast().word;
  const block = word.blocks.find(block => block.text?.startsWith(label + ': '));
  assert.ok(block, label);
  const field = word.fields.find(field => field.paragraphId === block.id);
  assert.ok(field, label);
  const run = block.runs.find(run => run.fieldId === field.id);
  return { field, run, block };
}
function checkEntries(session, cases) {
  for (const [label, expected] of Object.entries(cases)) {
    const { field, run } = entry(session, label);
    assert.equal(field.result, expected, label);
    assert.equal(run.text, expected, label);
    assert.equal(field.dirty, undefined, label);
  }
}

test('DOCX-V038 calculates real on-disk DOCX size in bytes, rounded KiB, and rounded MiB', () => {
  const session = open(file, input);
  session.apply({ kind: 'word.refreshFields', sourceByteLength: 123 });
  checkEntries(session, expectedFileSizeFields(input.length));
  const first = session.serialize();
  session.acceptSaved(session.outputReceipt(first));
  session.apply({ kind: 'word.refreshFields' });
  const second = session.save();
  const reopened = open(file, second);
  checkEntries(reopened, expectedFileSizeFields(first.length));
});

test('DOCX-V053 calculates explicit, named, multilevel, and inherited numbering fields natively', () => {
  const session = open(file, input);
  assert.equal(session.ast().word.numbering.abstracts.find(definition => definition.id === '90').name, 'InspectionSteps');
  const change = session.apply({ kind: 'word.refreshFields' });
  assert.deepEqual(change.changedParts, ['word/document.xml']);
  const saved = session.save();
  const reopened = open(file, saved);
  checkEntries(reopened, contextExpected);
  assert.equal(entry(reopened, 'Paragraph numbering supplies the following field').block.listMarker.text, '[7]');
  const before = unzipSync(input), after = unzipSync(saved);
  assert.deepEqual(Object.keys(after).sort(), Object.keys(before).sort());
  for (const part of Object.keys(before).filter(p => p !== 'word/document.xml')) assert.deepEqual(after[part], before[part], part);
  writeFileSync(join(output, 'field-context-native-saved.docx'), saved);
});

test('DOCX-V054 writes the MACROBUTTON display text as its result and retains the authored target', () => {
  const session = open(file, input);
  const { field } = entry(session, 'Legacy control label');
  session.apply({ kind: 'word.refreshFields', fieldIds: [field.id] });
  const reopened = open(file, session.save());
  checkEntries(reopened, { 'Legacy control label': 'Print signed handover' });
  assert.equal(entry(reopened, 'Legacy control label').field.instruction, field.instruction);
});

test('the field formatter uses authored run language and preserves it through an update', () => {
  const session = open(file, input);
  const { field } = entry(session, 'Creation date in German');
  session.apply({ kind: 'word.refreshFields', fieldIds: [field.id] });
  const result = open(file, session.save());
  assert.equal(entry(result, 'Creation date in German').run.language, 'de-DE');
  checkEntries(result, { 'Creation date in German': '2. März 2026' });
});
