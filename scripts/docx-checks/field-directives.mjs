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
import { fieldDirectiveFixtures, readoutPositions } from '../docx-field-directives-cases.mjs';

const checkFiles = documentCheck('docx', 'field-directives');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');

const root = checkFiles.root;
const output = checkFiles.output;
const [file] = fieldDirectiveFixtures;
const original = readFileSync(join(root, '__echoink_document_fixtures__', 'docx', file));
const container = unzipSync(original);
function forBlock(session, prefix) {
  const word = session.ast().word;
  const source = word.blocks.find(block => block.text?.startsWith(prefix));
  assert.ok(source, prefix);
  const field = word.fields.find(record => record.paragraphId === source.id);
  assert.ok(field, prefix);
  return { source, field };
}
function persist(session) {
  const saved = session.save();
  const parts = unzipSync(saved);
  assert.deepEqual(Object.keys(container).sort(), Object.keys(parts).sort());
  for (const member of Object.keys(parts).filter(path => path !== 'word/document.xml')) assert.deepEqual(parts[member], container[member], member);
  return { saved, parts, xml: Buffer.from(parts['word/document.xml']).toString() };
}
test('DOCX-V022 reads native relative and absolute horizontal movement and keeps the edited distance on disk', () => {
  const session = open(file, original);
  for (const [prefix, label, axis, amount] of readoutPositions) {
    const { field, source } = forBlock(session, prefix);
    assert.equal(field.directive.kind, 'advance');
    assert.equal(field.directive[axis], amount);
    assert.equal(field.result, '');
    assert.equal(source.text, prefix + label);
  }
  const originalField = forBlock(session, 'Offset right:').field;
  const change = session.apply({ kind: 'word.updateField', fieldId: originalField.id, instruction: 'ADVANCE \\r 27' });
  assert.deepEqual(change.changedParts, ['word/document.xml']);
  const { saved, xml } = persist(session);
  assert.match(xml, /w:instr="ADVANCE \\r 27"/u);
  assert.equal(forBlock(open(file, saved), 'Offset right:').field.directive.horizontal, 27);
  writeFileSync(join(output, 'field-directives-native-saved.docx'), saved);
});
test('DOCX-V068 PRIVATE is reported as a no-result directive and round-trips its opaque native bytes', () => {
  const session = open(file, original);
  const item = forBlock(session, 'Archive copy:').field;
  assert.deepEqual(item.directive, { kind: 'private' });
  assert.equal(item.result, 'private-vendor-cache-42');
  assert.equal(session.apply({ kind: 'word.refreshFields', fieldIds: [item.id] }).changed, false);
  assert.deepEqual(session.serialize(), original);
  const advance = forBlock(session, 'Offset right:').field;
  session.apply({ kind: 'word.updateField', fieldId: advance.id, instruction: 'ADVANCE \\r 27' });
  const { saved } = persist(session);
  const reopened = forBlock(open(file, saved), 'Archive copy:').field;
  assert.equal(reopened.instruction, item.instruction);
  assert.equal(reopened.result, item.result);
  assert.deepEqual(reopened.directive, item.directive);
});

test('PRINT keeps its native directive and cache without interpreting it as regular body text', () => {
  const session = open(file, original);
  const item = forBlock(session, 'Printer set:').field;
  assert.deepEqual(item.directive, { kind: 'print', rawInstruction: 'PRINT \\p para "0 setgray"',
    operands: [{ kind: 'postscript', rectangle: 'para', value: '0 setgray' }] });
  assert.equal(item.instruction, 'PRINT \\p para "0 setgray"');
  assert.equal(item.result, 'printer-cache-artifact-27');
  assert.equal(session.apply({ kind: 'word.refreshFields', fieldIds: [item.id] }).changed, false);
  assert.deepEqual(session.serialize(), original);
});
