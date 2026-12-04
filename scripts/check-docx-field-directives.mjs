import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { unzipSync } from 'fflate';
import { fieldDirectiveFixtures, readoutPositions } from './docx-field-directives-cases.mjs';
import { createDocxDocumentSession as open } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js';

const root = resolve(process.argv[2] ?? '../../test_echo_code/test1');
const output = process.argv[3] && resolve(process.argv[3]);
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
  assert.equal(session.state().legacyFallbackCount, 0);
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
  if (output) {
    mkdirSync(output, { recursive: true });
    writeFileSync(join(output, 'field-directives-native-saved.docx'), saved);
  }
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
