import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { basename, join, resolve } from 'node:path';
import { test } from 'node:test';
import { unzipSync } from 'fflate';
import { fieldCases, fieldsFixtures } from './docx-field-cases.mjs';
import { createDocxDocumentSession as open } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js';

const source = resolve(process.argv[2] ?? '../../test_echo_code/test1');
const output = process.argv[3] && resolve(process.argv[3]);
const input = join(source, '__echoink_document_fixtures__', 'docx', fieldsFixtures[0]);
const bytes = readFileSync(input);
const path = basename(input);
const now = '2026-12-02T08:14:16Z';

function namedField(session, label, opcode) {
  const word = session.ast().word;
  const paragraph = word.blocks.find(block => block.text?.startsWith(label + ': '));
  const result = word.fields.find(field => field.paragraphId === paragraph?.id && (!opcode || field.instruction.startsWith(opcode)));
  assert.ok(result, label);
  return { field: result, paragraph };
}
function refresh(session, fields) {
  return session.apply({ kind: 'word.refreshFields', now, ...(fields ? { fieldIds: fields } : {}),
    pagination: { count: 3, paragraphs: Object.fromEntries(session.ast().word.blocks.filter(block => block.id)
      .map(block => [block.id, { label: block.text?.startsWith('Reserve record ') ? '7' : '8', section: 2, sectionPages: 2 }])) } });
}
const checked = open(path, bytes);
const changed = refresh(checked);
assert.equal(changed.changed, true);
assert.deepEqual(changed.changedParts, ['word/document.xml']);
assert.ok(checked.undo());
assert.deepEqual(checked.serialize(), bytes);
assert.ok(checked.redo());
assert.equal(checked.state().nativeAst, true);
assert.equal(checked.state().legacyFallbackCount, 0);
const saved = checked.save();
const reopened = open(path, saved);
assert.equal(reopened.state().dirty, false);
assert.deepEqual(readFileSync(input), bytes);
const before = unzipSync(bytes), after = unzipSync(saved);
assert.deepEqual(Object.keys(after).sort(), Object.keys(before).sort());
for (const name of Object.keys(before).filter(name => name !== 'word/document.xml')) assert.deepEqual(after[name], before[name], name);
if (output) {
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, 'field-register-native-saved.docx'), saved);
}

for (const [id, label, opcode, expected] of fieldCases) test('DOCX-' + id + ' ' + opcode + ' stores the evaluated result in the native field and reopens', () => {
  const { field, paragraph } = namedField(reopened, label, opcode);
  assert.equal(field.result, expected);
  assert.equal(field.dirty, undefined);
  const projected = reopened.preview().word.blocks.find(block => block.id === paragraph.id);
  assert.equal(projected.runs.filter(run => run.fieldId === field.id).map(run => run.text).join(''), expected);
  if (opcode === 'AUTHOR') assert.equal(projected.runs.find(run => run.fieldId === field.id).bold, true);
  if (opcode === 'IF') {
    assert.equal(reopened.ast().word.fields.find(item => item.id === field.nestedFieldIds[0]).result, '3');
    assert.doesNotMatch(projected.text, /Conditional: 3/);
  }
  if (opcode === 'SEQ') {
    assert.equal(namedField(reopened, 'Repeated label').field.result, 'IV');
    assert.equal(namedField(reopened, 'Next label').field.result, '5');
  }
  if (opcode === 'SET') assert.equal(namedField(reopened, 'Read remembered state').field.result, 'Inspection clear');
  if (opcode === 'GOTOBUTTON') assert.equal(field.href, '#ReserveRecord');
});

test('DOCX-V045 HYPERLINK keeps its presentation text and projects a usable destination', () => {
  const { field, paragraph } = namedField(reopened, 'Calibration link');
  assert.equal(field.result, 'Calibration reference');
  assert.equal(field.href, 'https://example.org/calibration');
  assert.equal(paragraph.runs.find(run => run.fieldId === field.id).href, field.href);
});
test('DOCX-E201 retarget an existing hyperlink field and round trip the new bookmark', () => {
  const session = open(path, saved);
  const { field } = namedField(session, 'Calibration link');
  const result = session.apply({ kind: 'word.updateField', fieldId: field.id, instruction: 'HYPERLINK \\l "ReserveRecord"' });
  assert.deepEqual(result.changedParts, ['word/document.xml']);
  assert.equal(session.state().legacyFallbackCount, 0);
  const { field: updated } = namedField(open(path, session.save()), 'Calibration link');
  assert.equal(updated.href, '#ReserveRecord');
  assert.equal(updated.result, field.result);
});
test('DOCX-E202 insert a dynamic date, refresh on a different date, and verify its instruction survives', () => {
  const session = open(path, bytes);
  const paragraph = session.ast().word.blocks.find(block => block.text === 'Inspected by ______________________________________');
  session.apply({ kind: 'word.insertField', paragraphId: paragraph.id, offset: paragraph.text.length, representation: 'simple',
    instruction: 'DATE \\@ "M/d/yyyy"', result: '1/1/2026' });
  const inserted = session.ast().word.fields.find(field => field.paragraphId === paragraph.id);
  assert.equal(inserted.result, '1/1/2026');
  refresh(session, [inserted.id]);
  assert.equal(session.state().legacyFallbackCount, 0);
  const result = open(path, session.save()).ast().word.fields.find(field => field.paragraphId === paragraph.id);
  assert.equal(result.result, '12/2/2026');
  assert.match(result.instruction, /^DATE \\@/u);
});
test('DOCX-E216 preserve native field codes beside rendered results in both simple and complex forms', () => {
  for (const label of ['Author', 'Conditional']) {
    const { field, paragraph } = namedField(reopened, label, label === 'Author' ? 'AUTHOR' : 'IF');
    const projected = reopened.preview().word.blocks.find(block => block.id === paragraph.id);
    assert.ok(projected.runs.some(run => run.fieldId === field.id && run.field === field.instruction && run.text === field.result));
    assert.notEqual(field.instruction, field.result);
  }
});
test('DOCX-E217 locking an individual field persists and prevents native refresh and edits', () => {
  const session = open(path, bytes);
  const { field } = namedField(session, 'Author');
  assert.equal(session.apply({ kind: 'word.updateField', fieldId: field.id, locked: true }).changed, true);
  assert.equal(refresh(session, [field.id]).changed, false);
  assert.throws(() => session.apply({ kind: 'word.updateField', fieldId: field.id, result: 'Blocked' }), /Unlock/iu);
  const { field: protectedField } = namedField(open(path, session.save()), 'Author');
  assert.equal(protectedField.locked, true);
  assert.equal(protectedField.result, 'Pending');
});
test('DOCX-E218 refreshing a selected field leaves other selected-document values alone', () => {
  const session = open(path, bytes);
  const { field } = namedField(session, 'Author');
  refresh(session, [field.id]);
  assert.equal(session.state().legacyFallbackCount, 0);
  const loaded = open(path, session.save());
  assert.equal(namedField(loaded, 'Author').field.result, 'Rina Patel');
  assert.equal(namedField(loaded, 'Created').field.result, 'Pending');
  assert.equal(namedField(loaded, 'Locked author').field.result, 'Locked witness');
  assert.equal(namedField(loaded, 'Missing variable').field.result, 'Historic value');
});
