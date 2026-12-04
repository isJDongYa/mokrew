import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { unzipSync } from 'fflate';
import { editText, printFieldFixtures, printInstructions } from './docx-print-field-cases.mjs';

const dir = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/docx');
const output = resolve(process.argv[3] ?? 'dist/test-results/docx-print-fields');
const runtime = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree', 'node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime');
const { createDocxDocumentSession: open } = await import(pathToFileURL(join(runtime, 'session.js')));
const { inspectWordDocument } = await import(pathToFileURL(join(runtime, 'wordInspection.js')));
const { readWordFieldDirective } = await import(pathToFileURL(join(runtime, 'wordFieldDirectives.js')));
const main = 'word/document.xml';
const [name, plain] = printFieldFixtures;

const bytes = readFileSync(join(dir, name));
const original = unzipSync(bytes);

function persistedPrintParagraphs(container) {
  return (Buffer.from(container[main]).toString().match(/<w:p(?: [^>]+)?>[\s\S]*?<\/w:p>/gu) ?? [])
    .filter(block => /Output station|Paper route|Archive control/u.test(block));
}

function parsed(session) {
  return session.ast().word.fields.filter(field => field.directive?.kind === 'print');
}

test('ECMA-376 PRINT fields retain exact native operands, field order, and document-inspection source after AST save and reopen', async () => {
  const session = open(name, bytes);
  const fields = parsed(session);
  assert.equal(fields.length, printInstructions.length);
  for (const expected of printInstructions) {
    const field = fields.find(field => field.directive.rawInstruction === expected.raw);
    assert.ok(field, expected.raw);
    assert.equal(field.code, expected.code);
    assert.equal(field.result, expected.result);
    assert.deepEqual(field.directive.operands, expected.operands);
  }
  const report = inspectWordDocument(session.preview());
  assert.deepEqual(report.printFields.map(({ instruction, rectangles, partPath }) => ({ instruction, rectangles, partPath })),
    printInstructions.map(({ code, raw, operands }) => ({ instruction: code ?? raw, partPath: main,
      rectangles: (operands ?? []).filter(operand => operand.kind === 'postscript').map(operand => operand.rectangle) })));
  assert.ok(!inspectWordDocument(open(plain, readFileSync(join(dir, plain))).preview()).printFields);
  assert.equal(session.apply({ kind: 'word.refreshFields', fieldIds: fields.map(field => field.id) }).changed, false);
  assert.deepEqual(session.serialize(), bytes);
  const edit = session.apply({ kind: 'word.insertParagraph', text: editText });
  assert.ok(edit.changed);
  assert.deepEqual(edit.changedParts, [main]);
  assert.equal(session.state().legacyFallbackCount, 0);
  const saved = session.save();
  const parts = unzipSync(saved);
  assert.deepEqual(persistedPrintParagraphs(parts), persistedPrintParagraphs(original));
  assert.deepEqual(Object.keys(parts).sort(), Object.keys(original).sort());
  for (const path of Object.keys(parts).filter(path => path !== main)) assert.deepEqual(parts[path], original[path], path);
  const reopened = open(name, saved);
  assert.ok(reopened.ast().word.blocks.some(block => block.text === editText));
  assert.deepEqual(parsed(reopened).map(field => field.directive), fields.map(field => field.directive));
  assert.deepEqual(inspectWordDocument(reopened.preview()).printFields, report.printFields);
  assert.deepEqual((await reopened.validateSchema()).issues, []);
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, 'native-' + name), saved);
});

test('PRINT keeps unsupported, incomplete and malformed field source inert', () => {
  for (const raw of [
    'PRINT \\p page',
    'PRINT \\p page \\p cell "(ignored) pop"',
    'PRINT \\p cell "broken ' + '\\'.repeat(2049),
    'PRINT \\q sample',
  ]) assert.deepEqual(readWordFieldDirective(raw), { kind: 'print', rawInstruction: raw });
});
