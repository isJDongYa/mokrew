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
import { editText, printFieldFixtures, printInstructions } from '../docx-print-field-cases.mjs';

const checkFiles = documentCheck('docx', 'print-field');

const dir = checkFiles.fixtures;
const output = checkFiles.output;
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { inspectWordDocument } = await installed('growth.document.docx/dist/engine/docxRuntime/wordInspection.js');
const { readWordFieldDirective } = await installed('growth.document.docx/dist/engine/docxRuntime/wordFieldDirectives.js');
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
