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
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import test from 'node:test';
import { comparePage } from './support/compare-render.mjs';
import { intakeForm } from './support/intake-form.mjs';
import { compile, engine, fixtures, out, parse, read, sample, save, sha } from './support/runtime.mjs';

const { createPdf2DocumentSession: open } = await engine('editing/pdfDocumentSession');
const source = 'comparison-89-native-form-source.pdf', destination = 'pdf-89-native-form-destination.pdf';
const imported = 'Intake (3).Code', reset = 'ClearCode (2)';
const fields = ast => read(ast, { scope: 'fields' }).items;
const control = ast => fields(ast).find(item => item.name === reset).widgets[0];

function edit(path, name, command) {
  const input = readFileSync(path), doc = open(path, input);
  const output = join(out, name + '.pdf');
  try {
    const before = doc.ast();
    assert.deepEqual(Buffer.from(doc.serialize()), input);
    assert.equal(doc.apply(command(before)).changed, true);
    const after = doc.ast(), saved = Buffer.from(doc.serialize());
    assert.notEqual(after, before);
    assert.deepEqual(saved, compile(after));
    assert.equal(doc.undo(), true);
    assert.equal(doc.ast(), before);
    assert.deepEqual(Buffer.from(doc.serialize()), input);
    assert.equal(doc.redo(), true);
    assert.equal(doc.ast(), after);
    assert.deepEqual(Buffer.from(doc.serialize()), saved);
    writeFileSync(output, saved);
    assert.deepEqual(readFileSync(path), input);
  } finally { doc.close() }
  return output;
}

async function images(path, label, page = 1) {
  const { rendered } = await comparePage(path, parse(readFileSync(path)), label, undefined, page);
  const n = String(page);
  const small = execFileSync(process.env.MOKREW_TEST_PDFTOPPM ?? 'pdftoppm',
    ['-r', '36', '-f', n, '-l', n, '-singlefile', '-png', path], { timeout: 15000 });
  writeFileSync(join(out, label + '-36.png'), small);
  return { ...rendered, small: sha(small) };
}

function inspect(path, value) {
  const bytes = readFileSync(path), ast = parse(bytes), { model } = ast;
  assert.deepEqual(compile(ast), bytes);
  assert.deepEqual(model.objectReferences.unresolved, []);
  assert.equal(ast.pages.length, 2);
  const form = model.resolve(model.catalog.entries.AcroForm).entries;
  assert.equal(form.Fields.length, 5);
  const items = fields(ast);
  const text = items.filter(field => field.type === 'Tx');
  const rows = text.map(({ name, value, widgets }) => [name, value, widgets[0].pageNumber]);
  assert.deepEqual(rows, [['Intake.Code', 'ORIGINAL-CODE', 1], ['Intake (2).Code', 'RESERVED-CODE', 1], [imported, value, 2]]);
  assert.deepEqual(items.find(item => item.name === 'ClearCode').widgets[0].action.fieldNames, ['Intake.Code']);
  assert.deepEqual(control(ast).action.fieldNames, [imported]);
  const font = model.resolve(model.resolve(form.DR).entries.Font).entries;
  assert.deepEqual(Object.keys(font), ['F1', 'F1_2']);
  const names = Object.values(font).map(ref => model.resolve(ref).entries.BaseFont.value);
  assert.deepEqual(names, ['Helvetica', 'Courier']);
  assert.match(text[2].defaultAppearance, /\/F1_2 14 Tf/u);
  assert.equal(text[2].quadding, 1);
  assert.deepEqual(form.CO.map(ref => model.resolve(ref).entries.V), rows.map(row => row[1]));
  return { sha: sha(bytes), rows, names, target: control(ast).action.fieldNames };
}

test('Two colliding intake forms keep independent field groups, reset actions and fonts after import', async () => {
  const original = sample(destination), input = sample(source);
  for (const [role, file, bytes] of [['source', source, input], ['destination', destination, original]]) {
    const generated = intakeForm(role);
    assert.deepEqual(generated, bytes);
    writeFileSync(join(out, file), generated);
  }
  const target = join(fixtures, destination), donor = join(fixtures, source);
  const first = await images(target, 'original'), second = await images(donor, 'donor');
  const merged = edit(target, 'merged', () => ({ operation: 'importPages', dataBase64: input.toString('base64') }));
  const value = 'NEW-IMPORTED-VALUE';
  const modified = edit(merged, 'filled', () => ({ operation: 'setFormFieldValue', fieldName: imported, value }));
  const cleared = edit(modified, 'reset', ast => ({
    operation: 'executeFormAction', fieldName: reset, widgetId: control(ast).id,
  }));
  const stages = [];
  let previous = second;
  for (const [label, path, expected] of [['merged', merged, 'IMPORT-CODE'], ['filled', modified, value], ['reset', cleared, 'IMPORT-DEFAULT']]) {
    const state = inspect(path, expected);
    const left = await images(path, label + '-original', 1), right = await images(path, label + '-imported', 2);
    assert.deepEqual(left, first);
    if (label === 'merged') assert.deepEqual(right, second);
    else for (const key of Object.keys(previous)) assert.notEqual(right[key], previous[key]);
    previous = right;
    stages.push({ label, ...state, left, right });
  }
  assert.deepEqual(readFileSync(target), original);
  assert.deepEqual(readFileSync(donor), input);
  save('intake', { first, second, stages });
});
