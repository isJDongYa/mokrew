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
import { documentCheck } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { strFromU8, unzipSync } from 'fflate';
import { createXlsxDocumentSession } from '../xlsx-session.mjs';

const checkFiles = documentCheck('xlsx', 'rule-identities');

const fixtures = checkFiles.fixtures;
const output = checkFiles.output;
const sheetId = 'workbook:sheet:1';
const filename = 'xlsx-05-formula-references-and-errors.xlsx';
const input = readFileSync(join(fixtures, filename));
const open = (bytes = input, name = filename) => createXlsxDocumentSession(join(fixtures, name), bytes);
const sheet = book => book.ast().worksheets.get(sheetId);
const emit = (name, bytes) => {

  writeFileSync(join(output, name), bytes);
};
const validation = (source, range) => ({ kind: 'sheet.setDataValidation', sheetId, source,
  type: 'list', ranges: [range], formula1: '"Ready,Hold"' });
const format = range => ({ kind: 'sheet.setConditionalFormattingRule', sheetId, type: 'expression',
  ranges: [range], priority: 1, formulas: [range + '>0'] });
const sparkline = destination => ({ kind: 'sheet.insertSparkline', sheetId, source: 'A3:B3', destination, type: 'line' });

for (const [label, add, remove, read] of [
  ['base validation', range => validation('base', range), validationId => ({ kind: 'sheet.deleteDataValidation', sheetId, validationId }),
    (book, range) => sheet(book).dataValidations.find(rule => rule.ranges.includes(range))],
  ['x14 validation', range => validation('x14', range), validationId => ({ kind: 'sheet.deleteDataValidation', sheetId, validationId }),
    (book, range) => sheet(book).dataValidations.find(rule => rule.ranges.includes(range))],
  ['conditional formatting', format, ruleId => ({ kind: 'sheet.deleteConditionalFormattingRule', sheetId, ruleId }),
    (book, range) => sheet(book).conditionalFormattingRules.find(rule => rule.ranges.includes(range))],
  ['sparkline group', sparkline, groupId => ({ kind: 'sheet.deleteSparklineGroup', sheetId, groupId }),
    (book, range) => sheet(book).sparklineGroups.find(group => group.id === sheet(book).sparklines.find(item => item.targetCell === range)?.groupId)],
]) {
  test(label + ' never reuses an identity deleted in a history branch or on a reopened source', async () => {
    const book = open();
    const first = book.apply(add('M3'));
    const old = read(book, 'M3');
    assert.ok(first.replayCommand?.objectSeed);
    assert.equal(book.undo(), true);
    assert.deepEqual(book.serialize(), input);
    assert.equal(book.redo(), true);
    assert.equal(read(book, 'M3').id, old.id);
    book.apply(remove(old.id));
    const abandonedReceipt = book.apply(add('N4'));
    const abandoned = read(book, 'N4');
    assert.ok(abandonedReceipt.replayCommand?.objectSeed);
    assert.notEqual(abandoned.id, old.id);
    assert.equal(book.undo(), true);
    const replacementReceipt = book.apply(add('N4'));
    const replacement = read(book, 'N4');
    assert.notEqual(replacement.id, abandoned.id);
    assert.equal(book.state().canRedo, false);
    const replayed = open();
    replayed.replay(first.replayCommand);
    replayed.replay(remove(old.id));
    replayed.replay(replacementReceipt.replayCommand);
    assert.equal(read(replayed, 'N4').id, replacement.id);
    const bytes = book.save();
    assert.deepEqual(replayed.save(), bytes);
    const reopened = open(bytes);
    for (const stale of [old.id, abandoned.id]) assert.throws(() => reopened.apply(remove(stale)), /was not found/u);
    assert.equal(read(reopened, 'N4').id, replacement.id);
    assert.equal(read(reopened, 'M3'), undefined);
    const part = sheet(reopened).partPath;
    assert.ok(strFromU8(unzipSync(bytes)[part]).includes(replacement.uid));
    if (label === 'base validation' || label === 'conditional formatting') {
      const schema = await reopened.validateSchema({ part });
      assert.equal(schema.checkedParts, 1);
      assert.equal(schema.invalidParts, 0, JSON.stringify(schema.issues));
    }
    emit('xlsx-05-stable-' + label.replaceAll(' ', '-') + '.xlsx', bytes);
  });
}

test('splitting an existing authored rule preserves the original ID and allocates a different ID for the moved segment', () => {
  const name = 'xlsx-93-native-range-rules.xlsx';
  const bytes = readFileSync(join(fixtures, name));
  const book = open(bytes, name);
  const source = sheet(book);
  const base = source.dataValidations.find(rule => rule.source === 'base');
  const x14 = source.dataValidations.find(rule => rule.source === 'x14');
  const conditional = source.conditionalFormattingRules.find(rule => rule.type === 'dataBar');
  const result = book.apply({ kind: 'sheet.moveRange', sourceSheetId: sheetId, destinationSheetId: sheetId,
    destinationCell: 'G4', range: 'A3:C4' });
  assert.ok(result.replayCommand?.objectSeed);
  const after = sheet(book);
  assert.equal(after.conditionalFormattingRules.find(rule => rule.type === 'dataBar').id, conditional.id);
  for (const original of [base, x14]) {
    const rules = after.dataValidations.filter(rule => rule.source === original.source);
    assert.equal(rules.length, 2);
    assert.equal(rules[0].id, original.id);
    assert.notEqual(rules[1].id, original.id);
  }
  const replayed = open(bytes, name);
  replayed.replay(result.replayCommand);
  assert.deepEqual(sheet(replayed).dataValidations, after.dataValidations);
  const saved = book.save();
  assert.deepEqual(sheet(open(saved, name)).dataValidations, after.dataValidations);
  emit('xlsx-93-stable-split-rule-identities.xlsx', saved);
});

for (const [fixture, collection, remove] of [
  ['xlsx-30-validation-release-register.xlsx', 'dataValidations',
    validationId => ({ kind: 'sheet.deleteDataValidation', sheetId, validationId })],
  ['xlsx-31-cold-chain-rule-priorities.xlsx', 'conditionalFormattingRules',
    ruleId => ({ kind: 'sheet.deleteConditionalFormattingRule', sheetId, ruleId })],
  ['regressions/sparkline-identity/xlsx-131-legacy-sparklines-no-uid.xlsx', 'sparklineGroups',
    groupId => ({ kind: 'sheet.deleteSparklineGroup', sheetId, groupId })],
]) {
  test(collection + ' protects imported sibling identities when deleting a preceding legacy node', () => {
    const bytes = readFileSync(join(fixtures, fixture));
    const book = open(bytes, fixture);
    const ids = native => new Set(sheet(native)[collection].map(rule => rule.id));
    const original = sheet(book)[collection];
    assert.ok(original.length > 1);
    const removed = original.find(rule => rule.index === 0 && (rule.formattingIndex ?? 0) === 0);
    assert.ok(removed);
    const expected = ids(book);
    expected.delete(removed.id);
    book.apply(remove(removed.id));
    assert.deepEqual(ids(book), expected);
    assert.equal(book.undo(), true);
    assert.deepEqual(book.serialize(), bytes);
    assert.equal(book.redo(), true);
    const reopened = open(book.save(), fixture);
    assert.deepEqual(ids(reopened), expected);
    assert.throws(() => reopened.apply(remove(removed.id)), /was not found/u);
    assert.deepEqual(ids(reopened), expected);
  });
}
