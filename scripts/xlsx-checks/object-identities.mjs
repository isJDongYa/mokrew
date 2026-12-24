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
import { unsafeSaveFixtures } from '../xlsx-differential.mjs';
import { documentCheck } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate';
import { categorySource, chartAuthoringFixture, valueSource } from '../check-xlsx-chart-authoring.mjs';
import { createXlsxDocumentSession } from '../xlsx-session.mjs';

const checkFiles = documentCheck('xlsx', 'object-identities');

const fixtures = checkFiles.fixtures;
const output = checkFiles.output;
const sheetId = 'workbook:sheet:1';
const worksheet = book => book.ast().worksheets.get(sheetId);
const name = 'Recreated item';
const path = fixture => join(fixtures, fixture);
const open = (fixture, bytes = readFileSync(path(fixture))) => createXlsxDocumentSession(path(fixture), bytes);
const addChart = {
  kind: 'sheet.addChart', sheetId, name, title: name, chartType: 'bar',
  categoriesFormula: categorySource('Column case'), valuesFormula: valueSource('Column case'),
  seriesName: 'Observed shipments', anchor: { kind: 'oneCell', from: { row: 14, column: 5 }, width: 300, height: 180 },
};
const removeDrawing = drawingId => ({ kind: 'sheet.deleteDrawing', sheetId, drawingId });
const artifact = (filename, bytes) => {

  writeFileSync(join(output, filename), bytes);
};

test('the saved test1 legacy chart ID cannot delete a replacement at the same OPC coordinates', async () => {
  const fixture = 'regressions/drawing-identity/xlsx-74-reused-chart-identity.xlsx';
  const book = open(fixture);
  const legacy = worksheet(book).drawings.find(item => item.name === 'Replacement chart');
  assert.match(legacy.id, /drawing1.xml:2$/u);
  book.apply(removeDrawing(legacy.id));
  book.apply(addChart);
  const replacement = worksheet(book).drawings.find(item => item.name === name);
  assert.equal(replacement.numericId, legacy.numericId);
  assert.equal(replacement.chartPartPath, legacy.chartPartPath);
  assert.notEqual(replacement.id, legacy.id);
  const saved = book.save();
  const reopened = open(fixture, saved);
  assert.throws(() => reopened.apply(removeDrawing(legacy.id)), /drawing was not found/u);
  assert.equal(worksheet(reopened).drawings.find(item => item.name === name).id, replacement.id);
  const schema = await reopened.validateSchema({ part: replacement.drawingPartPath });
  assert.equal(schema.checkedParts, 1);
  assert.equal(schema.invalidParts, 0, JSON.stringify(schema.issues));
  artifact('xlsx-74-legacy-drawing-identity-repaired.xlsx', saved);
});

test('one native batch allocates separate chart identities that replay exactly', () => {
  const workbook = open(chartAuthoringFixture);
  const addSecond = { ...addChart, anchor: { ...addChart.anchor, from: { row: 20, column: 5 } } };
  const result = workbook.apply({ kind: 'document.batch', commands: [addChart, addSecond] });
  const ids = book => worksheet(book).drawings.filter(item => item.name === name).map(item => item.id);
  const expected = ids(workbook);
  assert.equal(new Set(expected).size, 2);
  const replayed = open(chartAuthoringFixture);
  replayed.replay(result.replayCommand);
  assert.deepEqual(ids(replayed), expected);
  assert.deepEqual(ids(open(chartAuthoringFixture, replayed.save())), expected);
});

const lifecycles = [
  {
    kind: 'drawing', fixture: chartAuthoringFixture, create: addChart,
    find: book => worksheet(book).drawings.find(item => item.name === name),
    remove: removeDrawing,
    location: item => item.chartPartPath,
  },
  {
    kind: 'table', fixture: 'xlsx-85-native-sheet-operations.xlsx',
    create: { kind: 'sheet.addTable', sheetId, name: 'RecreatedTable', range: 'M3:N6', columns: ['Input', 'Output'] },
    find: book => worksheet(book).tables.find(item => item.name === 'RecreatedTable'),
    remove: tableId => ({ kind: 'sheet.deleteTable', sheetId, tableId }),
    location: item => item.partPath,
  },
  {
    kind: 'strict shape', fixture: 'xlsx-36-strict-gate-ledger.xlsx',
    create: { kind: 'sheet.addShape', sheetId, name, geometry: 'ellipse', text: 'Strict shape',
      anchor: { kind: 'oneCell', from: { row: 11, column: 4 }, width: 180, height: 120 } },
    find: book => worksheet(book).drawings.find(item => item.name === name),
    remove: removeDrawing,
    location: item => item.drawingPartPath,
  },
  {
    kind: 'threaded comment', fixture: 'xlsx-56-notes-and-threaded-review.xlsx',
    create: { kind: 'sheet.addThreadedComment', sheetId, cell: 'C6', text: 'Same message',
      createdAt: '2026-12-02T12:15:00.000Z', author: { displayName: 'Local Reviewer', userId: 'local.reviewer', providerId: 'None' } },
    find: book => worksheet(book).reviewConversations.find(item => item.reference === 'C6')?.messages[0],
    remove: commentId => ({ kind: 'sheet.deleteThreadedComment', sheetId, commentId }),
    location: item => item.partPath,
  },
  {
    kind: 'legacy note', fixture: 'xlsx-56-notes-and-threaded-review.xlsx',
    create: { kind: 'sheet.setComment', sheetId, cell: 'C6', author: 'Local Reviewer', text: { kind: 'plain', text: 'Same message' } },
    find: book => worksheet(book).comments.find(item => item.reference === 'C6'),
    remove: noteId => ({ kind: 'sheet.deleteComment', sheetId, cell: 'C6', noteId }),
    location: item => item.reference,
  },
];

for (const { kind, fixture, create, find, remove, location } of lifecycles) {
  test(kind + ' identity follows the entity through delete, undo, new branch, replay and XLSX save', async t => {
    let original = readFileSync(path(fixture));
    if (kind === 'strict shape') {
      const part = 'xl/worksheets/_rels/sheet1.xml.rels';
      const malformed = open(fixture, original);
      try {
        unsafeSaveFixtures.add(malformed);
        malformed.apply(create);
        assert.throws(() => malformed.save(), error => {
          assert.equal(error.code, 'XLSX_UNSAFE_SAVE');
          assert.deepEqual(error.issues, [{
            code: 'invalid-relationship', object: part + '#rSurveyUriDiagnostic', effect: 'blocked',
          }]);
          return true;
        });
        assert.equal(malformed.undo(), true);
        assert.deepEqual(malformed.serialize(), original);
      } finally { malformed.close(); }
      // Only repair the diagnostic URI on an in-memory copy. Keep the strict
      // namespaces and the remaining relationships for the lifecycle test.
      const parts = unzipSync(original);
      const xml = strFromU8(parts[part]);
      assert.match(xml, /example\.invalid\/gauges\/%ZZ/u);
      parts[part] = strToU8(xml.replace('gauges/%ZZ', 'gauges/%25ZZ'));
      original = Buffer.from(zipSync(parts));
    }
    const book = open(fixture, original);
    t.after(() => book.close());
    const first = book.apply(create);
    const old = find(book);
    assert.ok(first.replayCommand?.objectSeed);
    assert.equal(book.undo(), true);
    assert.deepEqual(book.serialize(), original);
    assert.equal(book.redo(), true);
    assert.equal(find(book).id, old.id);
    const retire = remove(old.id);
    book.apply(retire);
    assert.equal(find(book), undefined);
    book.apply(create);
    const abandoned = find(book);
    assert.notEqual(abandoned.id, old.id);
    assert.equal(location(abandoned), location(old));
    assert.throws(() => book.apply(retire), /was not found/u);
    assert.equal(book.undo(), true);
    assert.equal(book.redo(), true);
    assert.equal(find(book).id, abandoned.id);
    assert.equal(book.undo(), true);
    const branch = book.apply(create);
    const replacement = find(book);
    assert.notEqual(replacement.id, old.id);
    assert.notEqual(replacement.id, abandoned.id);
    assert.equal(book.state().canRedo, false);
    assert.ok(branch.replayCommand?.objectSeed);

    const replayed = open(fixture, original);
    t.after(() => replayed.close());
    replayed.replay(first.replayCommand);
    assert.equal(find(replayed).id, old.id);
    replayed.replay(retire);
    replayed.replay(branch.replayCommand);
    assert.equal(find(replayed).id, replacement.id);
    const bytes = book.save();
    assert.deepEqual(replayed.save(), bytes);
    const reopened = open(fixture, bytes);
    t.after(() => reopened.close());
    for (const stale of [old, abandoned]) {
      assert.throws(() => reopened.apply(remove(stale.id)), /was not found/u);
    }
    assert.equal(find(reopened).id, replacement.id);
    if (kind === 'table' || kind === 'strict shape') {
      const schema = await reopened.validateSchema({ part: location(replacement) });
      assert.equal(schema.checkedParts, 1);
      assert.equal(schema.invalidParts, 0, JSON.stringify(schema.issues));
    }
    artifact(fixture.replace(/\.xlsx$/u, '-retired-' + kind.replaceAll(' ', '-') + '-identity.xlsx'), bytes);
  });
}
