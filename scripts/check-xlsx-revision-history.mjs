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
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { unzipSync, zipSync } from 'fflate';

export const xlsxRevisionHistoryFixture = 'xlsx-55-shared-workbook-revision-history.xlsx';
const direct = process.argv[1] && import.meta.url === pathToFileURL(resolve(process.argv[1])).href;
if (direct) await verify();

async function verify() {
  const fixtureDir = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
  const outputDir = resolve(process.argv[3] ?? 'dist/test-results/xlsx-revision-history');
  const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
  const sourcePath = join(fixtureDir, xlsxRevisionHistoryFixture);
  const bytes = readFileSync(sourcePath);
  const engine = join(tree, 'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
  const { createXlsxDocumentSession: open } = await import(pathToFileURL(engine));
  const source = open(sourcePath, bytes);
  const revenue = source.ast().workbook.sheets.find(sheet => sheet.name === 'Revenue').id;
  const inventory = source.ast().workbook.sheets.find(sheet => sheet.name === 'Inventory').id;
  const before = source.ast().workbook.revisionHistory;
  const view = (session, fields) => session.readWorkbookView({ view: 'revisionHistory', ...fields });
  const check = source.apply({ kind: 'sheet.setTypedCell', sheetId: revenue, cell: 'B4', content: { kind: 'number', value: 183 } });
  assert.ok(check.changed);
  const saved = source.save();
  const reopened = open(sourcePath, saved);
  const after = reopened.ast().workbook.revisionHistory;
  assert.deepEqual(after, before);
  const inZip = unzipSync(bytes);
  const outZip = unzipSync(saved);
  for (const path of Object.keys(inZip).filter(path => path.includes('/revisions/') || path === 'xl/_rels/workbook.xml.rels')) {
    assert.deepEqual(outZip[path], inZip[path], path);
  }
  assert.equal(reopened.ast().worksheets.get(revenue).cells.find(cell => cell.reference === 'B4').content.value, 183);
  assert.equal(reopened.ast().worksheets.get(revenue).cells.find(cell => cell.reference === 'B5').content.value, 549);
  test('XLSX-P171 resolves implicit shared workbook revision header and named log batches', () => {
    assert.equal(after.headers.partPath, 'xl/revisions/header.xml');
    assert.equal(after.headers.version, 8);
    assert.equal(after.headers.revisionId, 12);
    assert.equal(after.headers.preserveHistory, 90);
    assert.equal(after.headers.guid, after.batches[1].id);
    assert.equal(after.headers.lastGuid, after.batches[0].id);
    assert.deepEqual(after.batches.map(({ author, relationshipId, reviewedIds, logPart }) => [author, relationshipId, reviewedIds, logPart]), [
      ['Ana Li', 'rIdHistoryA', [1], 'xl/revisions/operations-a.xml'],
      ['Noah Park', 'rIdHistoryB', [], 'xl/revisions/operations-b.xml'],
    ]);
    assert.deepEqual(after.issues, []);
  });
  test('XLSX-P172 reads the twelve revision log record kinds with typed old and new values and nested undo', () => {
    const records = after.batches.flatMap(batch => batch.records);
    assert.equal(records.length, 15);
    assert.deepEqual(new Set(records.map(record => record.kind)), new Set([
      'raf', 'rcc', 'rcft', 'rcmt', 'rcv', 'rdn', 'rfmt', 'ris', 'rm', 'rqt', 'rrc', 'rsnm',
    ]));
    const nested = records.find(record => record.kind === 'rrc');
    assert.equal(nested.undo[0].exp, 'ref');
    assert.equal(nested.changes.length, 1);
    assert.equal(nested.changes[0].after.value, '1');
    assert.equal(records.find(record => record.revisionId === 2).after.value, 'Critical stock');
    assert.equal(records.find(record => record.revisionId === 6).before.formula, 'B4*2');
    assert.equal(records.find(record => record.revisionId === 6).after.formula, 'B4*3');
  });
  test('XLSX-P173 resolves implicit shared workbook users independently of revision authors', () => {
    assert.equal(after.usersPart, 'xl/revisions/users.xml');
    assert.deepEqual(after.users.map(({ id, name, dateTime }) => [id, name, dateTime]), [
      [11, 'Ana Li', '2026-02-04T11:15:00Z'],
      [12, 'Noah Park', '2026-02-05T10:20:30+08:00'],
    ]);
  });
  test('XLSX-P174 relates historical sheet IDs to current stable IDs across different sheet positions', () => {
    const report = view(reopened);
    assert.deepEqual(report.batches[0].sheetIds, [
      { historicalId: 7, current: inventory, name: 'Inventory' },
      { historicalId: 42, current: revenue, name: 'Revenue' },
      { historicalId: 12, current: undefined, name: undefined },
    ]);
    const find = revision => report.items.find(item => item.revisionId === revision);
    assert.deepEqual(find(2).navigate, { sheet: inventory, start: 'C8', end: 'C8' });
    assert.equal(find(3).historicalSheetId, 12);
    assert.equal(find(3).navigate, undefined);
    assert.deepEqual(find(8).navigate, { sheet: inventory, start: 'G8', end: 'G9' });
    assert.equal(find(8).sourceSheet, 'Revenue');
  });
  test('XLSX-E285/E286 the paged workbook and current-cell projections expose immutable history', () => {
    const report = view(reopened, { offset: 0, size: 3 });
    assert.equal(report.total, 16);
    assert.equal(report.items.length, 3);
    const matches = view(reopened, { sheet: revenue, cell: 'B4' });
    assert.equal(matches.total, 2);
    assert.equal(matches.items[0].before, '120');
    assert.equal(matches.items[0].after, '142');
    assert.ok(matches.items[0].reviewed);
    assert.equal(matches.items[1].kind, 'rfmt');
    assert.equal(view(reopened, { sheet: revenue, cell: 'B9' }).items[0].sourceSheet, 'Revenue');
    assert.equal(view(reopened, { sheet: inventory, cell: 'A2' }).total, 0);
  });
  test('an invalid optional revision-log relationship preserves worksheet access and never opens an external file', () => {
    const path = 'xl/revisions/_rels/header.xml.rels';
    const changed = { ...inZip, [path]: Buffer.from(Buffer.from(inZip[path]).toString()
      .replace('Target="operations-b.xml"', 'Target="https://example.invalid/operations-b.xml" TargetMode="External"')) };
    const workbook = open(sourcePath, zipSync(changed));
    const history = workbook.ast().workbook.revisionHistory;
    assert.equal(history.batches[1].records.length, 0);
    assert.equal(history.issues.at(0).reason, 'unavailableInternalPart');
    assert.equal(workbook.ast().worksheets.get(revenue).cells.find(cell => cell.reference === 'B4').content.value, 142);
  });
  mkdirSync(outputDir, { recursive: true });
  writeFileSync(join(outputDir, 'native-' + xlsxRevisionHistoryFixture), saved);
}
