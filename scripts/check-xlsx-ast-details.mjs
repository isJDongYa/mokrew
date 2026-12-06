import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
const output = resolve(process.argv[3] ?? 'dist/test-results/xlsx-ast-details');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const load = path => import(pathToFileURL(join(tree, 'node_modules/@mokrew', path)));
const engine = 'growth.document.xlsx/dist/engine/xlsxRuntime/';
const [{ createXlsxDocumentSession: open }, { xlsxFilterVisibility }, { sheetAxes }] = await Promise.all([
  load(engine + 'session.js'), load(engine + 'ast/worksheetFilters.js'), load('document/dist/sheet-layout.js'),
]);
const hash = bytes => createHash('sha256').update(bytes).digest('hex');
const worksheet = (book, name) => [...book.ast().worksheets.values()].find(sheet => sheet.name === name);
const outline = (book, name) => book.readWorkbookView({ view: 'workbench' }).workbook.sheets.find(sheet => sheet.name === name);
const grid = (book, sheet, rowStart, rowCount, columnStart, columnCount) => new Map(book.readWorkbookView({
  view: 'grid', sheet, rowStart, rowCount, columnStart, columnCount,
}).rows.flatMap(row => row.cells).map(cell => [cell.ref, cell]));
const setCell = (book, sheet, cell, value) => assert.equal(book.apply({ kind: 'sheet.setCell', sheet, cell, value }).changed, true);
const relationships = ast => ast.source.relationships;

function original(t, name) {
  const path = join(fixtures, name);
  const bytes = readFileSync(path);
  t.diagnostic(`${name} sha256=${hash(bytes)}`);
  const book = open(path, bytes);
  t.after(() => book.close());
  return { name, bytes, book };
}

function reopen(t, source, suffix = 'native-reopened') {
  assert.equal(source.book.state().nativeAst, true);
  assert.equal(source.book.state().legacyFallbackCount, 0);
  const bytes = source.book.save();
  const path = join(output, source.name.replace('.xlsx', '-' + suffix + '.xlsx'));
  mkdirSync(output, { recursive: true });
  writeFileSync(path, bytes);
  t.diagnostic(`${path} sha256=${hash(bytes)}`);
  const book = open(path, readFileSync(path));
  t.after(() => book.close());
  const checkSameParts = paths => {
    const before = unzipSync(source.bytes);
    const after = unzipSync(bytes);
    for (const part of paths) {
      assert.ok(before[part], part);
      assert.deepEqual(after[part], before[part], part);
    }
  };
  return { bytes, book, checkSameParts };
}

test('XLSX-P410 preserves unrenderable drawing resources, their drawing anchors and the healthy grid on native save', t => {
  const name = 'xlsx-136-unavailable-drawing-resources.xlsx';
  const originalSource = original(t, name);
  const media = 'xl/media/station-reference-legacy.emf';
  const drawing = 'xl/drawings/survey-images.xml';
  const verify = book => {
    const sheet = outline(book, 'Image inventory');
    assert.equal(worksheet(book, sheet.name).opaqueSource, undefined);
    assert.deepEqual(sheet.drawings.map(item => [item.name, item.anchor.from.row, item.anchor.from.column,
      item.resourceDiagnostic?.code, item.resourceDiagnostic?.relationshipId, item.resourceId]), [
      ['Unsupported survey drawing', 5, 4, 'unsupported-image-type', 'rShared', undefined],
      ['Unresolved survey drawing', 5, 7, 'missing-relationship', 'rMissing', undefined],
      ['Inspection panel', 13, 3, undefined, undefined, undefined],
    ]);
    assert.deepEqual(book.ast().parseDiagnostics.map(item => [item.code, item.partPath, item.sourceNodeId]),
      [['unsupported-image-type', media, sheet.drawings[0].id], ['missing-relationship', drawing, sheet.drawings[1].id]]);
    assert.equal(grid(book, sheet.id, 2, 1, 2, 1).get('B2').cellImage.partPath, 'xl/media/station-reference-cell.png');
    assert.equal(outline(book, 'Evidence ledger').drawings.length, 0);
  };
  verify(originalSource.book);
  const id = worksheet(originalSource.book, 'Image inventory').id;
  setCell(originalSource.book, id, 'C3', 'Reviewed source diagnostics');
  const saved = reopen(t, originalSource);
  saved.checkSameParts([media, drawing, 'xl/drawings/_rels/survey-images.xml.rels', 'xl/worksheets/sheet2.xml']);
  assert.equal(hash(unzipSync(saved.bytes)[media]), '41dbc337eab7d194b951d4123853742d26ffdbe4ac6fc7d20db972a56ef465b3');
  verify(saved.book);
  assert.equal(grid(saved.book, id, 3, 1, 3, 1).get('C3').value, 'Reviewed source diagnostics');
});

test('XLSX-A016 resolves identical local relationship IDs in each owning drawing and renders their distinct charts', t => {
  const source = original(t, 'xlsx-91-drawing-sources.xlsx');
  const chartOwners = ['xl/drawings/drawing2.xml', 'xl/drawings/drawing3.xml'];
  const chartRelationships = ['xl/drawings/_rels/drawing2.xml.rels', 'xl/drawings/_rels/drawing3.xml.rels'];
  const verify = (book, expectedTitle) => {
    const edges = relationships(book.ast()).filter(edge => chartOwners.includes(edge.source));
    assert.deepEqual(edges.map(edge => [edge.source, edge.part, edge.id, edge.resolved]), chartOwners.map((owner, index) =>
      [owner, chartRelationships[index], 'rIdChart1', 'xl/charts/chart' + (index + 1) + '.xml']));
    for (const edge of edges) assert.ok(edge.sourceSpan.end > edge.sourceSpan.start);
    assert.equal(outline(book, 'Chart records').drawings[0].chart.title, expectedTitle);
    assert.equal(outline(book, 'Calendar source').drawings[0].chart.title, 'Native time axis chart');
  };
  verify(source.book, 'Regional release figures');
  setCell(source.book, worksheet(source.book, 'Chart records').id, 'A2', 'Approved regional release');
  const saved = reopen(t, source);
  saved.checkSameParts(chartRelationships);
  verify(saved.book, 'Approved regional release');
});

test('XLSX-A018 separates authored, inherited and layout-derived formatting through a native style edit', t => {
  const source = original(t, 'xlsx-48-coating-register-styles.xlsx');
  const verify = book => {
    const model = worksheet(book, 'Coating register');
    const lookup = (ref, key) => model.cellPresentations.get(ref)[key];
    const rendered = outline(book, model.name);
    assert.deepEqual(['D3', 'C3', 'D2', 'A2'].map(ref => [
      model.cells.find(cell => cell.reference === ref).styleIndex,
      lookup(ref, 'styleSource').kind, lookup(ref, 'effectiveStyleIndex'),
      lookup(ref, 'resolvedStyle').font.name,
    ]), [[undefined, 'row', 4, 'Georgia'], [0, 'cell', 0, 'Carlito'],
      [undefined, 'column', 5, 'Courier New'], [undefined, 'default', 0, 'Carlito']]);
    assert.equal(model.layout.normalFont.name, 'Carlito');
    const axes = sheetAxes(rendered.layout);
    assert.ok(axes.columns.size(4) > 0);
    assert.ok(axes.rows.size(3) > 0);
    return model;
  };
  const model = verify(source.book);
  assert.equal(source.book.apply({ kind: 'sheet.setRangeStyle', sheetId: model.id, range: 'B9',
    style: { font: { bold: true } } }).changed, true);
  const saved = reopen(t, source);
  assert.equal(verify(saved.book).cellPresentations.get('B9').resolvedStyle.font.bold, true);
});

test('XLSX-A019 preserves an unknown namespace and its original worksheet extension attachment', t => {
  const source = original(t, 'xlsx-110-transitional-element-catalog.xlsx');
  const extensionUri = 'urn:echoink:watershed:catalog-specimen';
  const payloadNamespace = 'urn:echoink:worksheet:catalog-evidence';
  const verify = book => {
    const sheet = worksheet(book, 'Intake Ledger');
    assert.deepEqual(sheet.extensions.find(ext => ext.uri === extensionUri), {
      id: sheet.id + ':extension:' + encodeURIComponent(extensionUri), index: 0, kind: 'unknown', uri: extensionUri,
      payload: { namespaceUri: payloadNamespace, localName: 'extension' }, policy: 'preserve-inert',
    });
    const part = book.ast().source.xmlParts.get(sheet.partPath);
    const root = part.tree.children.find(node => node.kind === 'element');
    const list = root.children.find(node => node.kind === 'element' && node.name.localName === 'extLst');
    assert.equal(list.name.namespaceUri, root.name.namespaceUri);
    const attachment = list.children.find(node => node.kind === 'element');
    assert.equal(attachment.name.localName, 'ext');
    const payload = attachment.children.find(node => node.kind === 'element');
    assert.equal(payload.name.namespaceUri, payloadNamespace);
    assert.equal(grid(book, sheet.id, 1, 1, 1, 1).get('A1').value, 'OXBOW SCHEMA ELEMENT REGISTER');
    return attachment;
  };
  const attachment = verify(source.book);
  setCell(source.book, worksheet(source.book, 'Intake Ledger').id, 'B5', 16);
  const saved = reopen(t, source);
  assert.deepEqual(verify(saved.book), attachment);
  assert.equal(Number(grid(saved.book, worksheet(saved.book, 'Intake Ledger').id, 5, 1, 4, 1).get('D5').value), 34);
});

test('XLSX-A023 maps cell and scoped name syntax with worksheet dependency edges after native name writeback', t => {
  const source = original(t, 'xlsx-10-formula-auditing.xlsx');
  const sheet = worksheet(source.book, 'Q2 data').id;
  const q1 = worksheet(source.book, 'Q1 data').id;
  const audit = (book, request) => book.readWorkbookView({ view: 'formulaAudit', sheet, direction: 'precedents', ...request });
  const verify = (book, localCell, expectedValue) => {
    const local = audit(book, { name: 'shifthours', scope: 'sheet' });
    const global = audit(book, { name: 'ShiftHours', scope: 'workbook' });
    assert.deepEqual(local.source.scope, { kind: 'sheet', sheetId: sheet });
    assert.deepEqual(global.source.scope, { kind: 'workbook' });
    assert.equal(local.source.kind, 'defined-name');
    assert.equal(local.source.partPath, 'xl/workbook.xml');
    assert.notEqual(local.source.id, global.source.id);
    assert.deepEqual(local.syntax.expression, { kind: 'reference', sheet: 'Q2 data', reference: '$B$' + localCell[1] });
    assert.deepEqual(local.targets.map(target => [target.sheetId, target.start, target.end]), [[sheet, localCell, localCell]]);
    assert.deepEqual(global.targets.map(target => [target.sheetId, target.start]), [[q1, 'B4']]);
    const cell = audit(book, { cell: 'F4' });
    assert.deepEqual(cell.source, { kind: 'cell', id: sheet + ':cell:F4', sheetId: sheet, cell: 'F4', partPath: 'xl/worksheets/sheet3.xml' });
    assert.equal(cell.syntax.expression.name, 'ShiftHours');
    assert.deepEqual(cell.targets.map(target => [target.sheetId, target.start]), [[sheet, localCell]]);
    if (expectedValue !== undefined) assert.equal(Number(grid(book, sheet, 4, 1, 6, 1).get('F4').value), expectedValue);
    return local.source.id;
  };
  const id = verify(source.book, 'B4');
  assert.equal(source.book.apply({ kind: 'workbook.upsertDefinedName', name: 'ShiftHours', scopeSheetId: sheet,
    formula: "'Q2 data'!$B$5" }).changed, true);
  const saved = reopen(t, source);
  assert.equal(verify(saved.book, 'B5', 3), id);
});

test('XLSX-A025 maps an existing spill error to its native anchor, proposed size and occupying source', t => {
  const source = original(t, 'xlsx-130-already-blocked-dynamic-array.xlsx');
  const sheet = worksheet(source.book, 'Spill Lab').id;
  const verify = book => {
    const audit = book.readWorkbookView({ view: 'formulaAudit', sheet, cell: 'E10' });
    assert.deepEqual(audit.spill, { sheetId: sheet, anchor: 'E10', sourceRange: 'E10', cachedBlocked: true,
      proposed: { sheetId: sheet, anchor: 'E10', rows: 3, columns: 1, blocked: true, blocker: { kind: 'occupied-cell', cell: 'E11' } } });
    assert.deepEqual(book.readWorkbookView({ view: 'spillBlockers', sheet, anchor: 'E10' }).cells, ['E11']);
    const values = grid(book, sheet, 10, 2, 5, 3);
    assert.deepEqual(['E10', 'G10'].map(ref => values.get(ref).value), ['#SPILL!', '#SPILL!']);
  };
  verify(source.book);
  setCell(source.book, sheet, 'A2', 'Reviewed spill provenance');
  const saved = reopen(t, source);
  saved.checkSameParts(['xl/metadata.xml']);
  verify(saved.book);
  setCell(saved.book, sheet, 'E11', null);
  const resolved = reopen(t, { name: source.name, bytes: saved.bytes, book: saved.book }, 'spill-cleared-reopened');
  const audit = resolved.book.readWorkbookView({ view: 'formulaAudit', sheet, cell: 'E10' });
  assert.equal(audit.spill.sourceRange, 'E10:E12');
  assert.equal(audit.spill.proposed.blocked, false);
  assert.equal(audit.spill.proposed.blocker, undefined);
  const values = grid(resolved.book, sheet, 10, 3, 5, 3);
  assert.deepEqual(['E10', 'E11', 'E12', 'G10'].map(ref => Number(values.get(ref).value)), [50, 60, 70, 50]);
});

test('XLSX-A027 preserves cache definitions, shared records and pivot consumers as distinct owned relationships', t => {
  const source = original(t, 'xlsx-63-pivot-chart-slicers-and-timeline.xlsx');
  const pivotRecords = 'xl/pivotCache/shipment-records.xml';
  const cache = 'xl/pivotCache/shipment-cache.xml';
  const calendar = 'xl/pivotCache/calendar-cache.xml';
  const verify = book => {
    const ast = book.ast();
    const { pivotCacheDefinitions, pivotTables } = ast.workbook.advancedData;
    assert.deepEqual(pivotCacheDefinitions.map(item => [item.cacheId, item.partPath, item.records.partPath]),
      [[901, cache, pivotRecords], [902, calendar, pivotRecords]]);
    const edge = (owner, id) => relationships(ast).find(edge => edge.source === owner && edge.id === id).resolved;
    assert.equal(edge('xl/workbook.xml', 'rIdShipmentCache'), cache);
    assert.equal(edge('xl/workbook.xml', 'rIdCalendarPivotCache'), calendar);
    assert.equal(edge(cache, 'rIdShipmentRecords'), pivotRecords);
    assert.equal(edge(calendar, 'rIdShipmentRecords'), pivotRecords);
    assert.deepEqual(pivotTables.map(item => [item.name, item.cacheId, item.cachePartPath]),
      ['Compact', 'Outline', 'Tabular'].map(mode => ['Shipment' + mode, 901, cache]));
    for (const item of pivotTables) {
      assert.equal(edge(item.sourcePart, item.relationshipId), item.partPath);
      assert.equal(edge(item.partPath, 'rIdGroupCache'), cache);
    }
    const sheet = outline(book, 'Outline report');
    assert.equal(sheet.drawings[0].chart.title, 'Shipment totals by department');
    assert.deepEqual(sheet.drawings[0].chart.plots[0].series[0].values, [300, 450]);
    const pivot = book.readWorkbookView({ view: 'pivotDetails', sheet: sheet.id, cell: 'B4' });
    assert.deepEqual(pivot.slicers.map(item => item.cacheId), [901]);
    assert.deepEqual(pivot.timelines.map(item => item.cacheId), [902]);
  };
  verify(source.book);
  setCell(source.book, worksheet(source.book, 'Formula checks').id, 'E2', 1);
  const saved = reopen(t, source);
  saved.checkSameParts(Object.keys(unzipSync(source.bytes)).filter(part => /^xl\/(?:_rels\/workbook|charts\/|pivotCache\/|pivotTables\/|worksheets\/_rels)/u.test(part)));
  verify(saved.book);
});

test('XLSX-P108 roundtrips proven overlapping visibility and preserves unattributed imported masks until a user action', async t => {
  const known = original(t, 'unfiltered-29-pressure-register-filters.xlsx');
  const imported = original(t, 'xlsx-29-pressure-register-filters.xlsx');
  const sheet = worksheet(known.book, 'Pressure register').id;
  const read = book => xlsxFilterVisibility(worksheet(book, 'Pressure register'));
  const edit = (book, columnId, criteria) => assert.equal(book.apply({ kind: 'sheet.setAutoFilterColumn', sheetId: sheet, columnId, criteria }).changed, true);
  const visibility = book => outline(book, 'Pressure register').layout.rows.filter(row => row.hidden).map(row => row.row);
  assert.deepEqual([...read(known.book).manual], [2, 6, 14, 21]);
  edit(known.book, 2, { kind: 'values', values: ['Released'], blank: true });
  edit(known.book, 4, { kind: 'custom', and: true, conditions: [
    { operator: 'greaterThanOrEqual', value: '60' }, { operator: 'lessThanOrEqual', value: '90' },
  ] });
  const knownSaved = reopen(t, known, 'attributed-reopened');
  assert.deepEqual([...read(knownSaved.book).manual], [2, 6, 14, 21]);
  assert.equal(read(knownSaved.book).excluded.has(14), true);
  assert.equal(read(knownSaved.book).unattributed.size, 0);
  assert.deepEqual(visibility(knownSaved.book), visibility(imported.book));
  const schema = book => book.validateSchema({}).then(result =>
    result.issues.map(({ part, detail, xpath }) => ({ part, detail, xpath })));
  const baseline = open(join(fixtures, known.name), known.bytes);
  t.after(() => baseline.close());
  assert.deepEqual(await schema(knownSaved.book), await schema(baseline), 'visibility provenance adds no schema issue');
  const archive = unzipSync(knownSaved.bytes);
  const part = 'xl/worksheets/sheet1.xml';
  const xml = strFromU8(archive[part]);
  const stale = xml.replace('operator="greaterThanOrEqual" val="60"', 'operator="greaterThanOrEqual" val="61"');
  assert.notEqual(stale, xml);
  archive[part] = strToU8(stale);
  const externalEdit = open(join(output, 'reopened-external-filter-change.xlsx'), zipSync(archive));
  t.after(() => externalEdit.close());
  assert.equal(read(externalEdit).unattributed.has(14), true);
  assert.equal(read(externalEdit).excluded.size, 0);
  assert.deepEqual([...read(imported.book).manual], [2, 21]);
  assert.equal(read(imported.book).excluded.size, 0);
  assert.deepEqual(outline(imported.book, 'Pressure register').unattributedHiddenRows, [6, 7, 8, 11, 12, 14, 16, 18]);
  for (const book of [knownSaved.book, imported.book]) {
    edit(book, 2, null);
    edit(book, 4, null);
  }
  assert.deepEqual(visibility(knownSaved.book), [2, 6, 14, 21]);
  const uncertain = reopen(t, imported, 'unknown-origin-reopened');
  assert.deepEqual(visibility(uncertain.book), [2, 6, 7, 8, 11, 12, 14, 16, 18, 21]);
  assert.equal(read(uncertain.book).unattributed.has(8), true);
  assert.equal(uncertain.book.apply({ kind: 'sheet.setRowProperties', sheetId: sheet, row: 8, hidden: false }).changed, true);
  assert.equal(read(uncertain.book).unattributed.has(8), false);
  const resolved = reopen(t, { name: imported.name, bytes: uncertain.bytes, book: uncertain.book }, 'unhidden-reopened');
  assert.equal(visibility(resolved.book).includes(8), false);
  assert.equal(read(resolved.book).unattributed.has(7), true);
});
