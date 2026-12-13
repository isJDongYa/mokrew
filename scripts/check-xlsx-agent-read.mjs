import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, mkdtempSync, readFileSync, realpathSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { unzipSync } from 'fflate';
import { RunningTree } from '../dist/tree/node_modules/@mokrew/tree/dist/startup.js';
import { categorySource, chartAuthoringFixture, valueSource } from './check-xlsx-chart-authoring.mjs';

const fixtureDir = join(resolve(process.argv[2] ?? '../../test_echo_code/test1'), '__echoink_document_fixtures__', 'xlsx');
const output = process.argv[3] && resolve(process.argv[3]);
const first = 'workbook:sheet:1';
const second = 'workbook:sheet:2';

async function workbook(name, check) {
  const temporary = realpathSync(mkdtempSync(join(tmpdir(), 'mokrew-xlsx-agent-read-')));
  const project = join(temporary, 'Project');
  mkdirSync(project);
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(temporary, 'Home');
  const path = join(project, name);
  copyFileSync(join(fixtureDir, name), path);
  const original = readFileSync(path);
  const runtime = join(temporary, 'runtime');
  let tree = new RunningTree(runtime);
  try {
    const { id: workspace } = await tree.dispatch('workspace.add', { name: 'Spreadsheet Agent review', path: project });
    const open = () => tree.dispatch('document.open', { workspace, path });
    let { id } = await open();
    const invoke = async (name, input) => {
      let reply = await tree.dispatch('tool.invoke', { workspace, name, input: { id, ...input } });
      if (reply.detailResource) reply = JSON.parse(tree.resources.bytes(reply.detailResource).toString());
      assert.equal(reply.ok, true);
      return JSON.parse(reply.text);
    };
    const read = async xlsx => {
      const input = xlsx === undefined ? {} : { xlsx };
      const result = await invoke('document_read', input);
      assert.equal(result.document.id, id);
      assert.equal(result.content.kind, 'xlsx.ast-selection');
      assert.deepEqual(Object.keys(result.content).sort(), ['kind', 'xlsx']);
      return { document: result.document, view: result.content.xlsx };
    };
    const cell = (sheetId, address) => read({ scope: 'cell', sheetId, cell: address });
    const edit = (revision, command) => invoke('document_edit', { revision, command });
    const restart = async () => {
      await tree.close();
      tree = new RunningTree(runtime);
      return tree;
    };
    const reopen = async (artifact) => {
      await invoke('document_save', {});
      const saved = readFileSync(path);
      assert.notDeepEqual(saved, original);
      const old = id;
      await tree.dispatch('document.discard', { id });
      ({ id } = await open());
      assert.notEqual(id, old);
      if (output) {
        mkdirSync(output, { recursive: true });
        copyFileSync(path, join(output, artifact));
      }
      return saved;
    };
    await check({ cell, edit, invoke, read, reopen, restart, tree, currentId: () => id, original, path });
  } finally {
    await tree.close();
    rmSync(temporary, { recursive: true, force: true });
  }
}

test('XLSX Agent reads a targeted native AST selection and observes live edits and reopened output', async () => {
  await workbook('xlsx-05-formula-references-and-errors.xlsx', async ({
    cell, edit, invoke, read, reopen, tree, currentId, original, path,
  }) => {
    const { document, view: overview } = await read();
    assert.equal(overview.scope, 'overview');
    const measured=await read({scope:'overview',selectorVersion:1,includeCost:true});
    assert.ok(measured.view.cost.payloadBytes>0);
    assert.equal(measured.document.revision,document.revision);
    assert.equal(measured.view.cost.dependencyQuery,false);
    await assert.rejects(read({scope:'overview',selectorVersion:2}));
    await assert.rejects(read({scope:'overview',includeCost:1}));
    assert.equal(overview.conformance, 'transitional');
    assert.equal(overview.partPath, 'xl/workbook.xml');
    assert.deepEqual(overview.items.map(sheet => [sheet.id, sheet.name]), [[first, 'Calculations'], [second, 'Inputs']]);
    const page = await read({ scope: 'overview', limit: 1 });
    assert.equal(page.view.total, 2);
    assert.equal(page.view.nextOffset, 1);
    assert.equal(page.view.origin.kind,'session');
    assert.equal(page.view.origin.documentId,document.id);
    assert.equal(page.view.origin.revision,document.revision);
    assert.ok(page.view.nextCursor);
    await assert.rejects(read({scope:'names',limit:1,cursor:page.view.nextCursor}),/重新读取第一页/u);
    await assert.rejects(read({scope:'overview',limit:1,offset:1}),/重新读取第一页/u);
    await assert.rejects(invoke('document_read',{view:'workbench'}),/AST/u);
    assert.equal((await read({ scope: 'overview', cursor: page.view.nextCursor, limit: 1 })).view.items[0].id, second);
    const area = await read({ scope: 'range', sheetId: first, range: '$B$4:$C$5', limit: 2 });
    assert.equal(area.view.range, 'B4:C5');
    assert.equal(area.view.sparse, true);
    assert.equal(area.view.nextOffset, 2);
    assert.deepEqual(area.view.items.map(({ reference, value }) => [reference, value]), [['B4', 55], ['C4', 55]]);
    const formula = area.view.items[1];
    assert.equal(formula.id, first + ':cell:C4');
    assert.equal(formula.formula.text, 'SUM(Inputs!B4:B6)');
    assert.equal(formula.formula.kind, 'normal');
    assert.equal(formula.valueKind, 'number');
    assert.equal(formula.resultSource, 'part-cache');
    assert.equal((await cell(first, 'C10')).view.cell.value, '#DIV/0!');
    const matches = await read({ scope: 'search', query: '$b$4', target: 'formula', sheetId: first });
    assert.deepEqual(matches.view.items.map(({ reference, matchedFormula, matchedValue }) => [reference, matchedFormula, matchedValue]),
      [['C6', true, false]]);
    const textHit = await read({ scope: 'search', query: 'original reading', target: 'value' });
    assert.equal(textHit.view.items[0].sheetId, second);
    assert.equal(textHit.view.items[0].reference, 'D4');

    const explicitBlank = (await cell(first, 'B1')).view.cell;
    assert.deepEqual([explicitBlank.present, explicitBlank.valueKind, explicitBlank.value], [true, 'blank', null]);
    const absent = (await cell(first, 'ZZ99')).view.cell;
    assert.deepEqual([absent.present, absent.valueKind, absent.value], [false, 'blank', null]);
    await assert.rejects(read({ scope: 'range', sheetId: first, range: 'B2:A1' }), /reversed/u);
    await assert.rejects(read({ scope: 'range', sheetId: first, range: 'XFE1' }), /outside/u);
    await assert.rejects(read({ scope: 'range', sheetId: first, range: 'A1:B4', limit: 101 }), /limit/u);
    await assert.rejects(read({ scope: 'cell', sheetId: first, cell: 'A1:B2' }), /单个单元格/u);
    await assert.rejects(read({ scope: 'sheet', sheetId: 'workbook:sheet:99' }), /没有工作表/u);
    await assert.rejects(read({ scope: 'search', query: ' ' }), /query/u);

    await tree.dispatch('document.mode', { id: currentId(), edit: true });
    await tree.dispatch('document.command', { id: currentId(), command: { kind: 'sheet.setCell', sheet: second, cell: 'B4', value: 0 } });
    assert.deepEqual(readFileSync(path), original);
    const pending = await cell(second, 'B4');
    assert.equal(pending.document.id, document.id);
    assert.ok(pending.document.revision > document.revision);
    assert.deepEqual([pending.view.cell.id, pending.view.cell.present, pending.view.cell.value],
      [second + ':cell:B4', true, 0]);
    const totals = await cell(first, 'C4');
    assert.deepEqual([totals.view.cell.formula.text, totals.view.cell.value], ['SUM(Inputs!B4:B6)', 43]);
    assert.equal(totals.document.revision, pending.document.revision);
    assert.equal(totals.view.cell.resultSource, 'calculated');
    assert.equal(totals.view.origin.dirty,true);
    assert.equal(totals.view.snapshot,pending.view.snapshot);
    await assert.rejects(read({scope:'overview',limit:1,cursor:page.view.nextCursor}),/重新读取第一页/u);
    await assert.rejects(read({scope:'cell',sheetId:first,cell:'C4',snapshot:page.view.snapshot}),/重新读取第一页/u);
    const disk = await invoke('document_read',{id:undefined,path,xlsx:{scope:'cell',sheetId:first,cell:'C4'}});
    assert.equal(disk.content.kind,'xlsx.ast-selection');
    assert.equal(disk.content.xlsx.origin.kind,'saved');
    assert.equal(disk.content.xlsx.cell.value,55);
    assert.equal(disk.content.xlsx.origin.version,disk.document.version);
    assert.equal(disk.document.id,undefined);
    assert.equal(disk.document.revision,undefined);
    assert.notEqual(disk.content.xlsx.snapshot,pending.view.snapshot);
    assert.equal((await cell(first,'C4')).document.revision,pending.document.revision);
    await assert.rejects(edit(document.revision, { kind: 'sheet.setCell', sheet: second, cell: 'B4', value: 100 }), /读取当前文档版本/u);
    const insertedFormula = { kind: 'normal', text: 'SUM(B4:C4)' };
    await edit(pending.document.revision, { kind: 'document.batch', commands: [
      { kind: 'sheet.setCell', sheet: first, cell: 'Z1', value: '' },
      { kind: 'sheet.setCell', sheet: first, cell: 'Z2', value: null, formula: insertedFormula },
    ] });
    const empty = (await cell(first, 'Z1')).view.cell;
    assert.deepEqual([empty.present, empty.valueKind, empty.value], [true, 'inlineString', '']);
    const inserted = (await cell(first, 'Z2')).view.cell;
    assert.deepEqual([inserted.formula.text, inserted.value, inserted.resultSource], [insertedFormula.text, 98, 'calculated']);
    assert.deepEqual(readFileSync(path), original);

    const manualView = await invoke('document_read', { sheet: second });
    assert.equal(manualView.content.sheet.id, second);
    assert.equal(manualView.content.kind,'xlsx.ast-selection');
    assert.equal(manualView.content.xlsx.scope,'sheet');
    await reopen('xlsx-05-agent-live-ast-reopened.xlsx');
    const reopenedZero = (await cell(second, 'B4')).view.cell;
    const reopenedEmpty = (await cell(first, 'Z1')).view.cell;
    assert.deepEqual([reopenedZero.id, reopenedZero.value, reopenedEmpty.value], [second + ':cell:B4', 0, '']);
    assert.equal((await cell(first, 'C4')).view.cell.value, 43);
    const savedFormula = (await cell(first, 'Z2')).view.cell;
    assert.deepEqual([savedFormula.formula.text, savedFormula.value, savedFormula.resultSource], [insertedFormula.text, 98, 'part-cache']);
  });
});

test('XLSX Agent reads authored structures, Strict identity and shared formula groups', async () => {
  await workbook('xlsx-06-frozen-panes-merged-grid.xlsx', async ({ read }) => {
    const { view } = await read();
    assert.equal(view.items[1].state, 'hidden');
    const detail = await read({ scope: 'sheet', sheetId: first, limit: 2 });
    assert.deepEqual(detail.view.pane, { state: 'frozen', xSplit: 1, ySplit: 3, topLeftCell: 'B4' });
    assert.equal(detail.view.counts.merges, 2);
    assert.deepEqual(detail.view.items.map(item => item.row), [1, 2]);
    const objects = await read({ scope: 'objects', sheetId: first, limit: 1 });
    assert.equal(objects.view.items[0].reference, 'A1:G1');
    assert.equal(objects.view.items[0].topLeftCell, 'A1');
    const next = await read({ scope: 'objects', sheetId: first, limit: 1, offset: objects.view.nextOffset, snapshot: objects.view.snapshot });
    assert.equal(next.view.items[0].reference, 'F8:G8');
  });

  await workbook('xlsx-04-tables-validation-review.xlsx', async ({ read }) => {
    const tables = (await read({ scope: 'tables', sheetId: first })).view;
    const entry = tables.items.find(item => item.name === 'ReviewRecords');
    assert.match(entry.id, /:table:xl\/tables\/table1\.xml$/u);
    assert.deepEqual([entry.range, entry.columnCount, entry.headerRowCount], ['A3:F21', 6, 1]);
  });

  await workbook('xlsx-109-shared-and-array-formula-editing.xlsx', async ({ cell, edit, read, reopen, original, path }) => {
    const names = await read({ scope: 'names', sheetId: first, query: 'print', limit: 1 });
    assert.equal(names.view.total, 2);
    assert.equal(names.view.items[0].name, '_xlnm.Print_Area');
    assert.deepEqual(names.view.items[0].scope, { kind: 'sheet', sheetId: first });
    assert.equal(names.view.items[0].formula, "'Field report'!$A$1:$H$16,'Field report'!$A$19:$D$26");
    assert.equal((await read({ scope: 'names', sheetId: second })).view.total, 0);
    const master = (await cell(second, 'D3')).view.cell;
    assert.deepEqual([master.formula.kind, master.formula.range, master.formula.role, master.formula.text],
      ['shared', 'D3:E5', 'master', 'A3+10']);
    const shared = (await cell(second, 'E3')).view.cell;
    assert.deepEqual([shared.formula.kind, shared.formula.role, shared.formula.masterCell, shared.formula.masterText, shared.value],
      ['shared', 'follower', 'D3', 'A3+10', 10]);
    const array = (await cell(second, 'H3')).view.cell;
    assert.deepEqual([array.formula.kind, array.formula.range, array.formula.text], ['array', 'H3:I4', 'TRANSPOSE(A8:B9)']);
    assert.deepEqual((await cell(second, 'I3')).view.cell.formulaMembership,
      { kind: 'array', masterCell: 'H3', range: 'H3:I4' });
    const formula = "'Grouped formulas'!$B$2";
    await edit(names.document.revision, {
      kind: 'workbook.upsertDefinedName', scopeSheetId: second, name: 'GroupedSeed', formula,
    });
    assert.deepEqual(readFileSync(path), original);
    const pending = (await read({ scope: 'names', sheetId: second, query: 'seed' })).view.items[0];
    assert.deepEqual([pending.name, pending.scope.sheetId, pending.formula], ['GroupedSeed', second, formula]);
    assert.equal((await read({ scope: 'names', sheetId: first, query: 'seed' })).view.total, 0);
    await reopen('xlsx-109-scoped-name-agent-reopened.xlsx');
    assert.deepEqual((await read({ scope: 'names', sheetId: second, query: 'seed' })).view.items[0], pending);
  });

  await workbook('xlsx-36-strict-gate-ledger.xlsx', async ({ cell, edit, read, reopen, original }) => {
    const { document, view } = await read();
    assert.equal(view.conformance, 'strict');
    assert.equal(view.partPath, 'records/workbook.xml');
    assert.equal(view.items[0].name, 'Intake Ledger');
    const source = (await read({ scope: 'package', part: 'records/workbook.xml', limit: 1 })).view;
    assert.equal(source.standard.profile, 'strict');
    assert.equal(source.workbookPart, 'records/workbook.xml');
    assert.equal(source.part.representation, 'xml-ast');
    assert.equal(source.nextOffset, 1);
    assert.equal(source.items[0].source, 'records/workbook.xml');
    assert.ok(source.items[0].resolved.length);
    assert.equal((await cell(first, 'A1')).view.cell.value, 'CANAL INTAKE INSPECTION');
    await edit(document.revision, { kind: 'sheet.setCell', sheet: first, cell: 'A1', value: 'North reach native revision' });
    const saved = await reopen('xlsx-36-strict-agent-live-ast-reopened.xlsx');
    const beforeParts = unzipSync(original);
    const afterParts = unzipSync(saved);
    assert.match(Buffer.from(afterParts['records/workbook.xml']).toString(), /purl\.oclc\.org\/ooxml\/spreadsheetml\/main/u);
    assert.deepEqual(afterParts['xl/worksheets/sheet2.xml'], beforeParts['xl/worksheets/sheet2.xml']);
    assert.equal((await read()).view.conformance, 'strict');
    assert.equal((await cell(first, 'A1')).view.cell.value, 'North reach native revision');
  });
});

test('XLSX Agent separates the dynamic spill formula and its current dependent error after reopen', async () => {
  await workbook('xlsx-129-native-blocked-spill.xlsx', async ({ cell, edit, read, reopen, original }) => {
    const { document, view } = await cell(first, 'E10');
    assert.equal(view.cell.value, 50);
    assert.equal(view.cell.resultSource, 'part-cache');
    assert.equal(view.cell.formula.kind, 'dynamicArray');
    assert.equal(view.cell.formula.range, 'E10');
    assert.equal(view.cell.cellMetadataIndex, 1);
    const extensions = await read({ scope: 'extensions' });
    assert.ok(extensions.view.items.some(item => item.kind === 'namespace' && item.feature === 'dynamic-array'));
    await edit(document.revision, { kind: 'sheet.setCell', sheet: first, cell: 'D10', value: 3 });
    for (const [address, text] of [['E10', 'IF(D10=1,50,{50;60;70})'], ['G10', 'E10']]) {
      const current = (await cell(first, address)).view.cell;
      assert.deepEqual([current.formula.text, current.valueKind, current.value, current.resultSource],
        [text, 'error', '#SPILL!', 'calculated']);
    }
    const saved = await reopen('xlsx-129-blocked-spill-agent-reopened.xlsx');
    const beforeParts = unzipSync(original);
    const afterParts = unzipSync(saved);
    assert.deepEqual(afterParts['xl/metadata.xml'], beforeParts['xl/metadata.xml']);
    assert.match(Buffer.from(afterParts['xl/worksheets/sheet1.xml']).toString(), /<c r="G10"><f>E10<\/f><\/c>/u);
    const reopened = await cell(first, 'E10');
    assert.deepEqual([reopened.view.cell.value, reopened.view.cell.resultSource], ['#SPILL!', 'derived-on-open']);
    const reopenedDependent = (await cell(first, 'G10')).view.cell;
    assert.deepEqual([reopenedDependent.value, reopenedDependent.resultSource], ['#SPILL!', 'derived-on-open']);
    assert.equal((await cell(first, 'E11')).view.cell.value, 'Occupied cell');
    await edit(reopened.document.revision, { kind: 'sheet.setCell', sheet: first, cell: 'E11', value: null });
    const repaired = await read({ scope: 'range', sheetId: first, range: 'E10:E12' });
    assert.deepEqual(repaired.view.items.map(({ reference, value }) => [reference, value]), [['E10', 50], ['E11', 60], ['E12', 70]]);
    assert.equal((await cell(first, 'G10')).view.cell.value, 50);
    await reopen('xlsx-129-repaired-spill-agent-reopened.xlsx');
    const healed = (await cell(first, 'E12')).view.cell;
    assert.deepEqual([healed.value, healed.formulaMembership], [70,
      { kind: 'dynamicArray', masterCell: 'E10', range: 'E10:E12' }]);
    assert.equal((await cell(first, 'G10')).view.cell.value, 50);
  });
});

test('XLSX-A003/A004 and E507 retain existing identities and reject a currently absent worksheet selection', async () => {
  await workbook('xlsx-85-native-sheet-operations.xlsx', async ({ cell, edit, read, reopen, path, original }) => {
    const third = 'workbook:sheet:3';
    const native = await cell(first, 'A5');
    const removed = await read({ scope: 'sheet', sheetId: third, limit: 1 });
    const anchor = (await read({ scope: 'sheet', sheetId: first, limit: 1 })).view.sheet;
    assert.equal(native.view.cell.value, 'Pine');
    await edit(native.document.revision, { kind: 'workbook.addSheet', name: 'Adjacent notes', position: 0 });
    let current = await read();
    assert.ok(current.view.items[0].id !== first);
    assert.deepEqual((await cell(first, 'A5')).view.cell, native.view.cell);
    await edit(current.document.revision, { kind: 'workbook.moveSheet', sheetId: first, position: current.view.items.length - 1 });
    current = await read();
    assert.equal(current.view.items.at(-1).id, first);
    assert.equal((await read({ scope: 'sheet', sheetId: first, limit: 1 })).view.sheet.partPath, anchor.partPath);
    assert.deepEqual((await cell(first, 'A5')).view.cell, native.view.cell);
    await edit(current.document.revision, { kind: 'workbook.deleteSheet', sheetId: removed.view.sheet.id });
    current = await read();
    await assert.rejects(read({ scope: 'range', sheetId: removed.view.sheet.id, range: 'A1:A2' }), /没有工作表/u);
    await assert.rejects(edit(current.document.revision, { kind: 'sheet.setCell', sheet: removed.view.sheet.id, cell: 'A1',
      value: 'The former worksheet must stay unavailable' }), /找不到工作表|worksheet was not found/u);
    assert.equal((await read()).document.revision, current.document.revision);
    assert.deepEqual(readFileSync(path), original);
    await reopen('xlsx-85-surviving-and-removed-identity-reopened.xlsx');
    assert.deepEqual((await cell(first, 'A5')).view.cell, native.view.cell);
    await assert.rejects(read({ scope: 'sheet', sheetId: removed.view.sheet.id }), /没有工作表/u);
  });
});

test('XLSX-A008 Agent selectors cannot alias deleted or abandoned worksheets after branch replay and reopen', async () => {
  await workbook('xlsx-85-native-sheet-operations.xlsx', async ({ cell, edit, read, reopen, restart, tree, currentId }) => {
    const permanent = async command => edit((await read()).document.revision, command);
    const sheet = async name => {
      const { id, partPath } = (await read()).view.items.find(item => item.name === name);
      return { id, partPath };
    };
    const name = 'Retired';
    const old = await sheet(name);
    const add = { kind: 'workbook.addSheet', name };
    await permanent({ kind: 'workbook.deleteSheet', sheetId: old.id });
    await permanent(add);
    const abandoned = await sheet(name);
    assert.notEqual(abandoned.id, old.id);
    await tree.dispatch('document.mode', { id: currentId(), edit: true });
    await tree.dispatch('document.command', { id: currentId(), direction: 'undo' });
    await permanent(add);
    const current = await sheet(name);
    assert.notEqual(current.id, old.id);
    assert.notEqual(current.id, abandoned.id);
    assert.notEqual(current.partPath, abandoned.partPath);
    await permanent({ kind: 'sheet.setCell', sheet: current.id, cell: 'A1', value: 'New sheet after branch' });

    const verify = async () => {
      const revision = (await read()).document.revision;
      for (const stale of [old, abandoned]) {
        await assert.rejects(cell(stale.id, 'A1'), /没有工作表/u);
        await assert.rejects(edit(revision, { kind: 'sheet.setCell', sheet: stale.id, cell: 'A1', value: 'Stale address' }),
          /找不到工作表|worksheet was not found/u);
      }
      assert.equal((await read()).document.revision, revision);
      assert.deepEqual(await sheet(name), current);
      assert.equal((await cell(current.id, 'A1')).view.cell.value, 'New sheet after branch');
      assert.equal((await cell(second, 'B2')).view.cell.value, '#REF!');
    };
    await verify();
    await restart();
    await verify();
    await reopen('xlsx-85-agent-worksheet-identities-reopened.xlsx');
    await verify();
  });
});

test('XLSX-A008 Agent chart IDs target the same entity after history replay and reject deleted identities after reopening', async () => {
  await workbook(chartAuthoringFixture, async ({ read, edit, restart, reopen, tree, currentId }) => {
    const name = 'Agent replacement chart';
    const add = { kind: 'sheet.addChart', sheetId: first, name, title: name, chartType: 'bar',
      categoriesFormula: categorySource('Column case'), valuesFormula: valueSource('Column case'),
      seriesName: 'Observed shipments', anchor: { kind: 'oneCell', from: { row: 14, column: 5 }, width: 300, height: 180 } };
    const command = async input => edit((await read()).document.revision, input);
    const selected = async () => (await read({ scope: 'objects', sheetId: first })).view.items.find(item => item.name === name);
    const removal = drawingId => ({ kind: 'sheet.deleteDrawing', sheetId: first, drawingId });
    await command(add);
    const removed = await selected();
    await command(removal(removed.id));
    await command(add);
    const abandoned = await selected();
    await tree.dispatch('document.mode', { id: currentId(), edit: true });
    await tree.dispatch('document.command', { id: currentId(), direction: 'undo' });
    await command(add);
    const replacement = await selected();
    assert.notEqual(replacement.id, removed.id);
    assert.notEqual(replacement.id, abandoned.id);
    assert.equal(replacement.drawingPartPath, removed.drawingPartPath);
    const verify = async () => {
      const revision = (await read()).document.revision;
      for (const stale of [removed, abandoned]) {
        await assert.rejects(edit(revision, removal(stale.id)), /drawing was not found/u);
      }
      assert.equal((await read()).document.revision, revision);
      assert.deepEqual(await selected(), replacement);
    };
    await verify();
    await restart();
    await verify();
    await reopen('xlsx-74-agent-drawing-identity-reopened.xlsx');
    await verify();
  });
});

test('XLSX-A008 Agent validation, conditional-format and sparkline IDs are stable after restart and reject retired IDs', async () => {
  await workbook('xlsx-05-formula-references-and-errors.xlsx', async ({ read, edit, restart, reopen, tree, currentId }) => {
    const add = column => ({ kind: 'document.batch', commands: [
      { kind: 'sheet.setDataValidation', sheetId: first, source: 'base', type: 'list', ranges: [column + '3'], formula1: '"Ready,Hold"' },
      { kind: 'sheet.setDataValidation', sheetId: first, source: 'x14', type: 'list', ranges: [column + '4'], formula1: '"Ready,Hold"' },
      { kind: 'sheet.setConditionalFormattingRule', sheetId: first, type: 'expression', ranges: [column + '5'],
        priority: 1, formulas: [column + '5>0'] },
      { kind: 'sheet.insertSparkline', sheetId: first, source: 'A3:B3', destination: column + '6', type: 'line' },
    ] });
    const apply = async command => edit((await read()).document.revision, command);
    const selected = async () => (await read({ scope: 'objects', sheetId: first })).view.items
      .filter(item => ['dataValidation', 'conditionalFormattingRule', 'sparklineGroup'].includes(item.kind));
    const deleteObject = ({ kind, id }) => kind === 'dataValidation'
      ? { kind: 'sheet.deleteDataValidation', sheetId: first, validationId: id }
      : kind === 'conditionalFormattingRule'
        ? { kind: 'sheet.deleteConditionalFormattingRule', sheetId: first, ruleId: id }
        : { kind: 'sheet.deleteSparklineGroup', sheetId: first, groupId: id };
    await apply(add('M'));
    const retired = await selected();
    assert.equal(retired.length, 4);
    await apply({ kind: 'document.batch', commands: retired.map(deleteObject) });
    await apply(add('N'));
    const abandoned = await selected();
    await tree.dispatch('document.mode', { id: currentId(), edit: true });
    await tree.dispatch('document.command', { id: currentId(), direction: 'undo' });
    assert.deepEqual(await selected(), []);
    await apply(add('N'));
    const replacement = await selected();
    assert.equal(new Set([...retired, ...abandoned, ...replacement].map(item => item.id)).size, 12);
    const verify = async () => {
      const revision = (await read()).document.revision;
      for (const stale of [...retired, ...abandoned]) {
        await assert.rejects(edit(revision, deleteObject(stale)), /was not found/u);
      }
      assert.equal((await read()).document.revision, revision);
      assert.deepEqual(await selected(), replacement);
    };
    await verify();
    await restart();
    await verify();
    await reopen('xlsx-05-agent-rule-identities-reopened.xlsx');
    await verify();
  });
});

test('XLSX-E510/E511 Agent revision advances for undo and the replacement edit, while boundary no-ops preserve it', async () => {
  await workbook('xlsx-05-formula-references-and-errors.xlsx', async ({ cell, edit, read, tree, currentId, reopen }) => {
    const id = currentId();
    await tree.dispatch('document.mode', { id, edit: true });
    const status = () => tree.dispatch('document.status', { id });
    const history = direction => tree.dispatch('document.command', { id, direction });
    const initial = await status();
    const older = (await read({scope:'overview',limit:1})).view;
    await history('undo');
    await history('redo');
    assert.equal((await status()).revision, initial.revision);
    assert.equal((await status()).dirty, false);
    const command = { kind: 'sheet.setCell', sheet: second, cell: 'B4' };
    await edit(initial.revision, { ...command, value: 12 });
    assert.equal((await read()).document.revision, initial.revision);
    await edit(initial.revision, { ...command, value: 15 });
    const firstEdit = await status();
    assert.equal(firstEdit.revision, initial.revision + 1);
    assert.equal(firstEdit.dirty, true);
    await history('undo');
    const afterUndo = await status();
    assert.equal(afterUndo.revision, firstEdit.revision + 1);
    assert.equal(afterUndo.dirty, false);
    assert.equal(afterUndo.canRedo, true);
    await assert.rejects(read({scope:'overview',limit:1,cursor:older.nextCursor}),/重新读取第一页/u);
    assert.equal((await cell(second,'B4')).view.cell.value,12);
    await assert.rejects(edit(firstEdit.revision, { ...command, value: 20 }), /读取当前文档版本/u);
    await edit(afterUndo.revision, { ...command, value: 20 });
    const replacement = await status();
    assert.equal(replacement.revision, afterUndo.revision + 1);
    assert.equal(replacement.canRedo, false);
    assert.equal(replacement.dirty, true);
    await history('redo');
    assert.equal((await status()).revision, replacement.revision);
    assert.equal((await cell(second, 'B4')).view.cell.value, 20);
    await reopen('xlsx-05-agent-replacement-branch-reopened.xlsx');
    assert.equal((await cell(second, 'B4')).view.cell.value, 20);
    assert.equal((await cell(first, 'C4')).view.cell.value, 63);
  });
});

test('XLSX-K-015/016/156 retries repeat the receipt, never the insertion', async () => {
  await workbook('xlsx-05-formula-references-and-errors.xlsx', async ({invoke,read,cell,path,original}) => {
    const {document,view} = await read({scope:'overview',limit:1});
    const edit = { revision:document.revision, requestId:'rows-5', command:{
      kind:'sheet.insertRows',sheetId:second,beforeRow:5,count:3,
    } };
    const prior = (await cell(second,'B5')).view.cell.value;
    await assert.rejects(invoke('document_edit',{command:edit.command}),/revision/u);
    const committed = await invoke('document_edit',edit);
    const retry = await invoke('document_edit',edit);
    assert.equal(retry.replayed,true);
    assert.equal(retry.revision,committed.revision);
    assert.equal(retry.currentRevision,committed.revision);
    assert.equal((await cell(second,'B8')).view.cell.value,prior);
    await assert.rejects(invoke('document_edit',{...edit,command:{...edit.command,count:2}}),/requestId/u);
    await assert.rejects(read({scope:'overview',limit:1,cursor:view.nextCursor}),/重新读取第一页/u);
    const saved = await invoke('document_read',{id:undefined,path,xlsx:{scope:'overview',limit:1}});
    const next = await invoke('document_read',{id:undefined,path,xlsx:{
      scope:'overview',limit:1,cursor:saved.content.xlsx.nextCursor,
    }});
    assert.equal(next.content.xlsx.items[0].id,second);
    await assert.rejects(read({scope:'overview',limit:1,cursor:saved.content.xlsx.nextCursor}),/重新读取第一页/u);
    assert.deepEqual(readFileSync(path),original);
    const oldPath = {id:undefined,path,xlsx:{scope:'overview',limit:1,cursor:saved.content.xlsx.nextCursor}};
    const secondPath=join(path,'..','another.xlsx');
    copyFileSync(path,secondPath);
    await assert.rejects(invoke('document_read',{...oldPath,path:secondPath}),/重新读取第一页/u);
    copyFileSync(join(fixtureDir,'xlsx-04-tables-validation-review.xlsx'),path);
    await assert.rejects(invoke('document_read',oldPath),/重新读取第一页/u);
    assert.equal((await cell(second,'B8')).view.cell.value,prior);
    const revised = await invoke('document_edit',{revision:committed.revision,command:{
      kind:'sheet.setCell',sheet:second,cell:'B5',value:99,
    }});
    const delayed = await invoke('document_edit',edit);
    assert.equal(delayed.revision,committed.revision);
    assert.equal(delayed.currentRevision,revised.revision);
    assert.equal((await cell(second,'B5')).view.cell.value,99);
  });
});

test('XLSX-K-155 failed and cached formulas are visible in AST cell, range and search results',async () => {
  await workbook('xlsx-05-formula-references-and-errors.xlsx',async ({read,cell,edit})=>{
    const {document} = await read();
    await edit(document.revision,{kind:'document.batch',commands:[
      {kind:'sheet.setCell',sheet:first,cell:'Z1',value:33,formula:{kind:'normal',text:'_xlfn.NOLOCAL(22)'}},
      {kind:'sheet.setCell',sheet:first,cell:'Z2',value:null,formula:{kind:'normal',text:'Z1+2'}},
      {kind:'sheet.setCell',sheet:first,cell:'Z3',value:null,formula:{kind:'normal',text:'1/0'}},
    ]});
    const single = await cell(first,'Z1');
    assert.equal(single.view.cell.calculationIssue.state,'cached');
    assert.equal(single.view.cell.value,33);
    const area = await read({scope:'range',sheetId:first,range:'Z1:Z3'});
    assert.deepEqual(area.view.items[0].calculationIssue,single.view.cell.calculationIssue);
    assert.equal(area.view.items[1].calculationIssue.state,'pending');
    assert.equal(area.view.items[2].value,'#DIV/0!');
    assert.equal(area.view.items[2].calculationIssue,undefined);
    const hits = await read({scope:'search',sheetId:first,query:'NOLOCAL',target:'formula'});
    assert.deepEqual(hits.view.items[0].calculationIssue,single.view.cell.calculationIssue);
    assert.equal(hits.document.revision,single.document.revision);
    const issues=await read({scope:'diagnostics',sheetId:first});
    assert.ok(issues.view.items.some(item=>item.cell==='Z1' && item.state==='cached'));
    assert.ok(issues.view.items.some(item=>item.cell==='Z2' && item.state==='pending'));
    assert.equal(issues.document.revision,single.document.revision);
  });
});
