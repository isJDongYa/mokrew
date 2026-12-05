import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';

const test1 = resolve(process.argv[2] ?? '../../test_echo_code/test1');
const output = process.argv[3] && resolve(process.argv[3]);
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const load = relative => import(pathToFileURL(join(tree, 'node_modules/@mokrew', relative)));
const [
  { readOoxmlArchive },
  { parseXlsxWorkbookAst },
  { editXlsxSourceParts },
  { applyXlsxCommand },
  { compileXlsxArchive },
  { createXlsxDocumentSession },
] = await Promise.all([
  load('document/dist/opc/opc/package.js'),
  load('growth.document.xlsx/dist/engine/xlsxRuntime/parser/workbook.js'),
  load('growth.document.xlsx/dist/engine/xlsxRuntime/editor/sourceTransaction.js'),
  load('growth.document.xlsx/dist/engine/xlsxRuntime/spreadsheet/commandProtocol.js'),
  load('growth.document.xlsx/dist/engine/xlsxRuntime/compiler/package.js'),
  load('growth.document.xlsx/dist/engine/xlsxRuntime/session.js'),
]);

const fixture = name => join(test1, '__echoink_document_fixtures__', 'xlsx', name);
const changedArchiveParts = (before, after) => [...new Set([...before.keys(), ...after.keys()])]
  .filter(path => !before.has(path) || !after.has(path) || !Buffer.from(before.get(path)).equals(after.get(path))).sort();
const external = 'https://example.invalid/checklists/ast?kind=workbook&phase=save#cell';
const sourceFiles = {
  transitional: 'xlsx-111-links-and-file-attachment.xlsx',
  strict: 'xlsx-36-strict-gate-ledger.xlsx',
};

for (const [family, name] of Object.entries(sourceFiles)) {
  test(family + ' source edit changes the native worksheet and relationship AST before byte compilation', () => {
    const path = fixture(name);
    const original = readFileSync(path);
    const parts = readOoxmlArchive(original);
    const ast = parseXlsxWorkbookAst(parts, path);
    assert.equal(ast.source.family, family);
    const sheet = ast.workbook.sheets.find(item => item.kind === 'worksheet');
    const preceding = ast.source.xmlParts.get(sheet.partPath);
    const command = { kind: 'sheet.setHyperlink', sheetId: sheet.id, range: 'A3', target: external, tooltip: 'Release receipt' };
    const edited = editXlsxSourceParts(ast.source.xmlParts, parts, archive => applyXlsxCommand(archive, command));
    const relationship = edited.changedParts.find(part => part.endsWith('.rels'));
    assert.ok(relationship);
    assert.ok(edited.changedParts.includes(sheet.partPath));
    assert.equal(preceding.modified, false);
    assert.equal(edited.xmlParts.get(sheet.partPath).modified, true);
    assert.equal(edited.xmlParts.get(relationship).modified, true);
    assert.notEqual(edited.xmlParts.get(sheet.partPath), preceding);
    assert.deepEqual(edited.entries.get(sheet.partPath), parts.get(sheet.partPath));
    assert.deepEqual(edited.entries.get(relationship), parts.get(relationship));
    assert.deepEqual(readFileSync(path), original);

    const staged = parseXlsxWorkbookAst(edited.entries, path, {}, edited.xmlParts);
    assert.equal(staged.source.xmlParts.get(sheet.partPath), edited.xmlParts.get(sheet.partPath));
    assert.ok(staged.source.relationships.some(item => item.target === external && item.mode === 'External'));
    assert.equal(staged.worksheets.get(sheet.id).hyperlinks.find(item => item.reference === 'A3').target, external);
    const saved = compileXlsxArchive(staged, edited.entries);
    const written = readOoxmlArchive(saved);
    for (const [part, bytes] of parts) {
      if (!edited.changedParts.includes(part)) assert.deepEqual(written.get(part), bytes, part);
    }
    const reopened = createXlsxDocumentSession(path, saved);
    assert.equal(reopened.ast().source.family, family);
    assert.equal(reopened.ast().worksheets.get(sheet.id).hyperlinks.find(item => item.reference === 'A3').target, external);
    assert.equal(reopened.ast().source.relationships.find(item => item.target === external).mode, 'External');
    if (output) {
      mkdirSync(output, { recursive: true });
      writeFileSync(join(output, family + '-source-ast-reopened.xlsx'), saved);
    }
  });
}

test('source AST edits, rollback, undo and redo share a native workbook revision', () => {
  const path = fixture('xlsx-85-native-sheet-operations.xlsx');
  const original = readFileSync(path);
  const workbook = createXlsxDocumentSession(path, original);
  const source = workbook.ast();
  const initial = source.workbook.sheets.find(sheet => sheet.kind === 'worksheet');
  const renamed = { kind: 'workbook.renameSheet', sheetId: initial.id, name: 'Intake observations' };

  assert.throws(() => workbook.apply({ kind: 'document.batch', commands: [
    renamed,
    { kind: 'sheet.setHyperlink', sheetId: initial.id, range: 'A3', target: 'javascript:blocked()' },
  ] }), /blocked or unsafe/u);
  assert.equal(workbook.ast(), source);
  assert.equal(workbook.state().revision, 0);
  assert.deepEqual(workbook.serialize(), original);

  const result = workbook.apply({ kind: 'document.batch', commands: [
    renamed,
    { kind: 'sheet.setHyperlink', sheetId: initial.id, range: 'A3', target: external },
  ] });
  const edited = workbook.ast();
  assert.ok(result.changedParts.includes(source.source.workbookPart));
  assert.equal(edited.workbook.sheets.find(sheet => sheet.id === initial.id).name, renamed.name);
  assert.equal(edited.source.xmlParts.get(source.source.workbookPart).modified, true);
  assert.notEqual(edited.source.xmlParts.get(source.source.workbookPart), source.source.xmlParts.get(source.source.workbookPart));
  assert.equal(workbook.state().legacyFallbackCount, 0);
  assert.deepEqual(readFileSync(path), original);
  assert.equal(workbook.undo(), true);
  assert.equal(workbook.ast(), source);
  assert.equal(workbook.redo(), true);
  assert.equal(workbook.ast(), edited);
  const reopened = createXlsxDocumentSession(path, workbook.save());
  assert.equal(reopened.ast().workbook.sheets.find(sheet => sheet.id === initial.id).name, renamed.name);
  assert.equal(reopened.ast().worksheets.get(initial.id).hyperlinks.find(item => item.reference === 'A3').target, external);
});

test('copying an already edited worksheet forks its source AST before any new sheet bytes exist', () => {
  const path = fixture('xlsx-85-native-sheet-operations.xlsx');
  const parts = readOoxmlArchive(readFileSync(path));
  const original = parseXlsxWorkbookAst(parts, path);
  const source = original.workbook.sheets.find(sheet => sheet.kind === 'worksheet');
  const copyName = 'Native sheet snapshot';
  const edited = editXlsxSourceParts(original.source.xmlParts, parts, archive => {
    applyXlsxCommand(archive, { kind: 'sheet.setTabColor', sheetId: source.id, rgb: 'FF087F77' });
    applyXlsxCommand(archive, { kind: 'workbook.copySheet', sheetId: source.id, name: copyName });
  });
  const ast = parseXlsxWorkbookAst(edited.entries, path, {}, edited.xmlParts);
  const copy = ast.workbook.sheets.find(sheet => sheet.name === copyName);
  assert.ok(copy && copy.id !== source.id && copy.partPath !== source.partPath);
  assert.equal(edited.entries.has(copy.partPath), false);
  assert.equal(edited.xmlParts.get(copy.partPath).modified, true);
  assert.equal(edited.xmlParts.get(source.partPath).modified, true);
  assert.notEqual(edited.xmlParts.get(copy.partPath).tree, edited.xmlParts.get(source.partPath).tree);
  assert.equal(ast.worksheets.get(copy.id).properties.tabColor.rgb, 'FF087F77');
  assert.notEqual(ast.worksheets.get(copy.id).tables[0].displayName, ast.worksheets.get(source.id).tables[0].displayName);
  const saved = compileXlsxArchive(ast, edited.entries);
  const reopened = createXlsxDocumentSession(path, saved);
  assert.equal(reopened.ast().worksheets.get(copy.id).properties.tabColor.rgb, 'FF087F77');
  assert.equal(reopened.ast().workbook.sheets.find(sheet => sheet.id === copy.id).name, copyName);
});

test('XLSX-C004 XLSX-C014 XLSX-C015 records the exact compiled parts when a sheet and dependent resources are added and deleted', () => {
  const path = fixture('xlsx-85-native-sheet-operations.xlsx');
  const original = readFileSync(path);
  const workbook = createXlsxDocumentSession(path, original);
  const source = workbook.ast().workbook.sheets[0];
  const name = 'Detached field copy';
  const copied = workbook.apply({ kind: 'workbook.copySheet', sheetId: source.id, name });
  const sourceParts = readOoxmlArchive(original);
  const additional = workbook.save();
  const addedParts = readOoxmlArchive(additional);
  assert.deepEqual(copied.changedParts, changedArchiveParts(sourceParts, addedParts));
  const reopened = createXlsxDocumentSession(path, additional);
  const sheet = reopened.ast().workbook.sheets.find(sheet => sheet.name === name);
  assert.ok(sheet && sheet.id !== source.id);
  const newSheet = reopened.ast().worksheets.get(sheet.id);
  assert.equal(newSheet.cells.find(cell => cell.reference === 'B5').content.value, 30);
  assert.equal(newSheet.tables.length, 1);
  assert.ok(reopened.ast().source.relationships.some(relation => relation.resolved === sheet.partPath));
  assert.ok(reopened.ast().source.parts.some(part => part.path === sheet.partPath && part.contentType.endsWith('.worksheet+xml')));

  const deleted = reopened.apply({ kind: 'workbook.deleteSheet', sheetId: sheet.id });
  const removal = reopened.save();
  const removedParts = readOoxmlArchive(removal);
  assert.deepEqual(deleted.changedParts, changedArchiveParts(addedParts, removedParts));
  for (const part of addedParts.keys()) if (!sourceParts.has(part)) assert.equal(removedParts.has(part), false, part);
  const final = createXlsxDocumentSession(path, removal).ast();
  assert.equal(final.workbook.sheets.some(sheet => sheet.name === name), false);
  assert.equal(final.source.relationships.some(relation => relation.resolved === sheet.partPath), false);
  assert.equal(final.source.parts.some(part => part.path === sheet.partPath), false);
  assert.deepEqual(readFileSync(path), original);
  if (output) {
    mkdirSync(output, { recursive: true });
    writeFileSync(join(output, 'xlsx-85-native-opc-added-copy.xlsx'), additional);
    writeFileSync(join(output, 'xlsx-85-native-opc-removed-copy.xlsx'), removal);
  }
});

test('XLSX-C005 resynchronizes cross-sheet formulas, local names and calc-chain registrations from the edited sheet', () => {
  const path = fixture('xlsx-66-native-ledger-writeback.xlsx');
  const original = readFileSync(path);
  const workbook = createXlsxDocumentSession(path, original);
  const [source, target] = workbook.ast().workbook.sheets;
  const calculation = workbook.ast().workbook.calculationChain.partPath;
  const rename = workbook.apply({ kind: 'workbook.renameSheet', sheetId: source.id, name: 'Calibration Log' });
  assert.deepEqual(rename.changedParts, [
    '[Content_Types].xml', 'xl/_rels/workbook.xml.rels', calculation, 'xl/workbook.xml', target.partPath,
  ]);
  const shift = workbook.apply({ kind: 'sheet.insertRows', sheetId: source.id, beforeRow: 3, count: 1 });
  assert.deepEqual(shift.changedParts, ['xl/workbook.xml', source.partPath, target.partPath]);
  const readDependent = ast => ast.worksheets.get(target.id).cells.find(cell => cell.reference === 'B4');
  assert.equal(readDependent(workbook.ast()).content.value, 287, 'manual calculation retains the prior cache until requested');
  const recalculated = workbook.apply({ kind: 'workbook.recalculate' });
  assert.ok(recalculated.changedParts.includes(target.partPath));
  const written = workbook.save();
  const reopened = createXlsxDocumentSession(path, written).ast();
  const localName = reopened.workbook.definedNames.find(item => item.name === 'AnchorOnField');
  assert.deepEqual([localName.scope.sheetId, localName.formula], [source.id, '$A$4']);
  const dependent = readDependent(reopened);
  assert.equal(dependent.formula.text, "SUM(B2:B3)+'Calibration Log'!I4");
  assert.equal(dependent.content.value, 279);
  assert.equal(reopened.workbook.calculationChain, undefined);
  assert.equal(reopened.source.relationships.some(item => item.resolved === calculation), false);
  assert.equal(reopened.source.parts.some(part => part.path === calculation), false);
  assert.equal(readOoxmlArchive(written).has(calculation), false);
  if (output) {
    mkdirSync(output, { recursive: true });
    writeFileSync(join(output, 'xlsx-66-native-opc-dependent-writeback.xlsx'), written);
  }
});

test('XLSX-P090 preserves the authored dimension when coordinates stay unchanged and rebuilds it when the grid grows', () => {
  const path = fixture('xlsx-134-sparse-authored-dimension.xlsx');
  const original = readFileSync(path);
  const open = bytes => createXlsxDocumentSession(path, bytes);
  const workbook = open(original);
  const sheet = workbook.ast().workbook.sheets[0];
  const model = session => session.ast().worksheets.get(sheet.id);
  const cell = (session, ref) => model(session).cells.find(cell => cell.reference === ref);
  const last = 'XFD1048576';
  assert.equal(model(workbook).dimension.reference, 'A1:F30');
  assert.equal(cell(workbook, last).content.value.text, 'SPARSE END / XFD1048576');
  assert.equal(workbook.preview().workbook.sheets[0].maxRow, 1048576);
  assert.equal(workbook.preview().workbook.sheets[0].maxColumn, 16384);
  workbook.apply({ kind: 'sheet.setCell', sheet: sheet.id, cell: 'A4', value: 'Existing location' });
  const valueOnly = workbook.save();
  const reopened = open(valueOnly);
  assert.equal(model(reopened).dimension.reference, 'A1:F30');
  assert.equal(cell(reopened, 'A4').content.value.text, 'Existing location');
  assert.equal(cell(reopened, last).content.value.text, 'SPARSE END / XFD1048576');

  assert.equal(cell(reopened, 'H30'), undefined);
  reopened.apply({ kind: 'sheet.setCell', sheet: sheet.id, cell: 'H30', value: 68 });
  const withNewCoordinate = reopened.save();
  const expanded = open(withNewCoordinate);
  assert.equal(model(expanded).dimension.reference, 'A1:XFD1048576');
  assert.equal(cell(expanded, 'H30').content.value, 68);
  assert.equal(cell(expanded, last).content.value.text, 'SPARSE END / XFD1048576');
  assert.deepEqual(readFileSync(path), original);
  if (output) {
    mkdirSync(output, { recursive: true });
    writeFileSync(join(output, 'xlsx-134-dimension-value-edit.xlsx'), valueOnly);
    writeFileSync(join(output, 'xlsx-134-dimension-coordinate-edit.xlsx'), withNewCoordinate);
  }
});

test('registered source operations report the actual cell and table identities', () => {
  const path = fixture('xlsx-85-native-sheet-operations.xlsx');
  const workbook = createXlsxDocumentSession(path, readFileSync(path));
  const sheet = [...workbook.ast().worksheets.values()].find(item => item.tables.length);
  const [table] = sheet.tables;
  const cell = workbook.apply({ kind: 'sheet.setCellProperties', sheetId: sheet.id, cell: 'A3', phonetic: true });
  assert.deepEqual(cell.changedNodeIds, ['xlsx:cell:' + sheet.id + ':A3']);
  const deletion = workbook.apply({ kind: 'sheet.deleteTable', sheetId: sheet.id, tableId: table.id });
  assert.deepEqual(deletion.changedNodeIds, ['xlsx:' + table.id]);
  assert.ok(deletion.changedParts.includes(table.partPath));
  assert.equal(workbook.state().legacyFallbackCount, 0);
  const reopened = createXlsxDocumentSession(path, workbook.save());
  assert.equal(reopened.ast().worksheets.get(sheet.id).tables.some(item => item.id === table.id), false);
});

test('XLSX-E510 a new edit after undo replaces the redo branch and stays dirty until saved', () => {
  const path = fixture('xlsx-66-native-ledger-writeback.xlsx');
  const input = readFileSync(path);
  const workbook = createXlsxDocumentSession(path, input);
  const [sheet] = workbook.ast().workbook.sheets;
  const edit = (cell, value) => workbook.apply({ kind: 'sheet.setCell', sheet: sheet.id, cell, value });
  const content = (session, cell) => session.ast().worksheets.get(sheet.id).cells.find(item => item.reference === cell).content;
  edit('A2', 'Retained calibration label');
  edit('A3', 'Discarded calibration label');
  const priorSave = workbook.save();
  assert.equal(workbook.state().dirty, false);
  assert.equal(workbook.undo(), true);
  assert.equal(workbook.state().canRedo, true);
  edit('A3', 'Replacement calibration label');
  assert.equal(workbook.state().canRedo, false);
  assert.equal(workbook.redo(), false);
  assert.equal(workbook.state().dirty, true);
  assert.deepEqual(readFileSync(path), input);
  const finalSave = workbook.save();
  assert.notDeepEqual(finalSave, priorSave);
  assert.equal(workbook.state().dirty, false);
  const reopened = createXlsxDocumentSession(path, finalSave);
  const text = (session, reference) => {
    const cell = content(session, reference);
    return [cell.kind, cell.value.text];
  };
  assert.deepEqual(text(reopened, 'A2'), ['inlineString', 'Retained calibration label']);
  assert.deepEqual(text(reopened, 'A3'), ['inlineString', 'Replacement calibration label']);
  assert.deepEqual(text(createXlsxDocumentSession(path, priorSave), 'A3'), ['inlineString', 'Discarded calibration label']);
});

test('XLSX-E511 identical scalar and formula input preserve the original version and source bytes', () => {
  const path = fixture('xlsx-05-formula-references-and-errors.xlsx');
  const original = readFileSync(path);
  const workbook = createXlsxDocumentSession(path, original);
  const source = workbook.ast();
  const [report, inputs] = source.workbook.sheets;
  const numeric = source.worksheets.get(inputs.id).cells.find(cell => cell.reference === 'B4');
  const authoredFormula = source.worksheets.get(report.id).cells.find(cell => cell.reference === 'C4');
  assert.equal(numeric.content.value, 12);
  assert.equal(numeric.content.lexical, '12');
  const commands = [
    { kind: 'sheet.setCell', sheet: inputs.id, cell: 'B4', value: 12 },
    { kind: 'sheet.setCell', sheet: report.id, cell: 'C4', value: null,
      formula: { kind: 'normal', text: authoredFormula.formula.text } },
    { kind: 'workbook.renameSheet', sheetId: report.id, name: report.name },
  ];
  for (const command of commands) {
    assert.equal(workbook.apply(command).changed, false);
    assert.equal(workbook.state().revision, 0);
    assert.equal(workbook.state().dirty, false);
    assert.equal(workbook.ast(), source);
  }
  assert.deepEqual(workbook.save(), original);
  workbook.apply({ kind: 'workbook.setCalculation', mode: 'manual' });
  assert.equal(workbook.apply({ ...commands[1], value: 123 }).changed, true,
    'explicitly changing a formula cache still changes the AST');
  assert.equal(workbook.ast().worksheets.get(report.id).cells.find(cell => cell.reference === 'C4').content.value, 123);
});

test('XLSX-E514 editing a formula updates only its cell and the affected dependent results', () => {
  const path = fixture('xlsx-05-formula-references-and-errors.xlsx');
  const original = readFileSync(path);
  const workbook = createXlsxDocumentSession(path, original);
  const source = workbook.ast();
  const [report, inputs] = source.workbook.sheets;
  const cells = (ast, sheet) => new Map(ast.worksheets.get(sheet.id).cells.map(cell => [cell.reference, cell]));
  const before = cells(source, report);
  const result = workbook.apply({ kind: 'sheet.setCell', sheet: report.id, cell: 'C4', value: null,
    formula: { kind: 'normal', text: 'SUM(Inputs!B4:B6)+1' } });
  const pending = cells(workbook.ast(), report);
  assert.deepEqual(result.changedNodeIds, ['xlsx:cell:' + report.id + ':C4','xlsx:cell:' + report.id + ':C7']);
  assert.equal(pending.get('C4').formula.text, 'SUM(Inputs!B4:B6)+1');
  assert.equal(pending.get('C4').content.value, 56);
  assert.deepEqual(pending.get('C7').formula, before.get('C7').formula);
  assert.equal(pending.get('C7').content.value, 'Check');
  for (const [reference, originalCell] of before) {
    if (!['C4', 'C7'].includes(reference)) assert.equal(pending.get(reference), originalCell, reference);
  }
  assert.equal(workbook.ast().worksheets.get(inputs.id), source.worksheets.get(inputs.id));
  assert.deepEqual(readFileSync(path), original);
  const saved = workbook.save();
  assert.deepEqual(readOoxmlArchive(saved).get(inputs.partPath), readOoxmlArchive(original).get(inputs.partPath));
  const reopened = cells(createXlsxDocumentSession(path, saved).ast(), report);
  assert.equal(reopened.get('C4').formula.text, pending.get('C4').formula.text);
  assert.equal(reopened.get('C4').content.value, 56);
  assert.equal(reopened.get('C7').content.value, 'Check');
});

test('XLSX-A013 the source AST and compiler detect a retained relationship to a deleted drawing resource', () => {
  const path = fixture('xlsx-85-native-sheet-operations.xlsx');
  const bytes = readFileSync(path);
  const resources = readOoxmlArchive(bytes);
  const source = parseXlsxWorkbookAst(resources, path);
  const relationship = source.source.relationships.find(item => item.type.endsWith('/image'));
  assert.ok(relationship && relationship.mode === 'Internal' && resources.has(relationship.resolved));
  const draft = editXlsxSourceParts(source.source.xmlParts, resources, entries => entries.delete(relationship.resolved));
  const broken = parseXlsxWorkbookAst(draft.entries, path, {}, draft.xmlParts);
  const issue = broken.source.diagnostics.find(item => item.source === relationship.source && item.id === relationship.id);
  assert.equal(issue.issue, 'missing-target');
  assert.equal(issue.resolved, relationship.resolved);
  assert.ok(issue.sourceSpan.end > issue.sourceSpan.start);
  assert.throws(() => compileXlsxArchive(broken, draft.entries), /dangling|missing|not found/u);
  assert.deepEqual(readFileSync(path), bytes);
});

test('XLSX-E517 a native cell style edit preserves the styles of every cell outside the selection', () => {
  const path = fixture('xlsx-48-coating-register-styles.xlsx');
  const original = readFileSync(path);
  const workbook = createXlsxDocumentSession(path, original);
  const [sheet] = workbook.ast().workbook.sheets;
  const presentations = session => session.ast().worksheets.get(sheet.id).cellPresentations;
  const before = presentations(workbook);
  const bold = before.get('B9').resolvedStyle.font.bold;
  const receipt = workbook.apply({ kind: 'sheet.setRangeStyle', sheetId: sheet.id, range: 'B9',
    style: { font: { bold: !bold } } });
  assert.deepEqual(receipt.changedNodeIds, ['xlsx:range-format:' + sheet.id + ':B9']);
  const pending = presentations(workbook);
  assert.equal(pending.get('B9').resolvedStyle.font.bold, !bold);
  const changed = [...before.keys()].filter(reference =>
    JSON.stringify(pending.get(reference)?.resolvedStyle) !== JSON.stringify(before.get(reference)?.resolvedStyle));
  assert.deepEqual(changed, ['B9']);
  assert.deepEqual(readFileSync(path), original);
  const saved = workbook.save();
  const reopened = presentations(createXlsxDocumentSession(path, saved));
  for (const [reference, presentation] of pending) {
    assert.deepEqual(reopened.get(reference).resolvedStyle, presentation.resolvedStyle, reference);
  }
});

test('XLSX-E520 undo restores the shared string references and their original table bytes', () => {
  const path = fixture('xlsx-66-native-ledger-writeback.xlsx');
  const original = readFileSync(path);
  const workbook = createXlsxDocumentSession(path, original);
  const savedState = workbook.ast();
  const [sheet] = savedState.workbook.sheets;
  const label = reference => workbook.ast().worksheets.get(sheet.id).cells.find(cell => cell.reference === reference).content;
  const shared = { kind: 'sharedString', index: 0 };
  assert.deepEqual([label('A2'), label('A3')], [shared, shared]);
  workbook.apply({ kind: 'sheet.setCell', sheet: sheet.id, cell: 'A2', value: 'Independent calibration label' });
  assert.equal(label('A2').kind, 'inlineString');
  assert.deepEqual(label('A3'), shared);
  assert.equal(workbook.undo(), true);
  assert.deepEqual([label('A2'), label('A3')], [shared, shared]);
  assert.equal(workbook.ast().sharedStrings, savedState.sharedStrings);
  assert.deepEqual(workbook.serialize(), original);
});
