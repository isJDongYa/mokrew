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
