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
import { tree } from './document-check.mjs';
import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, mkdtempSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { unzipSync } from 'fflate';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
const artifacts = resolve(process.argv[3] ?? 'dist/test-results/xlsx-package');
const { RunningTree } = await import(pathToFileURL(join(tree,'node_modules/@mokrew/tree/dist/startup.js')).href);
const { readOoxmlArchive } = await import(pathToFileURL(join(tree,'node_modules/@mokrew/document/dist/opc/opc/package.js')).href);
const positive = 'xlsx-36-canal-intake-ledger.xlsx';
const strict = 'xlsx-36-strict-gate-ledger.xlsx';
const workbookPart = 'records/workbook.xml';
const sheetPart = 'xl/worksheets/sheet1.xml';
const secondPart = 'xl/worksheets/sheet2.xml';
const archivePart = 'survey/archive-note.xml';
const bins = 'survey/calibration.rpt';
const external = 'https://example.invalid/gauges/%41?station=NR%2D061#record-4';
const originalRelative = '../XL/Worksheets/%73HEET1.xml';
const positiveNames = [positive, strict, ...['xltx', 'xlsm', 'xltm'].map(kind => `xlsx-36-survey-register.${kind}`)];

async function runtimeSample(run) {
  const root = realpathSync(mkdtempSync(join(tmpdir(), 'mokrew-xlsx36-')));
  const previous = process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(root, 'home');
  const runtime = new RunningTree(join(root, 'runtime'));
  try {
    const workspace = await runtime.dispatch('workspace.add', { path: root, name: 'Intake package acceptance' });
    const call = (action, args) => runtime.dispatch(action, { workspace: workspace.id, homeWorkspace: workspace.id, ...args });
    const open = name => call('document.open', { path: join(root, name) });
    const packageView = async (id, request) => (await call('document.preview', { id, view: 'workbook-package', ...request })).content;
    const grid = (id, sheet) => call('document.preview', { id, sheet, view: 'grid', rowStart: 4, rowCount: 6, columnStart: 1, columnCount: 4 });
    await run({ root, call, open, packageView, grid });
  } finally {
    await runtime.close();
    if (previous === undefined) delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR = previous;
    rmSync(root, { recursive: true, force: true });
  }
}

const good = 'XLSX-P001 P002 P003 P005 P006 P007 P008 P009 P013 P014 P033 P035 P036 P037 P038 P040 P041 P044 P054 P055 P056 P057 E031 E319 E322 E324 V008';
test(good + ' workbook OPC identity and real cell round-trips', async () => runtimeSample(async ({ root, call, open, packageView, grid }) => {
  mkdirSync(artifacts, { recursive: true });
  for (const name of positiveNames) {
    const file = join(root, name);
    copyFileSync(join(fixtures, name), file);
    const initial = readFileSync(file);
    const original = readOoxmlArchive(initial);
    const { id } = await open(name);
    const book = await packageView(id);
    const kind = name.split('.').at(-1);
    assert.deepEqual([book.identity, book.family, book.workbook, book.working],
      [kind, name === strict ? 'strict' : 'transitional', workbookPart, false]);
    assert.equal(book.properties.title, 'Canal Intake Survey');
    assert.equal(book.properties.creator, 'Harbor Engineering');
    assert.deepEqual(book.thumbnails, ['docProps/thumbnail.png']);
    assert.equal(book.issues, 1);
    const thumbnail = (await packageView(id, { section: 'relationships', query: 'rSurveyThumbnail' })).rows[0];
    assert.equal(thumbnail.type, 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail');
    assert.equal(thumbnail.source, '');
    assert.equal(thumbnail.part, '_rels/.rels');
    const internal = (await packageView(id, { section: 'relationships', query: originalRelative })).rows[0];
    assert.deepEqual([internal.source, internal.target, internal.resolved, internal.mode], [workbookPart, originalRelative, sheetPart, 'Internal']);
    const remote = (await packageView(id, { section: 'relationships', query: 'rSurveyRemote' })).rows[0];
    assert.deepEqual([remote.source, remote.target, remote.resolved, remote.mode], [sheetPart, external, external, 'External']);
    const malformed = (await packageView(id, { section: 'relationships', query: 'rSurveyUriDiagnostic' })).rows[0];
    assert.deepEqual([malformed.target, malformed.issue], ['https://example.invalid/gauges/%ZZ', 'invalid-uri']);
    const parts = (await packageView(id, { section: 'parts' })).rows;
    assert.deepEqual(parts.find(row => row.path === archivePart),
      { path: archivePart, contentType: 'application/xml', bytes: original.get(archivePart).length, declaration: 'Default', incoming: 0 });
    assert.equal(parts.find(row => row.path === workbookPart).declaration, 'Override');
    assert.equal(parts.find(row => row.path === sheetPart).declaration, 'Override');
    assert.equal(parts.find(row => row.path === bins).declaration, 'Default');
    const zip = (await packageView(id, { section: 'zip' })).rows;
    assert.equal(zip.find(row => row.part === workbookPart).compression, 0);
    assert.ok(zip.find(row => row.part === workbookPart).crc32 > 0);
    if (name === positive) assert.deepEqual(zip.filter(row => row.part === sheetPart).map(row => [row.piece, row.last, row.compression]), [[0, false, 8], [1, true, 0]]);
    const workbench = (await call('document.preview', { id, view: 'workbench' })).content.workbook;
    const ledger = workbench.sheets.find(row => row.name === 'Intake Ledger');
    assert.ok(ledger);
    assert.ok((await grid(id, ledger.id)).content.rows.some(row => row.cells.some(cell => JSON.stringify(cell).includes('Tide gauge'))));
    await call('document.mode', { id, edit: true });
    const copy = join(root, name.replace('36-', '36-unchanged-'));
    await call('document.save', { id, path: copy });
    assert.deepEqual(readFileSync(copy), initial);
    await call('document.discard', { id });
    const editId = (await open(name)).id;
    await call('document.mode', { id: editId, edit: true });
    await call('document.command', { id: editId, command: { kind: 'sheet.setCell', sheet: ledger.id, cell: 'B5', value: 21 } });
    assert.equal((await packageView(editId)).working, true);
    await call('document.save', { id: editId });
    const edited = readOoxmlArchive(readFileSync(file));
    assert.equal(edited.size, original.size);
    assert.ok(!Buffer.from(edited.get(sheetPart)).equals(Buffer.from(original.get(sheetPart))));
    for (const part of [secondPart, archivePart, bins, 'docProps/thumbnail.png', 'docProps/core.xml', '_rels/.rels', '[Content_Types].xml']) {
      assert.ok(Buffer.from(edited.get(part)).equals(Buffer.from(original.get(part))), part);
    }
    await call('document.discard', { id: editId });
    const reopened = (await open(name)).id;
    assert.notEqual(reopened, editId);
    const after = await packageView(reopened);
    assert.deepEqual([after.identity, after.family], [kind, book.family]);
    const displayed = (await grid(reopened, ledger.id)).content.rows;
    const findValue = address => displayed.flatMap(row => row.cells).find(cell => (cell.reference ?? cell.address ?? cell.ref) === address);
    assert.equal(findValue('B5').rawValue, '21');
    copyFileSync(file, join(artifacts, name.replace('36-', '36-native-reopened-')));
  }
}));

const failures = {
  'missing-zip-magic': /OOXML ZIP 文件签名/u,
  'incorrect-main-content-type': /workbook content type is invalid/u,
  'renamed-xls': /旧版 XLS 二进制/u,
  'renamed-xlsb': /workbook\.bin.*XLSB 二进制/u,
  'case-alias': /Duplicate OPC part after URI normalization/u,
  'normalized-alias': /Duplicate OPC part after URI normalization/u,
  'dot-path': /Unsafe OPC part name.*\.\./u,
  'empty-segment': /Unsafe OPC part name.*\/\//u,
  'escaped-path': /Unsafe OPC part name.*%2f/u,
  'bad-percent': /invalid percent encoding.*%ZZ/u,
  'missing-sheet': /worksheet Intake Ledger relationship target is missing.*absent\.xml/u,
  'duplicate-default': /Duplicate OPC Default content type: rpt/u,
  'duplicate-override': /Duplicate OPC Override content type/u,
  'duplicate-relationship-id': /Duplicate relationship Id rSurveyCore in _rels\/\.rels/u,
  'reserved-rels-path': /Invalid OPC relationship part name: invalid\/rels\.xml\.rels/u,
  crc: /ZIP checksum.*xl\/worksheets\/sheet1\.xml/u,
  'missing-last-piece': /OOXML interleaved sequence is incomplete for xl\/worksheets\/sheet1\.xml: missing last piece after index 1$/u,
  'part-size': /OOXML part size limit exceeded for xl\/worksheets\/sheet1\.xml/u,
  'deep-sheet-xml': /OOXML XML depth limit exceeded in xl\/worksheets\/sheet1\.xml/u,
};

test('XLSX-P004 P010 P011 P012 P029 P030 P031 P032 P034 P039 P042 P043 report localized package failures', async () => runtimeSample(async ({ root, open, packageView }) => {
  const bundle = unzipSync(readFileSync(join(fixtures, 'xlsx-36-negative-opc.zip')));
  for (const [name, pattern] of Object.entries(failures)) {
    const filename = name + '.xlsx';
    assert.ok(bundle[filename], filename);
    writeFileSync(join(root, filename), bundle[filename]);
    await assert.rejects(() => open(filename), pattern, filename);
  }
  writeFileSync(join(root, 'unresolved-optional.xlsx'), bundle['unresolved-optional.xlsx']);
  const { id } = await open('unresolved-optional.xlsx');
  const missing = (await packageView(id, { section: 'relationships', query: 'rMissingNotebook' })).rows[0];
  assert.deepEqual([missing.part, missing.issue, missing.target, missing.resolved],
    ['xl/worksheets/_rels/sheet1.xml.rels', 'missing-target', '../../survey/not-present.rpt', 'survey/not-present.rpt']);
}));
