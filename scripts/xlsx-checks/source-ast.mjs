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
import { xlsxPart } from '../xlsx-session.mjs';
import { installed, documentCheck } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { once } from 'node:events';
import { createServer } from 'node:http';
import { setTimeout } from 'node:timers/promises';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { unzipSync } from 'fflate';

const checkFiles = documentCheck('xlsx', 'source-ast');

const fixtureDirectory = checkFiles.fixtures;
const output = checkFiles.output;
const library = 'growth.document.xlsx/dist/engine/xlsxRuntime/';

const [
  { openXlsxPackage },
  { parseXlsxWorkbookAst },
  { createXlsxXmlPartDraft, xlsxXmlPartLocations },
  { compileXlsxArchive },
  { firstOoxmlElement, findOoxmlElements, getOoxmlAttribute },
  { inspectOoxmlDigitalSignatures },
] = await Promise.all([
  xlsxPart('parser/package.js'),
  xlsxPart('parser/workbook.js'),
  xlsxPart('ast/xmlPart.js'),
  xlsxPart('compiler/package.js'),
  installed('document/dist/opc/ooxml/xmlAst.js'),
  installed('document/dist/opc/ooxml/digitalSignatures.js'),
]);
const positive = 'xlsx-36-canal-intake-ledger.xlsx';
const strict = 'xlsx-36-strict-gate-ledger.xlsx';
const workbookPath = 'records/workbook.xml';
const sheetPath = 'xl/worksheets/sheet1.xml';
const thumbnail = 'docProps/thumbnail.png';
const opaque = 'survey/calibration.rpt';
const external = 'https://example.invalid/gauges/%41?station=NR%2D061#record-4';
const originalRelative = '../XL/Worksheets/%73HEET1.xml';

function sample(name) {
  return openXlsxPackage(readFileSync(join(fixtureDirectory, name)));
}

test('XLSX package parser records actual workbook family, identity and source part locations', () => {
  for (const name of [positive, strict, ...['xlsm', 'xltm', 'xltx'].map(ext => 'xlsx-36-survey-register.' + ext)]) {
    const { entries, physicalEntries } = sample(name);
    const ast = parseXlsxWorkbookAst(entries, name);
    const { source } = ast;
    const family = name === strict ? 'strict' : 'transitional';
    assert.equal(ast.kind, 'xlsx.workbook-ast');
    assert.deepEqual([source.family, source.identity, source.workbookPart], [family, name.split('.').at(-1), workbookPath]);
    assert.deepEqual(source.standard, { name: 'ECMA-376', profile: family,
      editions: { part1: '2016-12', part2: '2021-12', part3: '2015-12', ...(family === 'transitional' ? { part4: '2016-12' } : {}) } });
    assert.equal(source.xmlParts.set, undefined, 'published part index is read-only');
    const authored = source.xmlParts.get(workbookPath);
    assert.equal(authored.modified, false);
    const root = authored.tree.children.find(node => node.kind === 'element' && node.name.localName === 'workbook');
    const span = xlsxXmlPartLocations(authored).get(root);
    assert.ok(span.start >= 0 && span.end > span.start);
    assert.match(Buffer.from(entries.get(workbookPath)).toString('utf8').slice(span.start, span.end), /^<[a-z]*:?workbook\b/u);
    const image = source.parts.find(part => part.path === thumbnail);
    assert.equal(image.representation, 'deferred-resource');
    const unknown = source.parts.find(part => part.path === opaque);
    assert.equal(unknown.representation, 'opaque');
    assert.equal(unknown.meta.nodeId, 'xlsx:part:survey/calibration.rpt');
    const relative = source.relationships.find(row => row.target === originalRelative);
    assert.deepEqual([relative.source, relative.target, relative.resolved, relative.mode], [workbookPath, originalRelative, sheetPath, 'Internal']);
    const remote = source.relationships.find(row => row.id === 'rSurveyRemote');
    assert.deepEqual([remote.source, remote.target, remote.resolved, remote.mode], [sheetPath, external, external, 'External']);
    const malformed = source.diagnostics.find(row => row.id === 'rSurveyUriDiagnostic');
    assert.deepEqual([malformed.target, malformed.issue], ['https://example.invalid/gauges/%ZZ', 'invalid-uri']);
    assert.ok(physicalEntries.some(row => row.part === workbookPath && row.crc32 > 0));
    const reparsed = parseXlsxWorkbookAst(entries, name);
    assert.deepEqual(reparsed.source.parts.map(part => part.meta), source.parts.map(part => part.meta));
    assert.deepEqual(reparsed.source.relationships, source.relationships);
  }
});

test('XLSX package parser locates a missing relationship target and truncated archive position', () => {
  const bundle = unzipSync(readFileSync(join(fixtureDirectory, 'xlsx-36-negative-opc.zip')));
  const { entries } = openXlsxPackage(bundle['unresolved-optional.xlsx']);
  const ast = parseXlsxWorkbookAst(entries, 'unresolved-optional.xlsx');
  const missing = ast.source.diagnostics.find(row => row.id === 'rMissingNotebook');
  assert.deepEqual([missing.part, missing.issue, missing.target, missing.resolved], [
    'xl/worksheets/_rels/sheet1.xml.rels', 'missing-target', '../../survey/not-present.rpt', 'survey/not-present.rpt',
  ]);
  assert.match(Buffer.from(entries.get(missing.part)).toString('utf8').slice(missing.sourceSpan.start, missing.sourceSpan.end),
    /rMissingNotebook/u);
  assert.throws(() => compileXlsxArchive(ast, entries), /dangling .*rMissingNotebook/u);
  const truncated = readFileSync(join(fixtureDirectory, positive)).subarray(0, -9);
  assert.throws(() => openXlsxPackage(truncated), error =>
    error.code === 'ooxml-zip-central-directory' && error.offset === truncated.length);
});

test('XLSX parser preserves the exact external target without connecting to it', async t => {
  const { entries } = sample(positive);
  const relationshipPath = 'xl/worksheets/_rels/sheet1.xml.rels';
  const authored = Buffer.from(entries.get(relationshipPath)).toString('utf8');
  assert.ok(authored.includes('rSurveyRemote'));
  let connections = 0;
  const target = createServer((_request, response) => {
    response.end('Unexpected external resource read');
  });
  target.on('connection', () => { connections++ });
  target.listen(0, '127.0.0.1');
  await once(target, 'listening');
  t.after(() => new Promise(resolve => target.close(resolve)));
  const uri = `http://127.0.0.1:${target.address().port}/survey%2Etif#coordinates`;
  const next = authored.replace(/Target="https:\/\/example\.invalid\/gauges\/%41[^"]+"/u, 'Target="' + uri + '"');
  assert.notEqual(next, authored);
  entries.set(relationshipPath, Buffer.from(next));
  const ast = parseXlsxWorkbookAst(entries, positive);
  const remote = ast.source.relationships.find(row => row.id === 'rSurveyRemote');
  assert.deepEqual([remote.mode, remote.target, remote.resolved], ['External', uri, uri]);
  await setTimeout(50);
  assert.equal(connections, 0);
});

function editRawCell(ast, path, reference, lexical) {
  const original = ast.source.xmlParts.get(path);
  assert.ok(original);
  const mutable = createXlsxXmlPartDraft(original);
  const { namespaceUri } = mutable.tree.children.find(node => node.kind === 'element').name;
  const targetCell = findOoxmlElements(mutable.tree, namespaceUri, 'c')
    .find(cell => getOoxmlAttribute(cell, undefined, 'r') === reference);
  assert.ok(targetCell, reference);
  const value = firstOoxmlElement(targetCell, namespaceUri, 'v');
  assert.equal(value?.children[0]?.kind, 'text');
  const oldLexical = value.children[0].value;
  value.children[0].value = lexical;
  assert.ok(Object.isFrozen(original.tree));
  const authored = new Map(ast.source.xmlParts);
  authored.set(path, mutable.commit());
  return { authored, oldLexical };
}

test('XLSX compiler emits a detached edited AST in incremental and full modes', () => {
  for (const name of [positive, strict]) {
    const { entries } = sample(name);
    const ast = parseXlsxWorkbookAst(entries, name);
    const { authored, oldLexical } = editRawCell(ast, sheetPath, 'B5', '21');
    assert.notEqual(oldLexical, '21');
    const changed = parseXlsxWorkbookAst(entries, name, {}, authored);
    const read = workbook => [...workbook.worksheets.values()].find(sheet => sheet.partPath === sheetPath).cells.find(cell => cell.reference === 'B5');
    assert.equal(read(changed).content.value, 21);
    assert.equal(read(ast).content.lexical, oldLexical);
    assert.ok(changed.source.xmlParts.get(sheetPath).modified);
    assert.equal(changed.source.parts.find(part => part.path === sheetPath).meta.dirtyState, 'modified');
    assert.deepEqual(changed.gridEdits, []);
    const resources = new Map(entries);
    resources.delete(opaque);
    assert.throws(() => compileXlsxArchive(changed, resources), /resource for compilation is missing: survey\/calibration\.rpt/u);
    const incremental = compileXlsxArchive(changed, entries);
    const preservedResources = new Map([...entries].filter(([path]) => !changed.source.xmlParts.has(path)));
    assert.deepEqual(compileXlsxArchive(changed, preservedResources), incremental);
    const full = compileXlsxArchive(changed, entries, {}, { mode: 'full' });
    const written = openXlsxPackage(incremental).entries;
    const fullWritten = openXlsxPackage(full).entries;
    assert.deepEqual([...written.keys()].sort(), [...entries.keys()].sort());
    assert.deepEqual([...fullWritten.keys()].sort(), [...entries.keys()].sort());
    assert.notDeepEqual(fullWritten.get(workbookPath), written.get(workbookPath), 'full compilation rewrites the workbook XML');
    assert.deepEqual([...written].filter(([path, bytes]) => !Buffer.from(bytes).equals(entries.get(path))).map(([path]) => path), [sheetPath]);
    for (const path of [opaque, thumbnail]) assert.ok(Buffer.from(fullWritten.get(path)).equals(entries.get(path)));
    const roundTrip = parseXlsxWorkbookAst(written, name);
    const fullRoundTrip = parseXlsxWorkbookAst(fullWritten, name);
    assert.equal(roundTrip.source.family, ast.source.family);
    assert.deepEqual(read(roundTrip), read(changed));
    assert.deepEqual(read(fullRoundTrip), read(changed));
    assert.deepEqual(fullRoundTrip.workbook, roundTrip.workbook);
    assert.deepEqual(fullRoundTrip.worksheets, roundTrip.worksheets);
    const relationshipValues = ({ source }) => source.relationships.map(({ sourceSpan, ...relationship }) => relationship);
    assert.deepEqual(relationshipValues(roundTrip), relationshipValues(ast));
    assert.deepEqual(relationshipValues(fullRoundTrip), relationshipValues(ast));
    writeFileSync(join(output, name.replace('.xlsx', '-incremental-reopened.xlsx')), incremental);
    writeFileSync(join(output, name.replace('.xlsx', '-full-reopened.xlsx')), full);
  }
});

test('XLSX compiler retains the original signed coverage and rejects a detached covered edit', () => {
  const name = 'xlsx-37-signed-intake-custody.xlsx';
  const { entries } = sample(name);
  const ast = parseXlsxWorkbookAst(entries, name);
  assert.deepEqual(ast.source.signatureParts, ['_xmlsignatures/sig1.xml']);
  const original = inspectOoxmlDigitalSignatures(entries);
  assert.deepEqual(original.signatures.map(item => item.status), ['integrity-valid']);
  assert.deepEqual(inspectOoxmlDigitalSignatures(openXlsxPackage(compileXlsxArchive(ast, entries)).entries), original);
  assert.throws(() => compileXlsxArchive(ast, entries, {}, { mode: 'full' }), /Remove digital signatures/u);
  const { authored } = editRawCell(ast, sheetPath, 'B5', '99');
  const changed = parseXlsxWorkbookAst(entries, name, {}, authored);
  assert.throws(() => compileXlsxArchive(changed, entries), /signature coverage or integrity would change/u);
  assert.deepEqual(inspectOoxmlDigitalSignatures(entries), original);
});
