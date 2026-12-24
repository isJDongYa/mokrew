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
import { checkEmbeddedCells, hasWorkbookEditor } from './pptx-checks/support/chart-sources.mjs';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { copyFileSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';

const test1 = resolve(process.argv[2] ?? '../../test_echo_code/test1');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-ast-io');
const fixtures = join(test1, '__echoink_document_fixtures__', 'pptx');
const from = (name, path) => import(pathToFileURL(join(tree, 'node_modules/@mokrew', name, 'dist', path)));
const runtime = path => from('growth.document.pptx', 'engine/pptxRuntime/' + path);
const [{ createPptxDocumentSession }, { parsePptxDocument }, { compilePptxArchive }, { RunningTree }] = await Promise.all([
  runtime('session.js'), runtime('parser/document.js'), runtime('compiler/package.js'), from('tree', 'startup.js'),
]);
const { readOoxmlArchive } = await from('document', 'opc/opc/package.js');
const sha256 = bytes => createHash('sha256').update(bytes).digest('hex');
const read = name => readFileSync(join(fixtures, name));
const shape = (ast, slideId, shapeId) => ast.presentation.slides.find(slide => slide.id === slideId).elements
  .find(element => element.id === shapeId);
const save = (name, bytes) => {
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, name), bytes);
};

for (const scenario of [
  ['pptx-37-strict-channel-survey.pptx', 'strict', 'ppt/slides/slide1.xml', 'Strict channel survey'],
  ['comparison-36-opaque-mce-lexicals.pptx', 'transitional', 'package/hall/inspection.xml', 'Dock transfer inspection'],
]) {
  const [name, family, editedPart, originalText] = scenario;
  test('PPTX-C001 C002 C003 C004 C006 C013 C019 C027 V504 V506 V507 snapshot compiler and cold reopening: ' + family, () => {
    const source = read(name);
    const hash = sha256(source);
    const parsed = parsePptxDocument(source);
    const author = createPptxDocumentSession(name, source);
    const replacement = 'Inspection approved from the workbench';
    const originalShape = shape(parsed.ast, '256', '2');
    assert.equal(originalShape.text, originalText);
    assert.equal(originalShape.meta.sourceAnchor.locator.split('#')[0], editedPart);
    const receipt = author.apply({ kind: 'presentation.replaceText', slideId: '256', search: originalText, replacement });
    assert.equal(receipt.changed, true);
    assert.deepEqual(receipt.changedNodeIds, [originalShape.meta.nodeId]);
    const snapshot = author.ast();
    assert.equal(shape(snapshot, '256', '2').text, replacement);
    assert.equal(shape(parsed.ast, '256', '2').text, originalText);
    assert.equal(sha256(read(name)), hash);
    const archivedBySession = author.serialize();
    author.close();

    // The compiler receives only the semantic snapshot and an independently opened package index.
    const compilation = compilePptxArchive(snapshot, parsed.entries);
    assert.equal(compilation.conformance, family);
    assert.deepEqual(compilation.changedParts, [editedPart]);
    assert.deepEqual(compilation.bytes, archivedBySession);
    assert.equal(shape(snapshot, '256', '2').text, replacement);
    const current = readOoxmlArchive(compilation.bytes);
    assert.equal(current.size, parsed.entries.size);
    for (const [path, bytes] of parsed.entries) {
      if (path !== editedPart) assert.deepEqual(current.get(path), bytes, path);
    }
    assert.ok([...current.keys()].some(path => /\/(media|embeddings)\//u.test(path)));
    const [writtenFile, originalPart] = [family + '-snapshot-compiled-reopened.pptx', readOoxmlArchive(source).get(editedPart)];
    const opened = createPptxDocumentSession(writtenFile, compilation.bytes);
    assert.equal(opened.ast().presentation.conformance, family);
    assert.equal(shape(opened.ast(), '256', '2').text, replacement);
    assert.equal(shape(opened.ast(), '256', '2').meta.nodeId, originalShape.meta.nodeId);
    assert.notEqual(sha256(current.get(editedPart)), sha256(originalPart));
    assert.deepEqual(opened.serialize(), compilation.bytes);
    opened.close();
    assert.throws(() => compilePptxArchive({ ...snapshot, presentation: {
      ...snapshot.presentation, conformance: family === 'strict' ? 'transitional' : 'strict',
    } }, parsed.entries), /conformance/u);
    save(writtenFile, compilation.bytes);
    save(family + '-compiler-parts.json', JSON.stringify({ sample: name, source: hash, family, changedParts: compilation.changedParts,
      targetNode: originalShape.meta.nodeId, outputSha256: sha256(compilation.bytes) }, null, 2) + '\n');
  });
}

test('PPTX-E520 C026 compiles chart data into the embedded workbook with its source relationship', async t => {
  const name = 'pptx-31-native-chart-workbooks-and-series-ranges.pptx';
  const input = read(name);
  const source = parsePptxDocument(input);
  const editor = createPptxDocumentSession(name, input);
  const original = shape(editor.ast(), '257', '6');
  const control = original.series[0];
  const changed = 123.25;
  const values = [changed, ...control.values.slice(1)];
  editor.apply({ kind: 'presentation.setChartData', slideId: '257', shapeId: '6',
    series: original.series.map(item => ({ index: item.index, values: item === control ? values : item.values })) });
  assert.deepEqual(shape(editor.ast(), '257', '6').series[0].values, values);
  const snapshot = editor.ast();
  editor.close();
  const compilation = compilePptxArchive(snapshot, source.entries);
  const bytes = compilation.bytes;
  assert.deepEqual(compilation.changedParts, [original.partPath, original.sourceWorkbook.partPath].sort());
  const pptx = createPptxDocumentSession(name, bytes);
  const chart = shape(pptx.ast(), '257', '6');
  assert.deepEqual(chart.sourceWorkbook, original.sourceWorkbook);
  assert.equal(chart.series[0].valueFormula, control.valueFormula);
  assert.deepEqual(chart.series[0].values, values);
  const embedded = pptx.readPart(chart.sourceWorkbook.partPath);
  await checkEmbeddedCells(embedded, 'Review Data', { A2:'Batch 31', B2:changed, B3:39, B4:52, C2:35, C3:35, C4:35 });
  await t.test('XLSX reader resolves the edited chart formula to the saved source cell', { skip: !hasWorkbookEditor(tree) }, async () => {
    const { createXlsxDocumentSession } = await from('growth.document.xlsx', 'engine/xlsxRuntime/session.js');
    const workbook = createXlsxDocumentSession('chart-data.xlsx', embedded);
    try {
      const [sheetName, firstCell] = chart.series[0].valueFormula.split('!');
      const workbookSheet = workbook.ast().workbook.sheets.find(item => item.name === sheetName.replace(/^'|'$/gu, ''));
      const sourceCell = firstCell.replaceAll('$', '').split(':')[0];
      assert.equal(workbook.ast().worksheets.get(workbookSheet.id).cells.find(cell => cell.reference === sourceCell).content.value, changed);
    } finally { workbook.close() }
  });
  pptx.close();
  save('pptx-31-compiled-chart-source-reopened.pptx', bytes);
});

test('PPTX-A006 A007 E026 reads and edits one live document revision through the Agent tool', async () => {
  const name = 'pptx-02-shapes-groups-and-layering.pptx';
  const area = mkdtempSync(join(tmpdir(), 'mokrew-pptx-agent-ast-'));
  const file = join(area, name);
  copyFileSync(join(fixtures, name), file);
  const previousHome = process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(area, 'home');
  const engine = new RunningTree(join(area, 'state'));
  try {
    const { id: workspace } = await engine.dispatch('workspace.add', { path: area });
    const { id } = await engine.dispatch('document.open', { workspace, path: file });
    const dispatch = (action, fields = {}) => engine.dispatch(action, { id, ...fields });
    const tool = async (name, input = {}) => {
      let reply = await engine.dispatch('tool.invoke', { workspace, name, input: { id, ...input } });
      if (reply.detailResource) reply = JSON.parse(engine.resources.bytes(reply.detailResource).toString());
      assert.equal(reply.ok, true, reply.text);
      return reply;
    };
    const read = async pptx => {
      const data = JSON.parse((await tool('document_read', pptx ? { pptx } : {})).text);
      assert.equal(data.document.id, id);
      assert.equal(data.content.kind, 'pptx.ast-selection');
      assert.equal(data.document.revision, (await dispatch('document.status')).revision);
      return data;
    };
    const first = await read();
    assert.equal(first.content.pptx.scope, 'overview');
    assert.equal(first.content.pptx.slides.total, 3);
    const group = await read({ scope: 'slide', slideId: '258', limit: 6 });
    assert.equal(group.content.pptx.shapes.items.find(item => item.shapeId === '5').parentShapeId, '8');
    const body = await read({ scope: 'text', page: 1, shapeId: '2' });
    assert.equal(body.content.pptx.paragraphs.items[0].text, 'Native shape order');
    const command = { kind: 'presentation.replaceText', slideId: body.content.pptx.slide.slideId,
      search: body.content.pptx.paragraphs.items[0].text, replacement: 'Updated native shape order' };
    await tool('document_edit', { enterEdit: true, revision: body.document.revision, command });
    const changed = await read({ scope: 'text', slideId: '256', shapeId: '2' });
    assert.equal(changed.content.pptx.paragraphs.items[0].text, command.replacement);
    assert.equal(changed.content.pptx.shape.nodeId, body.content.pptx.shape.nodeId);
    await assert.rejects(() => dispatch('document.mode', { edit: true }).then(() =>
      dispatch('document.command', { revision: body.document.revision, command })), /当前文档版本/u);
    assert.deepEqual(readFileSync(file), readFileSync(join(fixtures, name)));
    await dispatch('document.save');
    const written = readFileSync(file);
    assert.equal(shape(parsePptxDocument(written).ast, '256', '2').text, command.replacement);
    save('pptx-02-agent-ast-edit-reopened.pptx', written);
  } finally {
    await engine.close();
    if (previousHome === undefined) delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR = previousHome;
    rmSync(area, { recursive: true, force: true });
  }
});

test('Agent document_read observes staged PPTX auxiliary-paper size and placeholder bounds at the current revision', async () => {
  const name = 'pptx-57-handout-paper-slide-fields-and-notes.pptx';
  const source = read(name);
  const area = mkdtempSync(join(tmpdir(), 'mokrew-pptx-auxiliary-agent-'));
  const file = join(area, name);
  writeFileSync(file, source);
  const previousHome = process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(area, 'home');
  const engine = new RunningTree(join(area, 'state'));
  try {
    const { id: workspace } = await engine.dispatch('workspace.add', { path: area });
    const { id } = await engine.dispatch('document.open', { workspace, path: file });
    const invoke = async (name, input) => {
      let reply = await engine.dispatch('tool.invoke', { workspace, name, input: { id, ...input } });
      if (reply.detailResource) reply = JSON.parse(engine.resources.bytes(reply.detailResource).toString());
      assert.equal(reply.ok, true, reply.text);
      return reply;
    };
    const query = async options => {
      const data = JSON.parse((await invoke('document_read', { pptx: { scope: 'auxiliary-master', ...options } })).text);
      assert.equal(data.content.revision, data.document.revision);
      return data;
    };
    const first = await query({ limit: 1 });
    const handout = await query({ snapshot: first.content.snapshot, offset: first.content.pptx.masters.nextOffset, limit: 1 });
    assert.equal(first.content.pptx.masters.items[0].kind, 'notes');
    const { kind, masterPartPath } = handout.content.pptx.masters.items[0];
    assert.equal(kind, 'handout');
    const target = await query({ masterPartPath, limit: 1 });
    const drawing = target.content.pptx.shapes.items[0];
    const size = { width: 9_144_000, height: 6_858_000 };
    await invoke('document_edit', { enterEdit: true, revision: target.document.revision,
      command: { kind: 'presentation.setHandoutPaper', masterPartPath, ...size } });
    const revision = await query({ masterPartPath, shapeId: drawing.shapeId });
    assert.ok(revision.document.revision > target.document.revision);
    assert.deepEqual(revision.content.pptx.paperSize, size);
    assert.equal(revision.content.pptx.shape.nodeId, drawing.nodeId);
    assert.equal(revision.content.pptx.shape.bounds.x, Math.round(drawing.bounds.x * 4 / 3));
    assert.equal(revision.content.pptx.shape.bounds.height, Math.round(drawing.bounds.height * 3 / 4));
    assert.deepEqual(readFileSync(file), source);
  } finally {
    await engine.close();
    if (previousHome === undefined) delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR = previousHome;
    rmSync(area, { recursive: true, force: true });
  }
});

test('PPTX Agent document_read shows the current chart range, bounded cache, and native workbook link before saving', async () => {
  const name = 'regressions/pptx-98-native-chart-series-sources.pptx';
  const source = read(name);
  const area = mkdtempSync(join(tmpdir(), 'mokrew-pptx-chart-agent-'));
  const file = join(area, 'chart.pptx');
  writeFileSync(file, source);
  const previousHome = process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(area, 'home');
  const engine = new RunningTree(join(area, 'state'));
  try {
    const { id: workspace } = await engine.dispatch('workspace.add', { path: area });
    const { id } = await engine.dispatch('document.open', { workspace, path: file });
    const invoke = async (name, input) => {
      let reply = await engine.dispatch('tool.invoke', { workspace, name, input: { id, ...input } });
      if (reply.detailResource) reply = JSON.parse(engine.resources.bytes(reply.detailResource).toString());
      assert.equal(reply.ok, true, reply.text);
      return reply;
    };
    const query = async pptx => JSON.parse((await invoke('document_read', { pptx })).text);
    const second = await query({ scope: 'slide', page: 2 });
    const slideId = second.content.pptx.slide.slideId;
    const shapeId = second.content.pptx.shapes.items.find(shape => shape.type === 'chart').shapeId;
    const selector = { scope: 'chart', slideId, shapeId, cacheLevel: 0, limit: 2 };
    const before = await query(selector);
    const old = before.content.pptx.chart;
    assert.equal(old.source.kind, 'embedded');
    assert.notEqual(old.series.valueFormula, "'Review Data'!$D$2:$D$4");
    assert.equal(old.series.sources.values.cache.points.nextOffset, 2);
    await invoke('document_edit', { enterEdit: true, revision: before.document.revision,
      command: { kind: 'presentation.setChartSeriesSource', slideId, shapeId, seriesIndex: 0, sourceRange: "'Review Data'!$D$2:$D$4" } });
    const staged = await query({ ...selector, snapshot: (await query(selector)).content.snapshot, offset: 2 });
    const changed = staged.content.pptx.chart;
    assert.ok(staged.document.revision > before.document.revision);
    assert.deepEqual(changed.source, old.source);
    assert.equal(changed.series.sources.values.formula, "'Review Data'!$D$2:$D$4");
    assert.deepEqual(changed.series.sources.values.cache.points.items, [{ index: 2, text: '58' }]);
    assert.deepEqual(readFileSync(file), source);
  } finally {
    await engine.close();
    if (previousHome === undefined) delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR = previousHome;
    rmSync(area, { recursive: true, force: true });
  }
});

test('PPTX Agent reads and edits chart markers and the native value axis at the active revision', async () => {
  const source = read('regressions/pptx-98-native-chart-series-sources.pptx');
  const area = mkdtempSync(join(tmpdir(), 'mokrew-pptx-chart-appearance-agent-'));
  const file = join(area, 'chart.pptx');
  writeFileSync(file, source);
  const previousHome = process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(area, 'home');
  const engine = new RunningTree(join(area, 'state'));
  try {
    const { id: workspace } = await engine.dispatch('workspace.add', { path: area });
    const { id } = await engine.dispatch('document.open', { workspace, path: file });
    const invoke = async (name, input) => {
      let reply = await engine.dispatch('tool.invoke', { workspace, name, input: { id, ...input } });
      if (reply.detailResource) reply = JSON.parse(engine.resources.bytes(reply.detailResource).toString());
      assert.equal(reply.ok, true, reply.text);
      return reply;
    };
    const query = async pptx => JSON.parse((await invoke('document_read', { pptx })).text);
    const slide = await query({ scope: 'slide', page: 3 });
    const slideId = slide.content.pptx.slide.slideId;
    const shapeId = slide.content.pptx.shapes.items.find(shape => shape.type === 'chart').shapeId;
    const request = { scope: 'chart', slideId, shapeId, seriesIndex: 0, limit: 1 };
    const before = await query(request);
    const old = before.content.pptx.chart;
    const axisId = old.appearance.valueAxisId;
    assert.equal(axisId, '2140495176');
    assert.deepEqual(old.series.marker, { symbol: 'circle', size: 5 });
    const commands = [
      { kind: 'presentation.setChartMarker', slideId, shapeId, seriesIndex: old.series.index, symbol: 'diamond', size: 8 },
      { kind: 'presentation.setChartLogScale', slideId, shapeId, axisId, base: 10 },
      { kind: 'presentation.setChartMinorGridlines', slideId, shapeId, axisId, visible: false },
      { kind: 'presentation.setChartDataTable', slideId, shapeId, visible: true, keys: false },
    ];
    await invoke('document_edit', { enterEdit: true, revision: before.document.revision, command: { kind: 'document.batch', commands } });
    const staged = await query(request);
    const appearance = staged.content.pptx.chart;
    assert.ok(staged.document.revision > before.document.revision);
    assert.deepEqual(appearance.series.marker, { symbol: 'diamond', size: 8 });
    assert.deepEqual(appearance.appearance.scale, { min: 1, max: 1000, minorStep: 50, logBase: 10 });
    assert.equal(appearance.appearance.valueAxisId, axisId);
    assert.equal(appearance.appearance.minorGridlines, undefined);
    assert.deepEqual(appearance.appearance.dataTable, { horizontal: true, vertical: true, outline: true, keys: false });
    assert.deepEqual(appearance.source, old.source);
    assert.deepEqual(readFileSync(file), source);
  } finally {
    await engine.close();
    if (previousHome === undefined) delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR = previousHome;
    rmSync(area, { recursive: true, force: true });
  }
});
