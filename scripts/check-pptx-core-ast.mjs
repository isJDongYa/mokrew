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
import { documentCheck, tree } from './document-check.mjs';
import { largeInputs } from './pptx-checks/support/large-inputs.mjs';
import { checkEmbeddedCells, hasWorkbookEditor } from './pptx-checks/support/chart-sources.mjs';
import assert from 'node:assert/strict';
import { mkdtempSync, readFileSync, readdirSync, rmSync, writeFileSync } from 'node:fs';
import { registerHooks } from 'node:module';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { unzipSync, zipSync } from 'fflate';

// Test the emitted runtime used by the desktop and the Agent. A missing
// instrumented export is a test failure, even when a counter stays at zero.
if (process.argv[2]) process.env.MOKREW_TEST1_DIR = resolve(process.argv[2]);
const { fixtures } = documentCheck('pptx', 'core-ast');
const rendering = new Set(['paintText', 'renderPage', 'readPptxResourceBytes', 'decodePptxStaticPicture']);
const probes = new Set([...rendering, 'materializePptxPresentationAst', 'compilePptxArchive',
  'parsePptxPresentationAst', 'readPptxAgentView']);
const seen = new Set();
const calls = [];
let guard = false;
globalThis.__pptxCoreProbe = name => {
  calls.push(name);
  if (guard && name !== 'readPptxAgentView') throw new Error('Premature PPTX operation ' + name);
};
registerHooks({
  load(url, context, next) {
    const result = next(url, context);
    if (url.endsWith('/drawing/chartWorkbook.js') && result.source) {
      const emitted = Buffer.from(result.source).toString();
      const signature = /export function writeChartWorkbook\([^\n)]*\) \{/gu;
      assert.equal(emitted.match(signature)?.length, 1, 'Workbook failure probe requires exactly one writer');
      const source = emitted.replace(signature, '$& globalThis.__pptxWorkbookWrite?.();');
      return { ...result, source };
    }
    if ((!url.includes('/pptxRuntime/') && !url.endsWith('/opc/opc/package.js')) || !result.source) return result;
    const source = Buffer.from(result.source).toString().replace(/export function (\w+)\([^\n]*\) \{/gu, (match, name) => {
      if (!probes.has(name)) return /^(read|write)OoxmlArchive/u.test(name) ? match + 'globalThis.__pptxZipProbe?.("' + name + '");' : match;
      seen.add(name);
      if (rendering.has(name)) return match + 'globalThis.__pptxRenderProbe?.("' + name + '");';
      return match + 'globalThis.__pptxCoreProbe("' + name + '");';
    });
    return { ...result, source: url.endsWith('/pptxRuntime/compiler/package.js')
      ? source.replace('verifyPptxArchive(archive.bytes, entries);', 'verifyPptxArchive(globalThis.__pptxDamageOutput?.(archive.bytes) ?? archive.bytes, entries);')
      : source };
  },
});
const from = (name, path) => import(pathToFileURL(join(tree, 'node_modules/@mokrew', name, 'dist', path)));
const runtime = path => from('growth.document.pptx', 'engine/pptxRuntime/' + path);
const { createPptxDocumentSession: open } = await runtime('session.js');
const protocol = await runtime('presentation/commandProtocol.js');
assert.equal('applyPptxCommand' in protocol, false);
const catalog = protocol.PPTX_COMMAND_CATALOG;
assert.equal(new Set(catalog.map(d => d.kind)).size, catalog.length);
assert.deepEqual(seen, probes);
function astOnly(run) {
  calls.length = 0;
  guard = true;
  try { return run(); }
  finally {
    guard = false;
    assert.deepEqual(calls.filter(name => name !== 'readPptxAgentView'), []);
  }
}
const bytes = n => readFileSync(join(fixtures, readdirSync(fixtures).find(name => name.startsWith('pptx-' + n + '-'))));
const doc = n => open(n + '.pptx', bytes(n));
const reopen = (d, archiveMode = 'full') => open('reopened.pptx', d.serialize({ archiveMode }));
const shape = (d, id, page = 0) => d.ast().presentation.slides[page].elements.find(el => el.id === id);
const read = (d, selector) => d.preview({ view: 'pptx-agent-ast', selector });
const original = 'Editable station table';
const heading = { scope: 'text', slideId: '256', shapeId: '2' };
const replace = (search, replacement) => ({ kind: 'presentation.replaceText', slideId: '256', search, replacement });
const text = d => read(d, heading).pptx.paragraphs.items[0].text;
const selection = (d, anchor) => d.preview({ view: 'selection-reference',
  anchor: { format: 'pptx', slideId: '256', shapes: ['2'], ...anchor } }).text;
const tableTarget = { slideId: '256', shapeId: '5', cellId: '5:cell:1:0' };
const hyperlink = { kind: 'external', target: 'https://example.org/slides' };

test('07 | AST-only changes, pinned reads, rollback and full/incremental compilation', () => {
  const d = doc('07');
  const before = d.ast();
  const { snapshot } = read(d, heading);
  const cmd = replace(original, '人工修订 07 🖋️');
  astOnly(() => {
    assert.throws(() => { shape(d, '2').textBody.paragraphs[0].runs[0].text = 'forged'; }, TypeError);
    assert.throws(() => d.apply({ kind: 'document.batch', commands: [cmd,
      { kind: 'presentation.deleteShape', slideId: '256', shapeId: 'missing' }] }));
    assert.throws(() => d.apply({ kind: 'presentation.restoreTableStructureSnapshot' }), /history/u);
    assert.throws(() => d.apply({ kind: 'presentation.unsupported' }), /does not support/u);
    assert.equal(d.ast(), before);
    assert.equal(d.state().canUndo, false);
    assert.equal(d.state().revision, 0);
    const r = d.apply(cmd, { baseRevision: 0 });
    assert.equal(r.baseRevision, 0);
    assert.deepEqual(r.affectedSlideIds, ['256']);
    assert.deepEqual(r.changedParts, ['ppt/slides/slide1.xml']);
    assert.equal(before.source, d.ast().source);
    assert.equal(text(d), cmd.replacement);
    assert.equal(read(d, { ...heading, paragraph: 0 }).pptx.text, cmd.replacement);
    assert.throws(() => read(d, { ...heading, snapshot }), /快照/u);
    assert.throws(() => d.apply(cmd, { baseRevision: 0 }), /stale/u);
    assert.throws(() => d.acceptSaved(0), /stale/u);
    assert.equal(selection(d, { range: { shapeId: '2', start: 0, end: 4 } }), '人工修订');
    assert.throws(() => selection(d, { range: { shapeId: '2', start: 0, end: 9 } }));
    assert.throws(() => selection(d, { shapes: ['2', 'missing'] }));
    assert.equal(selection(d, { shapes: ['5'], cell: tableTarget.cellId }), 'North Pier');
    assert.ok(d.undo());
    assert.equal(d.ast(), before);
    assert.equal(d.state().dirty, false);
    assert.ok(d.redo());
    assert.equal(text(d), cmd.replacement);
    assert.ok(calls.includes('readPptxAgentView'));
  });
  guard = true;
  try { assert.throws(() => d.serialize(), /Premature PPTX operation compilePptxArchive/u); }
  finally { guard = false; }
  assert.equal(d.state().dirty, true);
  const full = d.serialize(), incremental = d.serialize({ archiveMode: 'incremental' });
  const first = unzipSync(full), second = unzipSync(incremental), prior = unzipSync(bytes('07'));
  assert.deepEqual(first, second);
  assert.deepEqual(Object.keys(first).filter(path => !Buffer.from(first[path]).equals(prior[path])), ['ppt/slides/slide1.xml']);
  const cold = open('again.pptx', incremental);
  astOnly(() => {
    assert.equal(text(cold), cmd.replacement);
    cold.apply(replace(cmd.replacement, '继续编辑'));
    assert.equal(text(cold), '继续编辑');
  });
});

test('K045/046 | Committed retries, pre-commit cancellation, derived history and stale callbacks', () => {
  const d = doc('07');
  const cmd = { kind: 'presentation.addSlide', position: 1 };
  const retry = { baseRevision: 0, requestId: 'slide-07' };
  astOnly(() => {
    assert.throws(() => d.apply(cmd, { ...retry, signal: AbortSignal.abort() }), { name: 'AbortError' });
    assert.equal(d.state().revision, 0);
    const inserted = d.apply(cmd, retry);
    assert.equal(d.apply(cmd, retry), inserted);
    assert.throws(() => d.apply({ ...cmd, position: 0 }, retry), /request ID/u);
    assert.equal(d.state().revision, 1);
    const derived = replace(original, 'Derived');
    const context = { parentTransactionId: inserted.transactionId, baseRevision: inserted.revision };
    assert.throws(() => d.applyDerived(derived), /parent/u);
    const late = d.applyDerived(derived, context);
    assert.equal(text(d), 'Derived');
    assert.ok(d.undo());
    assert.equal(text(d), original);
    assert.throws(() => late.rollback(), /stale/u);
    assert.throws(() => d.applyDerived(derived, context));
    assert.ok(d.redo());
    assert.equal(text(d), 'Derived');
    const another = d.applyDerived(replace('Derived', 'rolled back'), { ...context, baseRevision: d.state().revision });
    another.rollback();
    assert.equal(text(d), 'Derived');
  });
});

test('K050 13 | Whole text releases stale relationships and preserves valid links after undo and reload', () => {
  const d = doc('13');
  const cmd = { kind: 'presentation.setShapeText', slideId: '256', shapeId: '3',
    paragraphs: [{ runs: [{ text: 'Just text' }] }] };
  const links = session => shape(session, '3').textBody.paragraphs.flatMap(p => p.runs.map(r => r.hyperlink?.target)).filter(Boolean);
  const prior = links(d);
  assert.equal(prior.length, 1);
  astOnly(() => {
    assert.ok(d.apply(cmd).changed);
    assert.deepEqual(links(d), []);
    d.undo();
    assert.deepEqual(links(d), prior);
    d.redo();
    assert.deepEqual(links(d), []);
    assert.throws(() => d.apply({ ...cmd, paragraphs: [{ runs: [{ text: 'blocked',
      hyperlink: { ...hyperlink, target: 'javascript:void(0)' } }] }] }));
    assert.equal(shape(d, '3').text, 'Just text');
  });
  assert.deepEqual(links(reopen(d)), []);
  astOnly(() => {
    d.apply({ ...cmd, paragraphs: [{ runs: [{ text: 'Link', hyperlink }] }] });
    assert.deepEqual(links(d), [hyperlink.target]);
  });
  const cold = reopen(d);
  assert.deepEqual(links(cold), [hyperlink.target]);
  assert.ok(!cold.readPart('ppt/slides/_rels/slide1.xml.rels').toString().includes(prior[0]));
});

test('K050 07 | New cell hyperlink and picture bullet are visible before compilation', () => {
  const png = doc('23').readPreviewResource('ppt/media/image.png').bytes;
  const d = doc('07');
  const bullet = { kind: 'picture', mimeType: 'image/png', dataBase64: png.toString('base64') };
  const check = session => {
    assert.equal(read(session, { scope: 'table', ...tableTarget }).pptx.cell.text, 'Pier');
    const run = shape(session, '5').rows[1].cells[0].textBody.paragraphs[0].runs[0];
    assert.equal(run.hyperlink.target, hyperlink.target);
    const resource = shape(session, '2').textBody.paragraphs[0].bullet.resourceId;
    assert.deepEqual(session.readPreviewResource(resource).bytes, png);
  };
  astOnly(() => {
    const r = d.apply({ kind: 'document.batch', commands: [
      { kind: 'presentation.setTableCellText', ...tableTarget, paragraphs: [{ runs: [{ text: 'Pier', hyperlink }] }] },
      { kind: 'presentation.setShapeText', slideId: '256', shapeId: '2', paragraphs: [{ bullet, runs: [{ text: 'Picture' }] }] },
    ] });
    assert.equal(r.resourceChanges.added.length, 1);
    check(d);
    d.undo();
    assert.throws(() => d.readPreviewResource(r.resourceChanges.added[0]));
    d.redo();
    check(d);
  });
  check(reopen(d));
});

function grid(table) {
  return table.rows.map(r => r.cells.map(c => [c.text, c.rowSpan, c.columnSpan, !!c.horizontalMerge, !!c.verticalMerge]));
}
for (const [rows, columns] of [[1, 2], [2, 1], [2, 3]]) {
  test('K144 07 | Refine ordinary table cell ' + rows + ' × ' + columns + ' without resizing neighbors', () => {
    const d = doc('07');
    const before = shape(d, '5');
    const command = { kind: 'presentation.splitTableCell', ...tableTarget, rows, columns };
    astOnly(() => {
      assert.throws(() => d.apply({ ...command, columns: 0 }));
      assert.equal(shape(d, '5'), before);
      d.apply(command);
      const next = shape(d, '5');
      assert.equal(next.rows.length, before.rows.length + rows - 1);
      assert.equal(next.columns.length, before.columns.length + columns - 1);
      assert.deepEqual(next.bounds, before.bounds);
      assert.equal(next.rows.reduce((sum, r) => sum + r.height, 0), before.rows.reduce((sum, r) => sum + r.height, 0));
      const split = next.columns.slice(0, columns).map(c => c.width);
      assert.equal(split.reduce((sum, width) => sum + width, 0), before.columns[0].width);
      assert.ok(Math.max(...split) - Math.min(...split) <= 1);
      assert.deepEqual(next.rows[1].cells.map(c => c.text).filter(Boolean), ['North Pier', '42', '2', 'Verified']);
      assert.equal(next.rows[1].cells[columns].rowSpan, rows);
      assert.equal(next.rows[0].cells[0].columnSpan, columns);
      assert.equal(read(d, { scope: 'table', ...tableTarget }).pptx.cell.text, 'North Pier');
      d.undo();
      assert.equal(shape(d, '5'), before);
      d.redo();
    });
    assert.deepEqual(grid(shape(reopen(d), '5')), grid(shape(d, '5')));
  });
}

test('K152 31 | Linked chart and child workbook publish together, with protected-sheet rollback', () => {
  const d = doc('31');
  const target = { slideId: '257', shapeId: '6' };
  const chart = shape(d, '6', 1);
  const address = 'Review Data!B3';
  const source = session => read(session, { ...target, scope: 'chart', address }).pptx.chart;
  const edit = { kind: 'presentation.setChartData', ...target, series: chart.series.map((s, i) => ({
    index: s.index, values: i ? s.values : [42, 47, 52],
  })) };
  const check = (session, v) => {
    const data = source(session);
    assert.equal(data.sourceCell.value, v);
    assert.deepEqual(data.series.points.items.map(p => p.value), [42, v, 52]);
    assert.equal(data.series.sources.values.cache.points.items[1].text, String(v));
  };
  const archive = unzipSync(bytes('31'));
  const path = chart.sourceWorkbook.partPath;
  const book = unzipSync(archive[path]);
  const name = 'xl/worksheets/sheet1.xml';
  const xml = Buffer.from(book[name]).toString();
  assert.match(xml, /<\/sheetData>/u);
  book[name] = Buffer.from(xml.replace('</sheetData>', '</sheetData><sheetProtection sheet="1"/>'));
  const locked = open('protected.pptx', zipSync({ ...archive, [path]: zipSync(book) }));
  astOnly(() => {
    assert.equal(source(locked).sourceCell.writable, false);
    assert.throws(() => locked.apply(edit), /protected/u);
    assert.equal(locked.state().revision, 0);
    assert.equal(locked.state().canUndo, false);
    check(locked, 39);
    check(d, 39);
    const result = d.apply(edit);
    assert.ok(result.changedParts.includes(path));
    check(d, 47);
    d.undo();
    check(d, 39);
    d.redo();
    check(d, 47);
  });
  const written = d.serialize();
  const cold = open('chart.pptx', written);
  check(cold, 47);
  const output = unzipSync(written);
  const other = shape(d, '6', 2).sourceWorkbook.partPath;
  assert.notEqual(other, path);
  assert.deepEqual(output[other], archive[other]);
});

test('23 | Keep shared media until its last reference is gone, then restore on undo', () => {
  const d = doc('23');
  const path = 'ppt/media/image.png';
  const original = d.readPreviewResource(path).bytes;
  astOnly(() => {
    for (const shapeId of ['5', '6', '8']) {
      d.apply({ kind: 'presentation.deleteShape', slideId: '256', shapeId });
      assert.deepEqual(d.readPreviewResource(path).bytes, original);
    }
    const r = d.apply({ kind: 'presentation.deleteShape', slideId: '257', shapeId: '5' });
    assert.ok(r.resourceChanges.removed.includes(path));
    assert.throws(() => d.readPreviewResource(path));
    d.undo();
    assert.deepEqual(d.readPreviewResource(path).bytes, original);
    d.redo();
  });
  assert.ok(!Object.hasOwn(unzipSync(d.serialize()), path));
});

test('02 | Multi-drawing duplication stays on the AST and round-trips offsets', () => {
  const d = doc('02');
  const drawings = session => session.ast().presentation.slides[0].elements;
  const prior = drawings(d);
  const ids = ['3', '4'];
  const copied = session => drawings(session).filter(item => !prior.some(p => p.id === item.id));
  astOnly(() => {
    d.apply({ kind: 'presentation.duplicateShapes', slideId: '256', shapeIds: ids, dx: 230000, dy: -13000 });
    assert.equal(copied(d).length, 2);
    for (const [index, item] of copied(d).entries()) {
      const { x, y } = shape(d, ids[index]).bounds;
      assert.equal(item.bounds.x, x + 230000);
      assert.equal(item.bounds.y, y - 13000);
    }
    d.undo();
    assert.equal(drawings(d), prior);
    d.redo();
  });
  const project = session => copied(session).map(item => [item.id, item.name, item.bounds, item.text]);
  assert.deepEqual(project(reopen(d)), project(d));
});

test('Recovery replays a replacement branch without reissuing the discarded slide ID', () => {
  const d = doc('07');
  const add = { kind: 'presentation.addSlide', position: 1 };
  d.apply(add);
  const issued = d.ast().presentation.slides[1].id;
  d.undo();
  const branch = d.apply(add);
  assert.equal(d.state().canRedo, false);
  const chosen = d.ast().presentation.slides[1].id;
  assert.notEqual(issued, chosen);
  const recovery = doc('07');
  assert.throws(() => recovery.apply(branch.replayCommand), /history/u);
  recovery.replay(JSON.parse(JSON.stringify(branch.replayCommand)));
  assert.equal(recovery.ast().presentation.slides[1].id, chosen);
  assert.deepEqual(recovery.ast().retiredIdentities, d.ast().retiredIdentities);
  assert.equal(reopen(recovery).ast().presentation.slides[1].id, chosen);
});

test('K014/041/042/044 07 | One editor history for GUI and Agent, saved-path isolation and failed state publication', async () => {
  const { RunningTree } = await from('tree', 'startup.js');
  const area = mkdtempSync(join(tmpdir(), 'mokrew-pptx-core-'));
  const path = join(area, 'fixture.pptx');
  writeFileSync(path, bytes('07'));
  const home = process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(area, 'home');
  const engine = new RunningTree(join(area, 'state'));
  try {
    const { id: workspace } = await engine.dispatch('workspace.add', { path: area });
    const { id } = await engine.dispatch('document.open', { workspace, path });
    const dispatch = (action, input = {}) => engine.dispatch(action, { id, ...input });
    const tool = async (name, input) => {
      let reply = await engine.dispatch('tool.invoke', { workspace, name, input });
      if (reply.detailResource) reply = JSON.parse(engine.resources.bytes(reply.detailResource).toString());
      assert.equal(reply.ok, true, reply.text);
      return JSON.parse(reply.text);
    };
    const live = () => tool('document_read', { id, pptx: heading });
    const title = data => data.content.pptx.paragraphs.items[0].text;
    await dispatch('document.mode', { edit: true });
    const before = await live();
    const revision = before.document.revision;
    const human = replace(original, '人工修订 07');
    const next = { kind: 'presentation.setShapeName', slideId: '256', shapeId: '2', name: 'Agent 07' };
    calls.length = 0;
    guard = true;
    await dispatch('document.command', { revision, command: human });
    const changed = await live();
    assert.equal(changed.document.readSource, 'live');
    assert.equal(title(changed), human.replacement);
    assert.notEqual(changed.content.snapshot, before.content.snapshot);
    await assert.rejects(() => dispatch('document.command', { revision, command: next }), /版本/u);
    const input = { id, revision: changed.document.revision, command: next, requestId: 'agent-rename' };
    const receipt = await tool('document_edit', input);
    assert.equal(receipt.receipt.baseRevision, input.revision);
    assert.deepEqual(receipt.receipt.affectedSlideIds, ['256']);
    assert.equal((await tool('document_edit', input)).revision, receipt.revision);
    assert.equal((await live()).content.pptx.shape.name, next.name);
    for (const [direction, name, value] of [
      ['undo', before.content.pptx.shape.name, human.replacement], ['undo', before.content.pptx.shape.name, original],
      ['redo', before.content.pptx.shape.name, human.replacement], ['redo', next.name, human.replacement],
    ]) {
      const state = await dispatch('document.status');
      await dispatch('document.command', { direction, revision: state.revision });
      const current = await live();
      assert.equal(title(current), value);
      assert.equal(current.content.pptx.shape.name, name);
    }
    assert.ok(calls.includes('readPptxAgentView'));
    assert.deepEqual(calls.filter(f => f !== 'readPptxAgentView'), []);
    guard = false;
    const disk = await tool('document_read', { path, pptx: heading });
    assert.equal(disk.document.readSource, 'saved');
    assert.equal(title(disk), original);
    assert.deepEqual(readFileSync(path), bytes('07'));
    const old = await live();
    const attempt = { revision: old.document.revision, command: replace(human.replacement, 'Recovered'), requestId: 'recovery' };
    const write = engine.store.write;
    let fired = false;
    engine.store.write = function (update) {
      return write.call(this, state => {
        const result = update(state);
        if (state.documents?.find(doc => doc.id === id)?.revision > attempt.revision) {
          fired = true;
          throw new Error('simulated state failure');
        }
        return result;
      });
    };
    try { await assert.rejects(() => dispatch('document.command', attempt), /simulated state failure/u); }
    finally { engine.store.write = write; }
    assert.equal(fired, true);
    const restored = await live();
    assert.equal(restored.document.revision, attempt.revision);
    assert.equal(title(restored), human.replacement);
    assert.equal(restored.content.pptx.shape.name, next.name);
    await dispatch('document.command', attempt);
    assert.equal(title(await live()), 'Recovered');
    await dispatch('document.save');
    assert.equal(text(open(path, readFileSync(path))), 'Recovered');
  } finally {
    guard = false;
    await engine.close();
    if (home === undefined) delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR = home;
    rmSync(area, { recursive: true, force: true });
  }
});

test('K032 | every PPTX query scope reads both live and saved snapshots, including image access', async () => {
  const { RunningTree } = await from('tree', 'startup.js');
  const area = mkdtempSync(join(tmpdir(), 'mokrew-pptx-queries-'));
  const home = process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(area, 'home');
  const engine = new RunningTree(join(area, 'state'));
  try {
    const { id: workspace } = await engine.dispatch('workspace.add', { path: area });
    const invoke = async (name, input) => {
      let reply = await engine.dispatch('tool.invoke', { workspace, name, input });
      if (reply.detailResource) reply = JSON.parse(engine.resources.bytes(reply.detailResource).toString());
      if (!reply.ok) throw new Error(reply.text);
      return reply;
    };
    const query = async (target, pptx) => JSON.parse((await invoke('document_read', { ...target, pptx })).text);
    const documents = new Map();
    const playback = {scope:'playback', page:1, timeMs:0, history:[]};
    const cases = [
      ['07', undefined], ['07', { scope: 'slides', limit: 1 }], ['07', { scope: 'slide', page: 1 }],
      ['07', { scope: 'shape', page: 1, shapeId: '2' }], ['07', heading], ['07', { scope: 'table', ...tableTarget }],
      ['31', { scope: 'chart', page: 2, shapeId: '6', address: 'Review Data!B3' }],
      ['49', { scope: 'math', page: 1, shapeId: '4' }], ['67', { scope: 'diagram', page: 1, shapeId: '31' }],
      ['81', { scope: 'model3d', page: 1 }], ['05', { scope: 'notes', page: 1 }],
      ['52', { scope: 'comments', page: 1 }], ['55', { scope: 'timing', page: 1, detail: true }],
      ['07', { scope: 'styles' }], ['07', { scope: 'quality' }], ['07', { scope: 'template', page: 1 }],
      ['07', { scope: 'capabilities', ...tableTarget }],
      ['31', { scope: 'capabilities', page: 2, shapeId: '6', seriesIndex: 0, pointIndex: 1 }],
      ['07', { scope: 'master' }], ['57', { scope: 'auxiliary-master' }],
      ['07', { scope: 'search', query: 'North Pier' }], ['23', { scope: 'resources' }],
    ];
    for (const [n, selector] of cases) {
      const path = join(area, n + '.pptx');
      if (!documents.has(n)) {
        writeFileSync(path, bytes(n));
        documents.set(n, (await engine.dispatch('document.open', { workspace, path })).id);
      }
      const id = documents.get(n);
      calls.length = 0;
      guard = true;
      const live = await query({ id }, selector);
      guard = false;
      assert.ok(calls.length > 0 && calls.every(name => name === 'readPptxAgentView'));
      const saved = await query({ path }, selector);
      assert.equal(live.document.readSource, 'live');
      assert.equal(saved.document.readSource, 'saved');
      assert.equal(live.content.pptx.scope, selector?.scope ?? 'overview');
      assert.deepEqual(live.content.pptx, saved.content.pptx);
      if (selector?.scope === 'timing') {
        const view=await query({id},{...playback,snapshot:live.content.snapshot});
        const disk=await query({path},{...playback,snapshot:saved.content.snapshot});
        assert.equal(view.content.pptx.basis,'playback-events');
        assert.deepEqual(view.content.pptx,disk.content.pptx);
        assert.equal(disk.document.readSource,'saved');
        assert.equal(view.document.readSource,'live');
      }
      if (selector?.scope === 'chart') assert.equal(live.content.pptx.chart.sourceCell.value, 39);
      if (selector?.scope === 'search') assert.equal(live.content.pptx.matches.items[0].cell, tableTarget.cellId);
      if (selector?.scope === 'slides') {
        const pages = [live.content.pptx.slides.items[0].slideId];
        for (const offset of [1, 2]) {
          const more = await query({ id }, { ...selector, snapshot: live.content.snapshot, offset });
          pages.push(more.content.pptx.slides.items[0].slideId);
        }
        assert.deepEqual(pages, ['256', '257', '258']);
      }
      if (selector?.scope !== 'resources') continue;
      const resource = 'ppt/media/image.png';
      const page = async fields => {
        const result = await invoke('document_render', { ...fields, width: 640, page: 1 });
        const bytes = engine.resources.bytes(result.resources[0]);
        assert.equal(bytes.readUInt32BE(16), 640);
        assert.equal(bytes.readUInt32BE(20), 360);
        return JSON.parse(result.text);
      };
      const base = await page({ path, snapshot: saved.content.snapshot });
      guard = true;
      const draft = await page({ id, snapshot: live.content.snapshot });
      assert.equal(draft.sha256, base.sha256);
      assert.notEqual(draft.snapshot, base.snapshot);
      guard = false;
      const render = fields => invoke('document_render', { ...fields, resource });
      guard = true;
      const image = await render({ id, snapshot: live.content.snapshot });
      guard = false;
      assert.deepEqual(engine.resources.bytes(image.resources[0]), doc('23').readPreviewResource(resource).bytes);
      await render({ path, snapshot: saved.content.snapshot });
      await assert.rejects(() => render({ id, snapshot: saved.content.snapshot }), /快照/u);
      await assert.rejects(() => invoke('document_render', { id, resource: 'ppt/presentation.xml' }), /图像/u);
      await invoke('document_edit', { id, enterEdit: true, revision: live.document.revision, command: {
        kind: 'document.batch', commands: [
          { kind: 'presentation.setShapeName', slideId: '256', shapeId: '5', name: 'Updated image' },
          { kind: 'presentation.setImageCrop', slideId: '256', shapeId: '5', crop: { left: 22, right: 8, top: 3, bottom: 0 } },
          replace('Pressure gauge inspection', 'Unsaved inspection'),
        ],
      } });
      guard = true;
      const changed = await page({ id, slideId: '256' });
      assert.notEqual(changed.sha256, draft.sha256);
      assert.equal((await query({ id }, { scope: 'layout', page: 1, shapeId: '10' })).content.snapshot, changed.snapshot);
      await assert.rejects(() => page({ id, snapshot: live.content.snapshot }), /快照/u);
      guard = false;
      assert.equal((await page({ path })).sha256, base.sha256);
      const external = await query({ id }, { scope: 'comparison', against: { path } });
      assert.equal(external.content.pptx.baseline.snapshot, saved.content.snapshot);
      assert.equal(external.content.pptx.current.snapshot, changed.snapshot);
      assert.equal(external.content.pptx.counts.text, 1);
      assert.equal(external.content.pptx.counts.crop, 1);
      assert.equal(external.baseline.readSource, 'saved');
      assert.equal(external.document.readSource, 'live');
      const swapped = await query({ path }, { scope: 'comparison', against: { id } });
      assert.equal(swapped.content.pptx.counts.text, 1);
      assert.equal(swapped.content.pptx.baseline.snapshot, changed.snapshot);
      await assert.rejects(() => query({ id }, { scope: 'comparison', against: { id: 'missing' } }));
      await assert.rejects(() => query({ id }, { scope: 'comparison', against: { path }, baselineSnapshot: changed.snapshot }), /快照/u);
      await assert.rejects(() => render({ id, snapshot: live.content.snapshot }), /快照/u);
      await assert.rejects(() => query({ id }, { ...selector, snapshot: live.content.snapshot }), /快照/u);
    }
    // Require an exercised, pinned read for every public selector, including
    // newly added scopes. The original files are no longer reachable here.
    const index = await engine.dispatch('tool.catalog', { workspace });
    const modelSelector = index.find(t => t.name === 'document_read').parameters.properties.pptx;
    assert.equal(modelSelector.properties.scope.type,'string');
    const { documentContracts } = await from('growth.documents','tools/contracts.js');
    const declared = documentContracts.document_read.properties.pptx.properties.scope.enum;
    const id = documents.get('07');
    const last = await query({ id }, heading);
    await invoke('document_edit', { id, enterEdit:true, revision: last.document.revision, command:replace(original, 'Title available only in memory') });
    for (const n of documents.keys()) rmSync(join(area, n + '.pptx'));
    const more = [
      ['55', playback],
      ['07', { scope:'layout', page:1, shapeId:'2' }],
      ['07', { scope:'comparison' }], ['07', { scope:'delivery', page:1 }],
      ['07', { scope:'region', page:1, detail:true, region:{ x:4300000,y:3000000,width:20000,height:20000 } }],
      ['07', { scope:'plan', action:'split-table', ...tableTarget, rowsPerPage:3, headerRows:1 }],
    ];
    const observed = new Set(), pins = new Map();
    calls.length = 0;
    guard = true;
    for (const [n, selector] of [...cases,...more]) {
      const target = { id: documents.get(n) };
      if (!pins.has(n)) pins.set(n, (await query(target, undefined)).content.snapshot);
      const snapshot = pins.get(n);
      const result = await query(target, { ...selector, snapshot });
      assert.equal(result.document.readSource, 'live');
      assert.equal(result.content.snapshot, snapshot);
      assert.equal(result.document.astRevision, result.content.revision);
      assert.equal(result.content.pptx.scope, selector?.scope ?? 'overview');
      observed.add(result.content.pptx.scope);
      if (selector === heading) assert.equal(result.content.pptx.paragraphs.items[0].text, 'Title available only in memory');
    }
    assert.deepEqual([...observed].sort(), [...declared].sort());
    assert.ok(calls.length && calls.every(name => name === 'readPptxAgentView'));
  } finally {
    guard = false;
    await engine.close();
    if (home === undefined) delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR = home;
    rmSync(area, { recursive: true, force: true });
  }
});

test('K240–241 | continuation is bound to one AST and ranges include only matching run content', () => {
  const d = doc('07');
  astOnly(() => {
    const first = read(d, { scope: 'slides', limit: 1 });
    const selectors = [{ scope: 'slides' }, { scope: 'table', slideId: '256', shapeId: '5' },
      { scope: 'comments', page: 1 }, { scope: 'search', query: 'station' }];
    for (const selector of selectors) {
      assert.throws(() => read(d, { ...selector, offset: 1 }), /快照/u);
      read(d, { ...selector, offset: 1, snapshot: first.snapshot });
    }
    d.apply({ kind: 'presentation.addSlide', position: 0 });
    for (const selector of selectors) {
      assert.throws(() => read(d, { ...selector, offset: 1, snapshot: first.snapshot }), /快照/u);
    }
    const { snapshot } = read(d, { scope: 'slides', limit: 1 });
    assert.deepEqual([0, 1, 2, 3].map(offset =>
      read(d, { scope: 'slides', snapshot, offset, limit: 1 }).pptx.slides.items[0].slideId), ['259', '256', '257', '258']);
    const range = (start, end, target = heading) => read(d, { scope: 'text', ...target, range: { start, end } }).pptx;
    const title = range(9, 16);
    assert.equal(title.text, 'station');
    assert.deepEqual(title.runs.items.map(run => run.text), ['station']);
    assert.doesNotMatch(JSON.stringify(title), /Editable|station table/u);
    assert.equal(range(9, 9).runs.total, 0);
    assert.throws(() => range(0, 23), RangeError);
    assert.doesNotMatch(JSON.stringify(range(0, 5, tableTarget)), /Pier/u);
    d.apply({ kind: 'presentation.setTableCellText', ...tableTarget, paragraphs: [
      { runs: [{ text: 'North ' }, { text: 'Harbor', bold: true }] }, { runs: [{ text: 'e\u0301书' }] },
    ] });
    const cell = range(4, 15, tableTarget);
    assert.equal(cell.text, 'h Harbor\ne\u0301');
    assert.deepEqual(cell.runs.items.map(({ text, range }) => [text, range.start, range.end]),
      [['h ', 4, 6], ['Harbor', 6, 12], ['e\u0301', 13, 15]]);
    assert.equal(cell.runs.items[1].bold, true);
    assert.throws(() => range(13, 14, tableTarget), RangeError);
  });
});

const markFinal = { kind: 'presentation.setCustomProperty', name: '_MarkAsFinal', valueType: 'bool', value: true };
const resumeEditing = { kind: 'presentation.setCustomProperty', name: '_MarkAsFinal', remove: true };
test('K238 | final status survives reload and cannot be bypassed by a derived change or batch', () => {
  const d = doc('07');
  const edit = replace(original, 'Protected revision');
  const seal = d.apply(markFinal);
  const context = { parentTransactionId: seal.transactionId, baseRevision: seal.revision };
  const sealed = d.ast();
  astOnly(() => {
    for (const command of [edit, resumeEditing]) assert.throws(() => d.applyDerived(command, context), /定稿/u);
    assert.throws(() => d.apply({ kind: 'document.batch', commands: [resumeEditing, edit] }), /定稿/u);
    assert.equal(d.ast(), sealed);
    assert.equal(d.state().revision, seal.revision);
  });
  const restored = reopen(d);
  assert.throws(() => restored.apply(edit), /定稿/u);
  restored.apply(resumeEditing);
  restored.undo();
  assert.throws(() => restored.apply(edit), /定稿/u);
  restored.redo();
  restored.apply(edit);
  assert.equal(text(reopen(restored)), edit.replacement);
  const fresh = doc('07');
  assert.throws(() => fresh.apply({ kind: 'document.batch', commands: [markFinal, edit] }), /定稿/u);
  assert.equal(fresh.state().revision, 0);
});

test('K238–239, K242, K245, K253 | GUI and tool share mode, version, structural receipt and real incremental save', async () => {
  const { RunningTree } = await from('tree', 'startup.js');
  const area = mkdtempSync(join(tmpdir(), 'mokrew-pptx-service-'));
  const path = join(area, 'sample.pptx');
  const home = process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(area, 'home');
  writeFileSync(path, bytes('07'));
  const engine = new RunningTree(join(area, 'state'));
  try {
    const { id: workspace } = await engine.dispatch('workspace.add', { path: area });
    const { id } = await engine.dispatch('document.open', { workspace, path });
    const session = engine.tree.startById('mokrew.document.pptx').get(id).native;
    const status = () => engine.dispatch('document.status', { id });
    const manual = args => engine.dispatch('document.command', { id, ...args });
    const agent = async args => {
      let reply = await engine.dispatch('tool.invoke', { workspace, name: 'document_edit', input: { id, ...args } });
      if (reply.detailResource) reply = JSON.parse(engine.resources.bytes(reply.detailResource).toString());
      if (!reply.ok) throw new Error(reply.text);
      return JSON.parse(reply.text);
    };
    const savedRead = async selector => {
      const input = { path, pptx: { scope: 'slides', limit: 1, ...selector } };
      const reply = await engine.dispatch('tool.invoke', { workspace, name: 'document_read', input });
      if (!reply.ok) throw new Error(reply.text);
      return JSON.parse(reply.text).content;
    };
    const diskFirst = await savedRead();
    const fromPixels = await savedRead({ scope: 'region', page: 1, snapshot: diskFirst.snapshot,
      region: { x: 4300000, y: 3000000, width: 20000, height: 20000 } });
    assert.equal(fromPixels.pptx.hits.items[0].cellId, '5:cell:1:1');
    assert.equal((await savedRead({ offset: 1, snapshot: diskFirst.snapshot })).pptx.slides.items[0].slideId, '257');
    const command = { kind: 'presentation.setTableCellText', ...tableTarget, paragraphs: [{ runs: [{ text: 'Harbor' }] }] };
    const first = { command, revision: (await status()).revision };
    await assert.rejects(() => manual(first), /只读/u);
    await assert.rejects(() => agent(first), /只读/u);
    await assert.rejects(() => agent({ ...first, revision: first.revision + 1, enterEdit: true }));
    await assert.rejects(() => agent({ ...first, enterEdit: true, command: { ...command, cellId: 'absent' } }));
    assert.equal((await status()).mode, 'read');
    const before = session.ast();
    const trial = await agent({ ...first, dryRun: true, enterEdit: true });
    assert.equal(trial.preflight.valid, true);
    assert.equal(trial.preflight.requiresEdit, true);
    assert.equal(trial.preflight.wouldChange, true);
    assert.equal(trial.receipt, undefined);
    assert.equal(trial.preflight.quality, undefined);
    await assert.rejects(() => agent({ ...first, enterEdit: true, checkQuality: true }));
    const move = { kind: 'presentation.setShapeTransform', slideId: '256', shapeId: '2',
      bounds: { ...shape(session, '2').bounds, x: -19000 } };
    const proposed = { ...first, command: move, enterEdit: true, dryRun: true, checkQuality: true };
    const checked = await agent(proposed);
    await assert.rejects(() => manual({ ...proposed, enterEdit: false }), /只读/u);
    assert.equal(checked.preflight.quality.complete, true);
    assert.equal(checked.preflight.quality.introduced.items[0].excess.left, 19000);
    assert.doesNotMatch(JSON.stringify(checked.preflight.quality), /Editable station|North Pier|inverse|base64/iu);
    assert.equal(session.ast(), before);
    assert.equal((await status()).mode, 'read');
    assert.equal((await status()).cursor, 0);
    await assert.rejects(() => agent({ ...first, command: { ...command, cellId: 'absent' }, enterEdit: true, dryRun: true }));
    await assert.rejects(() => manual({ revision: first.revision, direction: 'undo', dryRun: true }));
    const request = { ...first, enterEdit: true, requestId: 'cell-1' };
    const written = await agent(request);
    assert.equal(written.mode, 'edit');
    assert.deepEqual(await agent(request), written);
    assert.equal(written.cursor, 1);
    const { receipt, revision } = written;
    assert.deepEqual(receipt.affectedSlideIds, ['256']);
    assert.deepEqual(trial.preflight.changes, receipt.changes);
    const nodeId = 'pptx:table-cell:256:5:5:cell:1:0';
    assert.deepEqual(receipt.changedNodeIds, ['pptx:shape:256:5', nodeId]);
    assert.deepEqual(receipt.changes, [{ kind: 'replace', nodeId, field: 'textBody' }]);
    assert.doesNotMatch(JSON.stringify(receipt), /Harbor|North Pier|inverse|base64/iu);
    for (const args of [first, { command }, { direction: 'undo' }, { direction: 'redo' }]) {
      await assert.rejects(() => manual(args), /版本|变更|更新/u);
    }
    await assert.rejects(() => agent({ revision, command: { kind: 'document.batch', commands: [
      replace(original, 'uncommitted'), { kind: 'presentation.deleteShape', slideId: '256', shapeId: 'missing' },
    ] } }));
    assert.equal(text(session), original);
    assert.equal((await status()).revision, revision);
    const same = await agent({ revision, command });
    assert.equal(same.receipt.changed, false);
    assert.equal(same.revision, revision);
    const sealed = await manual({ revision, command: markFinal });
    const blocked = { revision: sealed.revision, command: replace(original, 'Changed') };
    await assert.rejects(() => manual(blocked), /定稿/u);
    await assert.rejects(() => manual({ ...blocked, dryRun: true }), /定稿/u);
    await assert.rejects(() => agent(blocked), /定稿/u);
    assert.equal((await status()).cursor, 2);
    const resumed = await manual({ revision: sealed.revision, command: resumeEditing });
    await manual({ revision: resumed.revision, command: blocked.command });
    assert.deepEqual(readFileSync(path), bytes('07'));
    assert.equal(session.lastCompilation(), undefined);
    await engine.dispatch('document.save', { id });
    const saved = readFileSync(path);
    const stats = session.lastCompilation();
    await assert.rejects(() => savedRead({ offset: 1, snapshot: diskFirst.snapshot }), /快照/u);
    assert.notEqual((await savedRead()).snapshot, diskFirst.snapshot);
    assert.equal(stats.archiveMode, 'incremental');
    assert.ok(stats.regeneratedCount > 0);
    assert.ok(stats.reusedCount > 0);
    assert.ok(stats.changedParts.includes('ppt/slides/slide1.xml'));
    assert.deepEqual(unzipSync(saved), unzipSync(session.serialize({ archiveMode: 'full' })));
    assert.equal(text(open('saved.pptx', saved)), 'Changed');
    assert.equal((await status()).dirty, false);

    const quality = async () => {
      const input = { id, pptx: { scope: 'quality', slideId: '256', issueKind: 'overflow' } };
      const reply = await engine.dispatch('tool.invoke', { workspace, name: 'document_read', input });
      assert.equal(reply.ok, true, reply.text);
      return JSON.parse(reply.text).content;
    };
    const proper = shape(session, '2').bounds;
    const fix = { kind: 'document.batch', commands: [{ ...move, bounds: proper },
      { kind: 'presentation.setShapeName', slideId: '256', shapeId: '2', name: 'Corrected title' }] };
    const initialMove = await manual({ revision: (await status()).revision, command: move });
    const reported = await quality();
    assert.equal(reported.pptx.issues.items[0].shapeId, '2');
    const dry = { revision: initialMove.revision, command: fix, dryRun: true, checkQuality: true };
    assert.equal((await agent(dry)).preflight.quality.resolved.total, 1);
    const competing = await manual({ revision: dry.revision, command: { ...move, bounds: { ...move.bounds, x: -35000 } } });
    await assert.rejects(() => agent({ revision: dry.revision, command: fix }), /版本|变更|更新/u);
    assert.equal((await quality()).pptx.issues.items[0].excess.left, 35000);
    const current = await agent({ ...dry, revision: competing.revision });
    assert.equal(current.preflight.quality.resolved.items[0].excess.left, 35000);
    const correction = { revision: current.preflight.baseRevision, command: fix, requestId: 'confirmed-correction' };
    const done = await agent(correction);
    assert.deepEqual(await agent(correction), done);
    assert.equal((await quality()).pptx.issues.total, 0);
    assert.equal(shape(session, '2').name, 'Corrected title');
    await manual({ direction: 'undo', revision: done.revision });
    assert.equal((await quality()).pptx.issues.items[0].excess.left, 35000);
    assert.notEqual(shape(session, '2').name, 'Corrected title');
    assert.deepEqual(readFileSync(path), saved);
    await engine.dispatch('document.discard', { id });
    const reopened = await engine.dispatch('document.open', { workspace, path });
    assert.notEqual(reopened.id, id);
    await assert.rejects(() => manual(request));
    const latest = await engine.dispatch('document.status', { id: reopened.id });
    assert.equal(latest.dirty, false);
    assert.equal(latest.cursor, 0);
    assert.deepEqual(readFileSync(path), saved);
  } finally {
    await engine.close();
    if (home === undefined) delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR = home;
    rmSync(area, { recursive: true, force: true });
  }
});

test('K243 | copy stays local, detached clipboard contains only selected pages from copy time', async () => {
  const { PptxSlideClipboard } = await runtime('slideClipboard.js');
  const slideClipboard = new PptxSlideClipboard();
  const d = open('copy.pptx', bytes('07'), { slideClipboard });
  const second = open('new.pptx', bytes('07'), { slideClipboard });
  const copy = (owner, args) => owner.preview({ view: 'slide-clipboard', ...args });
  const ids = ['256'];
  const { token } = astOnly(() => {
    d.apply(replace(original, 'Captured at copy time'));
    const selection = copy(d, { slideIds: ids });
    assert.deepEqual(Object.keys(selection).sort(), ['count', 'token']);
    ids.push('257');
    const plan = copy(d, { token: selection.token, sameDocument: true });
    assert.deepEqual(plan.duplicateIds, ['256']);
    assert.equal(plan.dataBase64, undefined);
    d.apply({ kind: 'presentation.duplicateSlide', slideId: plan.duplicateIds[0], position: 1 });
    assert.equal(shape(d, '2', 1).text, 'Captured at copy time');
    d.undo();
    d.apply(replace('Captured at copy time', 'Modified after copy'));
    d.apply({ kind: 'presentation.deleteSlide', slideId: '256' });
    return selection;
  });
  assert.throws(() => copy(second, { token: 'expired' }));
  const clip = astOnly(() => copy(d, { token, sameDocument: true }));
  assert.equal(d.lastCompilation(), undefined);
  const data = Buffer.from(clip.dataBase64, 'base64');
  const parts = unzipSync(data);
  for (const path of ['ppt/slides/slide2.xml', 'ppt/slides/slide3.xml', 'docProps/core.xml', 'docProps/thumbnail.jpeg']) {
    assert.equal(parts[path], undefined);
  }
  const selected = open('fragment.pptx', data);
  assert.equal(text(selected), 'Captured at copy time');
  assert.equal(selected.ast().presentation.slides.length, 1);
  calls.length = 0;
  d.apply({ kind: 'presentation.importSlides', ...clip, position: 0, theme: 'destination', preferExistingLayout: true });
  // Parse the detached input once. No target compilation or target reload.
  assert.deepEqual(calls, ['parsePptxPresentationAst']);
  assert.equal(shape(reopen(d), '2').text, 'Captured at copy time');
  d.close();
  assert.throws(() => copy(d, { token }), /closed/u);
  const detached = copy(second, { token });
  assert.deepEqual(detached.slideNumbers, [1]);
  assert.equal(text(open('detached.pptx', Buffer.from(detached.dataBase64, 'base64'))), 'Captured at copy time');
  const next = copy(second, { slideIds: ['258', '256'] });
  assert.throws(() => copy(second, { token }));
  const pair = open('pair.pptx', Buffer.from(copy(second, next).dataBase64, 'base64'));
  assert.deepEqual(pair.ast().presentation.slides.map(page => page.id), ['258', '256']);
  second.close();
});

test('K264 | trial and commit share validation, without reserving IDs or affecting undo/redo', () => {
  const d = doc('07');
  const add = { kind: 'presentation.addSlide', position: 1 };
  astOnly(() => {
    const origin = d.ast();
    const proposed = d.preflight(add);
    assert.equal(d.ast(), origin);
    assert.equal(d.state().canUndo, false);
    assert.deepEqual(d.apply(add).changedNodeIds, proposed.changedNodeIds);
    assert.ok(d.undo());
    assert.throws(() => d.preflight(add, { baseRevision: 0 }), /stale/u);
    for (const invalid of [
      { kind: 'presentation.deleteShape', slideId: '256', shapeId: 'missing' },
      { kind: 'presentation.setTableCellText', ...tableTarget, cellId: 'absent', paragraphs: [] },
      { kind: 'document.batch', commands: [add, { ...add, position: -1 }] },
    ]) {
      let message;
      assert.throws(() => d.preflight(invalid), error => { message = error.message; return true });
      assert.throws(() => d.apply(invalid), error => error.message === message);
    }
    assert.equal(d.state().canRedo, true);
    assert.equal(d.state().revision, 2);
    assert.equal(d.lastCompilation(), undefined);
  });
});

test('K248/250/273 | geometry uses transformed frames, clips overlaps and separates delivery warnings', async () => {
  const { inspectPptxQuality } = await runtime('ast/quality.js');
  const drawing = (id, x, y, width, height, extra = {}) => ({ id, type: 'shape', bounds: { x, y, width, height }, ...extra });
  const slide = { id: 'page', hidden: true, comments: [{}], elements: [
    drawing('partial', -10, -5, 20, 20),
    drawing('outside', 105, 30, 5, 20),
    drawing('rotation', 5, 18, 10, 30, { rotation: 90 }),
    drawing('art', -1, -1, 102, 102, { decorative: true }),
    drawing('line', 0, 10, 20, 0, { type: 'connector' }),
    drawing('empty', 25, 25, 0, 0),
    drawing('hidden', -400, -400, 30, 30, { hidden: true }),
    drawing('group', 60, 40, 40, 40, { childBounds: { x: 10, y: 10, width: 20, height: 20 }, children: [
      drawing('child', 20, 10, 10, 10, { flipHorizontal: true, children: [drawing('nested', -5, 2, 10, 6)] }),
    ] }),
    drawing('lower', 5, 5, 30, 30, { text: 'one' }),
    drawing('upper', 20, 5, 30, 30, { text: 'two' }),
    drawing('cover', 10, 10, 5, 5, { text: 'three' }),
    drawing('transparent', 5, 5, 30, 30, { text: 'invisible', opacity: 0 }),
    drawing('frame', 5, 5, 30, 30, { text: 'decoration', decorative: true }),
    drawing('object', 45, 45, 30, 30, { type: 'image', resourceId: 'lost.png',
      clickAction: { kind: 'slide', targetSlideId: 'lost' } }),
  ] };
  const inspect = filter => inspectPptxQuality({ slides: [slide], slideSize: { width: 100, height: 100 } }, [], undefined, 0, 100, filter);
  const report = inspect();
  assert.deepEqual(report.totals, { 'invalid-frame': 1, 'hidden-slide': 1, comments: 1, overflow: 3, outside: 1, bleed: 1, 'text-overlap': 2,
    'missing-resource': 1, 'broken-link': 1 });
  const at = id => report.issues.items.find(i => i.shapeId === id);
  assert.deepEqual(at('partial').excess, { left: 10, top: 5, right: 0, bottom: 0 });
  assert.equal(at('partial').visibleRatio, 0.375);
  assert.equal(at('rotation').excess.left, 5);
  assert.equal(at('nested').excess.right, 10);
  assert.deepEqual(at('nested').groupPath, ['group', 'child']);
  assert.equal(at('line'), undefined);
  assert.equal(at('hidden'), undefined);
  assert.equal(inspect('text-overlap').issues.items.find(item => item.otherShapeId === 'upper').ratio, 0.5);
  assert.equal(inspect('text-overlap').issues.items.find(item => item.otherShapeId === 'cover').ratio, 1);
  assert.ok(report.unchecked.includes('glyph-coverage'));
});

test('K248/253 | check live AST, undo and recheck, reject stale quality pagination', () => {
  const d = doc('07');
  const inspect = options => read(d, { scope: 'quality', ...options });
  astOnly(() => {
    assert.equal(inspect().pptx.issues.total, 0);
    const moved = id => ({ kind: 'presentation.setShapeTransform', slideId: '256', shapeId: id,
      bounds: { ...shape(d, id).bounds, x: -19000 } });
    d.apply({ kind: 'document.batch', commands: [moved('2'), moved('3')] });
    const { pptx, snapshot } = inspect({ slideId: '256', issueKind: 'overflow', limit: 1 });
    assert.equal(pptx.issues.total, 2);
    assert.equal(pptx.issues.items[0].excess.left, 19000);
    assert.equal(inspect({ page: 1, offset: 1, snapshot, issueKind: 'overflow' }).pptx.issues.items[0].shapeId, '3');
    assert.equal(inspect({ page: 2 }).pptx.issues.total, 0);
    assert.throws(() => inspect({ issueKind: 'unrecognized' }));
    assert.equal(d.undo(), true);
    assert.throws(() => inspect({ offset: 1, snapshot }), /快照/u);
    assert.equal(inspect().pptx.issues.total, 0);
    assert.equal(d.state().dirty, false);
  });
});

test('K012/071 | initial AST supports zero or one slide, native first slide and cold reload', async () => {
  const { createInitialPptxAst } = await runtime('ast/initial.js');
  const { compileInitialPptx } = await runtime('compiler/initial.js');
  const { readPptxAgentView } = await runtime('ast/agentView.js');
  assert.throws(() => createInitialPptxAst(2), RangeError);
  const seed = astOnly(() => createInitialPptxAst(0));
  const overview = readPptxAgentView(seed).pptx;
  assert.deepEqual([overview.masterCount, overview.layoutCount, overview.slides.total], [1, 2, 0]);
  assert.throws(() => { seed.presentation.layouts[1].elements[0].bounds.width = 1 }, TypeError);
  const empty = compileInitialPptx(seed);
  assert.ok(!Object.keys(unzipSync(empty)).some(part => part.startsWith('ppt/slides/')));
  const d = open('start.pptx', empty);
  assert.equal(d.ast().presentation.slideCount, 0);
  assert.equal((await d.validateSchema({})).invalidParts, 0);
  const layoutPartPath = seed.presentation.layouts[1].partPath;
  astOnly(() => {
    d.apply({ kind: 'presentation.addSlide', layoutPartPath, position: 0, name: 'First' });
    assert.equal(d.ast().presentation.slides[0].layout.partPath, layoutPartPath);
    d.undo();
    assert.equal(read(d, { scope: 'overview' }).pptx.slides.total, 0);
    d.redo();
    d.apply({ kind: 'presentation.addTextShape', slideId: d.ast().presentation.slides[0].id, text: 'First title',
      bounds: { x: 762000, y: 457200, width: 10668000, height: 1066800 } });
  });
  const restored = reopen(d);
  const { slides } = restored.ast().presentation;
  assert.equal(slides.length, 1);
  assert.equal(slides[0].layout.partPath, layoutPartPath);
  assert.equal(slides[0].master.partPath, seed.presentation.masters[0].partPath);
  assert.ok(slides[0].elements.some(s => s.text === 'First title'));
  assert.equal((await restored.validateSchema({})).invalidParts, 0);
  const ordinary = open('ordinary.pptx', compileInitialPptx(createInitialPptxAst()));
  assert.equal(ordinary.ast().presentation.slides.length, 1);
  assert.deepEqual(ordinary.ast().presentation.slideSize, seed.presentation.slideSize);
});

test('K254–255/263–265 | template and native limits follow the live object, not its display name', async () => {
  const d = doc('07');
  const c = doc('31');
  const { slideTemplate, objectCapabilities } = await runtime('ast/inspection.js');
  const cap = (owner, ids) => read(owner, { scope: 'capabilities', ...ids }).pptx.capabilities;
  const operation = (caps, kind) => caps.operations.find(item => item.command === 'presentation.' + kind);
  const current = d.ast().presentation;
  const template = current.layouts.find(l => l.elements.filter(e => e.placeholder?.type === 'body').length === 2);
  const { master, partPath } = template;
  astOnly(() => {
    const result = read(d, { scope: 'template', page: 1, layoutPartPath: partPath, masterPartPath: master.partPath }).pptx;
    assert.ok(result.roles.includes('content'));
    assert.deepEqual(result.slots.items.filter(s => s.type === 'body').map(s => s.index), [1, 2]);
    assert.throws(() => read(d, { scope: 'template', page: 1, layoutPartPath: partPath, masterPartPath: 'other' }));
    assert.ok(read(d, { scope: 'template', page: 1 }).pptx.reasons.includes('freeform-content'));
    const slot = template.elements[1];
    const repeated = { ...template, effectiveElements: [slot, { ...slot, id: 'copy' }] };
    const ambiguous = slideTemplate({ ...current, layouts: [repeated] }, current.slides[0], partPath, undefined);
    assert.ok(ambiguous.slots.every(s => s.status === 'ambiguous' && !s.shapeId));
    const table = cap(d, tableTarget);
    assert.equal(operation(table, 'setTableCellText').target.cellId, tableTarget.cellId);
    const point = { page: 2, shapeId: '6', seriesIndex: 0, pointIndex: 1 };
    const fill = operation(cap(c, point), 'setChartElementFill');
    assert.equal(fill.status, 'candidate');
    const edit = { kind: fill.command, ...fill.target, slideId: c.ast().presentation.slides[1].id, shapeId: '6', color: '#BACDEF' };
    assert.equal(c.preflight(edit).changed, true);
    assert.equal(operation(cap(c, { ...point, pointIndex: 4000 }), 'setChartElementFill').reason, 'missing-point');
    assert.throws(() => c.preflight({ ...edit, pointIndex: 4000 }));
    assert.throws(() => cap(d, { ...tableTarget, pointIndex: 1 }));
    const inspect = shape => objectCapabilities(current, shape, {}, false);
    assert.equal(inspect({ type: 'unknown' }).editing, 'preserve-only');
    assert.equal(inspect({ type: 'image', locks: { noSelect: true } }).editing, 'blocked');
    assert.equal(inspect({ type: 'video', externalSource: 'clip.mp4' }).preview, 'external-dependency');
    d.apply(markFinal);
    assert.equal(cap(d, tableTarget).reason, 'marked-final');
    d.undo();
    assert.equal(cap(d, tableTarget).editing, 'partial');
  });
});

test('K244 | staged drawings, trigger and connector copy do not materialize a presentation', () => {
  const d = doc('19');
  const titles = ['Transfer trigger', 'Transfer destination', 'Transfer path', 'Transfer diagram'];
  const drawings = page => titles.map(name => page.elements.find(el => el.name === name));
  const [origin, dest] = d.ast().presentation.slides;
  const originalIds = drawings(origin).map(item => item.id);
  astOnly(() => {
    d.apply(replace('Release', 'First copy'));
    d.apply({ ...replace('Station', 'Other page'), slideId: dest.id });
    const { dataBase64, hasTiming } = d.preview({ view: 'shape-clipboard', slideId: origin.id, shapeIds: originalIds });
    assert.equal(hasTiming, true);
    const parts = unzipSync(Buffer.from(dataBase64, 'base64'));
    assert.equal(parts[dest.partPath], undefined);
    d.apply(replace('First copy', 'Later edits'));
    d.apply({ kind: 'presentation.pasteShapes', slideId: dest.id, dataBase64, sameDocument: true });
    const pasted = d.ast().presentation.slides[1];
    const [trigger, target, connector] = drawings(pasted);
    assert.equal(trigger.text, 'First copy');
    assert.equal(drawings(d.ast().presentation.slides[0])[0].text, 'Later edits');
    assert.equal(connector.startConnection.shapeId, trigger.id);
    assert.equal(connector.endConnection.shapeId, target.id);
    assert.equal(pasted.animations.find(item => item.targetShapeId === target.id).triggerShapeId, trigger.id);
    assert.equal(d.lastCompilation(), undefined);
  });
  const cold = reopen(d);
  assert.equal(drawings(cold.ast().presentation.slides[1])[0].text, 'First copy');
});

test('K245 | repeated incremental saves keep the original compressed media payload', async () => {
  const { readOoxmlArchive } = await from('document', 'opc/opc/package.js');
  function compressed(input) {
    let image;
    readOoxmlArchive(input, {}, undefined, (path, record) => {
      if (path === 'ppt/media/image.png') image = Buffer.from(record.payload);
    });
    assert.ok(image?.length);
    return image;
  }
  const original = bytes('23');
  const image = compressed(original);
  const d = open('picture.pptx', original, { archiveMode: 'incremental' });
  for (const name of ['Photo 1', 'Photo 2']) {
    d.apply({ kind: 'presentation.setShapeName', slideId: '256', shapeId: '5', name });
    const output = d.save();
    assert.equal(d.lastCompilation().archiveMode, 'incremental');
    assert.deepEqual(compressed(output), image);
    assert.equal(d.state().dirty, false);
    assert.equal(shape(open('saved.pptx', output), '5').name, name);
  }
});

test('K260 | live text-run inventory distinguishes slide, table and theme references', async () => {
  const d = doc('07');
  const { inspectTextStyles } = await runtime('ast/inspection.js');
  const styles = selector => read(d, { scope: 'styles', page: 1, ...selector });
  astOnly(() => {
    const first = styles({ limit: 2 });
    const all = styles({ limit: 100 }).pptx;
    assert.equal(all.runs.total, all.counts.slide + all.counts.table);
    assert.ok(all.runs.items.some(item => item.cellId === tableTarget.cellId && item.text === 'North Pier'));
    const rows = [...first.pptx.runs.items];
    while (rows.length < all.runs.total) {
      const page = styles({ snapshot: first.snapshot, offset: rows.length, limit: 2 }).pptx;
      assert.deepEqual(page.counts, all.counts);
      assert.ok(page.runs.items.length);
      rows.push(...page.runs.items);
    }
    assert.deepEqual(rows, all.runs.items);
    const title = report => report.runs.items.find(item => item.shapeId === '2');
    assert.equal(title(all).effective.fontSize, 34);
    d.apply({ kind: 'presentation.formatTextRange', slideId: '256', shapeId: '2', style: { fontSize: 26 } });
    const now = styles({}).pptx;
    assert.equal(title(now).effective.fontSize, 26);
    assert.notDeepEqual(now.sizes, all.sizes);
    const source = { id: 's', theme: { fonts: { majorLatin: 'Example' } }, elements: [
      { id: 'a', textBody: { paragraphs: [{ runs: [{ text: 'A', fontFamily: '+mj-lt' }] }] } },
    ] };
    const theme = inspectTextStyles({ slides: [source] }, 0, 0, 20);
    assert.equal(theme.themeReferences, 1);
    assert.equal(theme.unresolvedFonts, 0);
    assert.equal(theme.runs.items[0].effective.fontFamily, 'Example');
  });
});

function withoutArchives(run) {
  const operations = [];
  globalThis.__pptxZipProbe = name => operations.push(name);
  try { return astOnly(run); }
  finally {
    delete globalThis.__pptxZipProbe;
    assert.deepEqual(operations, []);
  }
}
function nativeDrawing(d, shapeIds, purpose = 'copy', slideId = '256') {
  const capture = d.preview({ view: 'shape-clipboard', native: true, purpose, slideId, shapeIds });
  assert.ok(capture.token);
  assert.equal(capture.count, shapeIds.length);
  assert.deepEqual(Object.keys(capture).filter(k => !['token','count','hasTiming','loss'].includes(k)), []);
  return capture.token;
}
const pasteDrawing = (clipboardToken, slideId = '257') => ({ kind: 'presentation.pasteShapes', slideId, clipboardToken });
function transferCopy(slide, names, wanted) {
  const [trigger, target, connector] = names;
  assert.equal(trigger.text, wanted);
  assert.equal(connector.startConnection.shapeId, trigger.id);
  assert.equal(connector.endConnection.shapeId, target.id);
  assert.equal(slide.animations.find(item => item.targetShapeId === target.id)?.triggerShapeId, trigger.id);
}

test('K052 | duplicateShapes maps the whole selection before resolving connectors and effects', () => {
  const d = doc('19');
  const originalCount = d.ast().presentation.slides[0].elements.length;
  const assertGraph = d => {
    const slide = d.ast().presentation.slides[0];
    const copies = slide.elements.slice(originalCount);
    assert.equal(copies.length, 4);
    assert.deepEqual(copies.map(el => el.name), ['Transfer trigger', 'Transfer destination', 'Transfer path', 'Transfer diagram']);
    assert.notEqual(copies[3].resourceId, shape(d, '9').resourceId);
    assert.notEqual(copies[3].relationshipId, shape(d, '9').relationshipId);
    assert.equal(copies[3].pictureSources.embedded.resourceId, copies[3].resourceId);
    assert.equal(read(d, { scope: 'quality', issueKind: 'missing-resource' }).pptx.issues.total, 0);
    transferCopy(slide, copies, 'Checkpoint');
    assert.equal(slide.animations.length, 3);
    assert.equal(slide.animations.find(a => a.targetShapeId === '5').triggerShapeId, '4');
  };
  withoutArchives(() => {
    d.apply(replace('Release', 'Checkpoint'));
    const before = d.ast();
    d.apply({ kind: 'presentation.duplicateShapes', slideId: '256', shapeIds: ['8','5','4','9'], dx: 150000, dy: 210000 });
    d.apply(replace('Checkpoint', 'Changed after copy'));
    d.undo();
    assertGraph(d);
    d.undo();
    assert.equal(d.ast(), before);
    d.redo();
    assertGraph(d);
  });
  assertGraph(reopen(d));
});

test('K052 K244 | native copy survives source edits, branch replay, retries, undo and a missing resource', () => {
  const d = doc('19'), cold = doc('19');
  const ids = ['4','5','8','9'];
  const first = replace('Release', 'Frozen selection');
  const later = replace('Frozen selection', 'Changed after copying');
  const graph = (d, repeat = false) => {
    const page = d.ast().presentation.slides[1];
    transferCopy(page, page.elements.slice(4, 7), 'Frozen selection');
    if (repeat) transferCopy(page, page.elements.slice(8, 11), 'Frozen selection');
    assert.equal(new Set(page.elements.map(el => el.id)).size, page.elements.length);
  };
  withoutArchives(() => {
    d.apply(first);
    const command = pasteDrawing(nativeDrawing(d, ids));
    d.apply(later);
    const prior = d.ast();
    assert.throws(() => d.apply({ ...command, dataBase64: 'external' }), /clipboard source/);
    assert.equal(d.preflight(command).changed, true);
    assert.equal(d.ast(), prior);
    d.apply(command);
    const retired = d.ast().presentation.slides[1].elements[4].id;
    d.undo();
    assert.equal(d.ast(), prior);
    const retry = { baseRevision: d.state().revision, requestId: 'copy-into-branch' };
    const receipt = d.apply(command, retry);
    assert.notEqual(d.ast().presentation.slides[1].elements[4].id, retired);
    assert.equal(d.apply(command, retry), receipt);
    const record = JSON.parse(JSON.stringify(receipt.replayCommand));
    assert.equal(record.kind, 'pptx.internal.clipboard');
    assert.deepEqual(record.snapshots[0][1].fragment.assets.map(a => a.part), ['ppt/media/image1.png']);
    assert.ok(!JSON.stringify(record).includes('Unselected tracking label'));
    assert.throws(() => d.apply(record));
    graph(d);
    d.apply(command);
    graph(d, true);
    nativeDrawing(d, ['6']);
    assert.throws(() => d.apply(command), /失效/);
    cold.apply(first);
    cold.apply(later);
    const start = cold.ast();
    const damaged = structuredClone(record);
    damaged.snapshots[0][1].fragment.assets = [];
    assert.throws(() => cold.replay(damaged), /referenced part/);
    assert.equal(cold.ast(), start);
    cold.replay(record);
    graph(cold);
    assert.equal(cold.ast().presentation.slides[1].elements[4].id, d.ast().presentation.slides[1].elements[4].id);
  });
  graph(reopen(d), true);
  graph(reopen(cold));
  // Verify that both sides of the no-archive assertion are actually hooked.
  const seen = new Set();
  globalThis.__pptxZipProbe = name => seen.add(name);
  try { reopen(cold); } finally { delete globalThis.__pptxZipProbe; }
  assert.ok(seen.has('readOoxmlArchive') && seen.has('writeOoxmlArchive'));
});

test('K244 | scoped brushes capture only the style or effect, separate from a cross-document copy', async () => {
  const { PptxDrawingClipboard } = await runtime('drawingClipboard.js');
  const drawingClipboard = new PptxDrawingClipboard();
  const make = () => open('brush.pptx', bytes('20'), { drawingClipboard });
  const d = make(), target = make(), isolated = doc('20');
  const from = shape(d, '4'), to = shape(d, '4', 1);
  const animation = d.ast().presentation.slides[0].animations[0];
  const painted = d => {
    assert.equal(shape(d, '4', 1).text, to.text);
    assert.deepEqual(shape(d, '4', 1).fill, from.fill);
    const effect = d.ast().presentation.slides[1].animations[0];
    for (const key of ['durationMs', 'delayMs', 'preset', 'presetClass', 'trigger']) assert.equal(effect[key], animation[key]);
  };
  withoutArchives(() => {
    const copy = pasteDrawing(nativeDrawing(d, ['4']));
    const format = { kind: 'presentation.paintShapeFormat', slideId: '257', shapeId: '4', clipboardToken: nativeDrawing(d, ['4'], 'format') };
    const timing = { ...format, kind: 'presentation.paintShapeAnimation', clipboardToken: nativeDrawing(d, ['4'], 'animation') };
    assert.throws(() => isolated.apply(copy), /失效/);
    assert.throws(() => d.apply(pasteDrawing(format.clipboardToken)), /失效/);
    assert.throws(() => target.apply({ ...format, sameDocument: true }), /失效/);
    d.apply({ kind: 'presentation.setShapeStyle', slideId: '256', shapeId: '4', fill: { color: '#ABCDEF' } });
    const before = d.ast();
    const result = d.apply({ kind: 'document.batch', commands: [format, timing] });
    assert.ok(!JSON.stringify(result.replayCommand).includes(from.text));
    painted(d);
    d.undo();
    assert.equal(d.ast(), before);
    d.redo();
    painted(d);
    d.close();
    assert.throws(() => target.apply(timing), /失效/);
    const pasted = target.apply({ ...copy, sameDocument: true });
    assert.equal(pasted.replayCommand.snapshots[0][1].sameDocument, false);
    assert.deepEqual(target.ast().presentation.slides[1].elements.at(-1).fill, from.fill);
  });
  assert.deepEqual(reopen(target).ast().presentation.slides[1].elements.at(-1).fill, from.fill);
});

test('K052 K244 | copy of an unsaved nested group survives cut, undo and cold reload', () => {
  const d = doc('85');
  function group(d) {
    const outer = d.ast().presentation.slides[0].elements.at(-1);
    const [first, second, link] = outer.children[0].children;
    assert.equal(first.text, 'New intake');
    assert.equal(link.startConnection.shapeId, first.id);
    assert.equal(link.endConnection.shapeId, second.id);
  }
  withoutArchives(() => {
    d.apply({ ...replace('Blueprint intake', 'New intake'), slideId: '258' });
    const token = nativeDrawing(d, ['79'], 'copy', '258');
    d.apply({ kind: 'presentation.deleteShape', slideId: '258', shapeId: '79' });
    d.apply(pasteDrawing(token, '256'));
    group(d);
    d.undo();
    d.redo();
    group(d);
  });
  group(reopen(d));
});

test('K253 | compare candidate quality without publishing, reject stale fixes and undo a confirmed batch', async () => {
  const d = doc('23');
  const inspect = () => read(d, { scope: 'quality', slideId: '256', issueKind: 'outside' }).pptx.issues;
  const image = shape(d, '5');
  const move = bounds => ({ kind: 'presentation.setShapeTransform', slideId: '256', shapeId: image.id, bounds });
  const outside = x => move({ ...image.bounds, x: -image.bounds.width - image.bounds.height - x });
  const fix = { kind: 'document.batch', commands: [move(image.bounds),
    { kind: 'presentation.setShapeName', slideId: '256', shapeId: image.id, name: 'Back on the page' }] };
  withoutArchives(() => {
    d.apply(outside(1000));
    assert.equal(inspect().items[0].shapeId, image.id);
    const before = d.ast(), state = d.state();
    const options = { checkQuality: true, baseRevision: state.revision };
    const change = d.preflight(outside(2000), options).quality;
    assert.equal(change.changed.total, 1);
    assert.equal(change.changed.items[0].before.excess.left + 1000, change.changed.items[0].after.excess.left);
    const trial = d.preflight(fix, options);
    assert.equal(trial.quality.complete, true);
    assert.ok(trial.quality.unchecked.includes('text-overflow'));
    assert.equal(trial.quality.resolved.items[0].code, 'outside');
    assert.equal(trial.quality.resolved.items[0].shapeId, image.id);
    assert.equal(trial.quality.after.totals.outside, undefined);
    assert.equal(d.ast(), before);
    assert.deepEqual(d.state(), state);
    d.apply(outside(3000));
    const raced = d.ast();
    assert.throws(() => d.apply(fix, { baseRevision: state.revision }), /stale/);
    assert.equal(d.ast(), raced);
    const verified = d.preflight(fix, { checkQuality: true });
    const confirmed = { baseRevision: verified.baseRevision, requestId: 'move-image-back' };
    const result = d.apply(fix, confirmed);
    assert.equal(d.apply(fix, confirmed), result);
    assert.equal(inspect().total, 0);
    assert.equal(shape(d, '5').name, 'Back on the page');
    assert.equal(d.lastCompilation(), undefined);
    d.undo();
    assert.equal(d.ast(), raced);
    assert.equal(inspect().total, 1);
    d.redo();
  });
  assert.deepEqual(shape(reopen(d), '5').bounds, image.bounds);
  const { comparePptxQuality } = await runtime('ast/quality.js');
  const many = { resourcePaths: [], presentation: { slideSize: { width: 100, height: 100 },
    slides: [{ id: 'page', elements: Array.from({ length: 4097 }, (_, i) => ({ id: String(i), type: 'shape' })) }] } };
  const limited = comparePptxQuality(many, d.ast());
  assert.equal(limited.complete, false);
  assert.equal(limited.reason, 'issue-limit');
  assert.equal(limited.resolved, undefined);
});

function pasteCapturedSlides(d, token, position = 0) {
  const plan = d.preview({ view: 'slide-clipboard', sameDocument: true, native: true, token });
  assert.deepEqual(plan, { clipboardToken: token });
  return d.apply({ kind: 'presentation.importSlides', position, theme: 'destination', preferExistingLayout: true, ...plan });
}

function isolatedDonor(run) {
  const operations = [];
  calls.length = 0;
  globalThis.__pptxZipProbe = name => operations.push(name);
  try { return run(); }
  finally {
    delete globalThis.__pptxZipProbe;
    assert.deepEqual(operations, []);
    assert.deepEqual(calls, ['parsePptxPresentationAst']);
  }
}

test('K243 | cut with a new author, legacy comments, replies and notes rebinds only the selected page', () => {
  const d = doc('52');
  const [first, second] = d.ast().presentation.slides;
  const thread = first.modernComments[0];
  const reply = 'Captured reply by a new author';
  const check = d => {
    const [pasted, other] = d.ast().presentation.slides;
    assert.notEqual(pasted.id, first.id);
    assert.equal(pasted.notes.text, 'Captured notes');
    assert.equal(other.notes.text, second.notes.text);
    assert.deepEqual(pasted.comments.map(c => c.authorName), ['Mira Quay', 'Jun Narrows']);
    assert.equal(other.comments.length, 0);
    const copy = pasted.modernComments[0];
    assert.equal(copy.text, thread.text);
    assert.notEqual(copy.id, thread.id);
    assert.equal(copy.anchor.slideId, pasted.id);
    assert.equal(copy.replies[0].text, reply);
    assert.equal(copy.replies[0].authorName, 'Erin Lock');
    assert.equal(other.modernComments[0].id, second.modernComments[0].id);
    assert.equal(other.modernComments[0].anchor.slideId, second.id);
    assert.equal(other.modernComments[0].anchor.shapeId, '2');
    const authors = d.ast().presentation.modernCommentAuthors;
    assert.equal(authors.filter(a => a.name === 'Erin Lock').length, 1);
  };
  const token = withoutArchives(() => {
    d.apply({ kind: 'presentation.replyModernComment', slideId: first.id, commentId: thread.id, text: reply,
      authorName: 'Erin Lock', authorInitials: 'EL', authorProviderId: 'fictional-local', authorUserId: 'erin-lock',
      createdAt: '2026-12-12T10:00:00Z' });
    d.apply({ kind: 'presentation.setNotesText', slideId: first.id, paragraphs: [{ runs: [{ text: 'Captured notes' }] }] });
    const capture = d.preview({ view: 'slide-clipboard', slideIds: [first.id] });
    d.apply({ kind: 'presentation.deleteSlide', slideId: first.id });
    return capture.token;
  });
  const before = d.ast();
  const receipt = isolatedDonor(() => pasteCapturedSlides(d, token));
  const parts = receipt.replayCommand.snapshots[0][1].fragment.parts.map(([path]) => path);
  for (const omitted of [second.partPath, second.notes.partPath, second.modernComments[0].partPath, 'docProps/core.xml']) {
    assert.ok(!parts.includes(omitted));
  }
  check(d);
  d.undo();
  assert.equal(d.ast(), before);
  d.redo();
  check(reopen(d));

  const other = doc('07');
  const exchange = d.preview({ view: 'slide-clipboard', sameDocument: false, token });
  other.apply({ kind: 'presentation.importSlides', position: 0, theme: 'source', ...exchange });
  for (const session of [other, reopen(other)]) {
    const slide = session.ast().presentation.slides[0];
    assert.equal(slide.modernComments[0].anchor.slideId, slide.id);
    assert.equal(slide.modernComments[0].replies[0].authorName, 'Erin Lock');
    assert.deepEqual(slide.comments.map(c => c.authorName), ['Mira Quay', 'Jun Narrows']);
  }
});

test('K052 K243 | reversed page order preserves copied jump destinations and timing without a ZIP or target reload', () => {
  const d = doc('19'), restored = doc('19');
  const jump = { kind: 'presentation.setShapeAction', slideId: '256', shapeId: '6',
    action: { kind: 'slide', targetSlideId: '257' } };
  const edit = replace('Release', 'New source');
  const check = d => {
    const [first, second, original] = d.ast().presentation.slides;
    assert.equal(shape(d, '4', 1).text, 'Release');
    assert.equal(shape(d, '4', 2).text, 'New source');
    assert.equal(first.animations.length, 0);
    assert.equal(second.animations.find(e => e.targetShapeId === '5').triggerShapeId, '4');
    assert.equal(original.animations.length, 2);
    assert.equal(shape(d, '6', 1).clickAction.target, first.partPath);
    assert.equal(read(d, { scope: 'quality', issueKind: 'broken-link' }).pptx.issues.total, 0);
  };
  d.apply(jump);
  const { token } = d.preview({ view: 'slide-clipboard', slideIds: ['257', '256'] });
  d.apply(edit);
  const result = isolatedDonor(() => pasteCapturedSlides(d, token));
  check(d);
  check(reopen(d));
  d.close();
  restored.apply(jump);
  restored.apply(edit);
  isolatedDonor(() => restored.replay(JSON.parse(JSON.stringify(result.replayCommand))));
  check(restored);
});

test('K053 K244 | a nested format brush retains the unsaved fill and a damaged exchange rolls back the whole batch', () => {
  const d = doc('85');
  const style = color => ({ kind: 'presentation.setShapeStyle', slideId: '258', shapeId: '71', fill: { color } });
  withoutArchives(() => {
    d.apply(style('#ABCDEF'));
    const token = nativeDrawing(d, ['71'], 'format', '258');
    d.apply(style('#123456'));
    d.apply({ kind: 'presentation.paintShapeFormat', slideId: '258', shapeId: '72', clipboardToken: token });
    assert.equal(shape(d, '79', 2).children[0].children[1].fill.color, '#ABCDEF');
  });
  assert.equal(shape(reopen(d), '79', 2).children[0].children[1].fill.color, '#ABCDEF');
  const external = doc('19');
  const clip = external.preview({ view: 'shape-clipboard', slideId: '256', shapeIds: ['9'] });
  const entries = unzipSync(Buffer.from(clip.dataBase64, 'base64'));
  assert.ok(entries['ppt/media/image1.png']);
  delete entries['ppt/media/image1.png'];
  const damaged = Buffer.from(zipSync(entries)).toString('base64');
  const before = d.ast(), state = d.state();
  assert.throws(() => d.apply({ kind: 'document.batch', commands: [
    style('#DEDEDE'), { kind: 'presentation.pasteShapes', slideId: '258', dataBase64: damaged },
  ] }), /referenced part/);
  assert.equal(d.ast(), before);
  assert.deepEqual(d.state(), state);
});

test('K247 | snapshot-bound region hits use rotated nested frames, full raster coordinates and merge owners', () => {
  const d = doc('85'), table = doc('07');
  withoutArchives(() => {
    const g = shape(d, '79', 2);
    d.apply({ kind: 'presentation.setShapeTransform', slideId: '258', shapeId: g.id, bounds: g.bounds, rotation: 30 });
    const query = { scope: 'region', slideId: '258', snapshot: read(d, {}).snapshot };
    const region = scale => ({ x: 195 * scale, y: 136 * scale, width: 10 * scale, height: 10 * scale,
      pixelWidth: 1280 * scale, pixelHeight: 720 * scale });
    const at = (region, extra) => read(d, { ...query, region, ...extra }).pptx;
    const first = at(region(1));
    assert.equal(first.hits.total, 1);
    assert.equal(first.hits.items[0].shapeId, '71');
    assert.deepEqual(first.hits.items[0].groupPath, ['79', '78']);
    assert.deepEqual(at(region(2)), first);
    assert.deepEqual(at(first.region), first);
    assert.equal(at({ ...region(1), x: 115, y: 36 }).hits.total, 0);
    assert.ok(first.unchecked.includes('glyph-position'));
    assert.throws(() => at(region(1), { snapshot: undefined }), /快照/);
    assert.throws(() => at({ ...region(1), pixelWidth: undefined }), /坐标/);
    assert.throws(() => at({ ...region(1), width: 0 }));
    assert.throws(() => at({ ...region(1), x: 1350 }), /交集/);
    d.undo();
    assert.throws(() => at(region(1)), /快照/);

    const cells = () => read(table, { scope: 'region', page: 1, snapshot: read(table, {}).snapshot,
      region: { x: 4300000, y: 3000000, width: 20000, height: 20000 } }).pptx.hits.items;
    assert.equal(cells()[0].cellId, '5:cell:1:1');
    table.apply({ kind: 'presentation.mergeTableCells', slideId: '256', shapeId: '5',
      startCellId: '5:cell:1:0', endCellId: '5:cell:1:1' });
    assert.equal(cells().length, 1);
    assert.equal(cells()[0].cellId, '5:cell:1:0');
    table.apply({ kind: 'presentation.duplicateShape', slideId: '256', shapeId: '2' });
    const stacked = { scope: 'region', slideId: '256', snapshot: read(table, {}).snapshot, region: shape(table, '2').bounds, limit: 1 };
    const top = read(table, stacked).pptx.hits;
    const lower = read(table, { ...stacked, offset: top.nextOffset }).pptx.hits.items[0];
    assert.equal(lower.shapeId, '2');
    assert.equal(lower.framesAbove[0].shapeId, top.items[0].shapeId);
    assert.ok(top.items[0].layer > lower.layer);
    assert.equal(table.lastCompilation(), undefined);
  });
});

const renderPage = (d, selector, signal) => d.preview({ view: 'pptx-agent-page', selector, signal });
test('K030/246/252 | local PNGs bind the selected page, assets and baseline, no document compilation', () => {
  const d = doc('07'), pictures = doc('23');
  withoutArchives(() => {
    const selector = { page: 2, width: 960, compareSaved: true };
    const before = renderPage(d, selector), info = before.metadata;
    assert.equal(info.width, 960);
    assert.equal(info.height, 540);
    assert.equal(info.slideId, '257');
    assert.equal(info.comparison.changedPixels, 0);
    assert.deepEqual(info.comparison.regions, []);
    assert.ok(info.fontHash && info.themeHash && info.fonts.length);
    assert.throws(() => renderPage(d, { ...selector, slideId: '256' }), /不匹配/u);
    assert.throws(() => renderPage(d, { width: 4096, height: 4096 }), /像素/u);
    assert.throws(() => renderPage(d, {}, AbortSignal.abort()), /abort/iu);
    const first = renderPage(d, { page: 1 }).metadata.sha256;
    const heading = shape(d, '2', 1);
    d.apply({ kind: 'presentation.setShapeTextCharacters', slideId: '257', shapeId: '2',
      replacements: [{ paragraphIndex: 0, runIndex: 0, expected: heading.text, text: 'New chart' }] });
    const change = renderPage(d, { ...selector, expectedRegion: heading.bounds }).metadata.comparison;
    assert.ok(change.changedPixels > 0);
    assert.equal(change.outsidePixels, 0);
    assert.equal(renderPage(d, { page: 1 }).metadata.sha256, first);
    assert.throws(() => renderPage(d, { ...selector, snapshot: before.snapshot }), /快照/u);
    const moved = shape(d, '2');
    d.apply({ kind: 'presentation.setShapeTransform', slideId: '256', shapeId: '2', bounds: { ...moved.bounds, x: 0 } });
    assert.ok(renderPage(d, { page: 1, compareSaved: true }).metadata.comparison.outsidePixels > 0);
    d.undo();
    assert.equal(renderPage(d, { page: 1 }).metadata.sha256, first);
    d.acceptSaved(d.outputReceipt());
    assert.equal(renderPage(d, selector).metadata.comparison.changedPixels, 0);
    const resource = shape(pictures, '5').resourceId;
    const image = renderPage(pictures, { slideId: '256', height: 360 });
    assert.ok(image.metadata.resources[resource]);
    pictures.apply({ kind: 'presentation.replaceImage', slideId: '256', shapeId: '5', name: 'table.png',
      mimeType: 'image/png', dataBase64: before.bytes.toString('base64') });
    const updated = renderPage(pictures, { page: 1, height: 360, compareSaved: true });
    assert.equal(updated.metadata.resources[shape(pictures, '5').resourceId], info.sha256);
    assert.ok(updated.metadata.comparison.resourceChanges.length && updated.metadata.comparison.changedPixels > 0);
    pictures.undo();
    assert.deepEqual(renderPage(pictures, { page: 1, height: 360 }).bytes, image.bytes);
  });
});

test('K247/249/250 | character boxes, clipping, font changes and overlapping lines use local measurements', () => {
  const d = doc('45'), table = doc('07');
  withoutArchives(() => {
    const target = { slideId: '256', shapeId: '2' };
    const request = { scope: 'layout', ...target, compareSaved: true };
    const box = () => read(d, request).pptx.boxes.items[0];
    const before = box();
    assert.equal(before.lineCount, 1);
    const b = before.lines[0].bounds;
    const hit = scale => read(d, { scope: 'region', page: 1, detail: true, snapshot: read(d, {}).snapshot,
      region: { x: b.x * scale, y: b.y * scale, width: b.width * scale / 4, height: b.height * scale,
        pixelWidth: 12192000 * scale, pixelHeight: 6858000 * scale } }).pptx.hits.items[0];
    assert.deepEqual(hit(1), hit(2));
    assert.equal(hit(1).textRanges[0].start, 0);
    assert.ok(hit(1).textRanges[0].end < shape(d, '2').text.length);
    d.apply({ kind: 'presentation.setTextBoxProperties', ...target, properties: { verticalOverflow: 'clip' } });
    d.apply({ kind: 'presentation.setShapeText', ...target, paragraphs: [
      { runs: [{ text: '北岸通道检查记录 Line 42 '.repeat(14), fontSize: 32, fontFamily: 'Nonexistent-23445' }] },
    ] });
    const after = box();
    assert.equal(after.lineCount - before.lineCount, after.change.lineDelta);
    assert.ok(after.measured && after.change.lineDelta > 0 && after.clippedRanges.length);
    assert.ok(after.overflow.y > 0 && after.fonts.some(f => f.fallback && f.size === 32));
    assert.equal(after.change.previousFonts[0].size, 30);
    assert.ok(after.lastBaseline.length);
    const base = shape(table, '2').bounds;
    const move = bounds => table.apply({ kind: 'presentation.setShapeTransform', slideId: '256', shapeId: '3', bounds });
    const overlap = () => read(table, { scope: 'layout', page: 1 }).pptx.overlaps.candidates.find(x => x.lower === '2' && x.upper === '3');
    move(base);
    assert.equal(overlap().reason, 'text-on-text');
    assert.equal(overlap().full, true);
    move({ ...base, x: base.x + 1250000 });
    assert.ok(overlap().frameRatio > 0 && overlap().frameRatio < 1);
    table.undo(); table.undo();
    assert.equal(overlap(), undefined);
  });
});

test('K149/251 | 111 mixed characters in a narrowed column, fixed, review or one atomic grow action', () => {
  const d = doc('07');
  const widths = shape(d, '5').columns.map(c => c.width);
  widths[0] -= 560000; widths[1] += 560000;
  const value = '北A7'.repeat(37);
  const inspect = tablePolicy => read(d, { scope: 'layout', ...tableTarget, tablePolicy }).pptx;
  const original = shape(d, '5');
  withoutArchives(() => {
    d.apply({ kind: 'presentation.setTableTrackSizes', shapeId: '5', slideId: '256', widths });
    d.apply({ kind: 'presentation.setTableCellText', ...tableTarget, paragraphs: [{ runs: [{ text: value, fontSize: 12 }] }] });
    const revision = d.state().revision;
    assert.equal(inspect('fixed').tables[0].command, undefined);
    assert.equal(inspect('manual').tables[0].requiresReview, true);
    const report = inspect('grow'), plan = report.tables[0];
    assert.ok(report.boxes.items[0].overflow.y > 0 && !plan.outside);
    assert.equal(plan.command.kind, 'document.batch');
    d.preflight(plan.command, { baseRevision: revision });
    assert.equal(revision, d.state().revision);
    d.apply(plan.command);
    assert.equal(inspect('grow').boxes.items[0].overflow.y, 0);
    assert.deepEqual(shape(d, '5').bounds, plan.proposedBounds);
    assert.deepEqual(shape(d, '5').rows.map(r => r.height), plan.proposedHeights);
  });
  assert.deepEqual(shape(reopen(d), '5').bounds, shape(d, '5').bounds);
  d.undo();
  const restored = shape(reopen(d), '5');
  assert.deepEqual(restored.bounds, original.bounds);
  assert.deepEqual(restored.rows.map(r => r.height), original.rows.map(r => r.height));
  assert.equal(restored.rows[1].cells[0].text, value);
});

const compare = (d, opts = {}) => read(d, { scope: 'comparison', limit: 100, ...opts });
test('K008/018/267–272 | ordered AST comparison, anchored detection and guarded adoption of one difference', () => {
  const d = doc('07');
  withoutArchives(() => {
    assert.equal(compare(d).pptx.differences.total, 0);
    const selected = read(d, { scope: 'chart', page: 2, shapeId: '5' }).pptx.shape;
    d.apply({ kind: 'presentation.addSlide', position: 0 });
    assert.deepEqual(compare(d).pptx.counts, { 'slide-added': 1 });
    d.apply({ kind: 'presentation.moveSlide', slideId: '257', position: 0 });
    assert.equal(read(d, { scope: 'chart', page: 1, slideId: '257', shapeId: '5' }).pptx.shape.nodeId, selected.nodeId);
    assert.throws(() => read(d, { scope: 'chart', page: 2, slideId: '257', shapeId: '5' }), /不匹配/u);
    d.apply(replace(original, 'North Bay inspection summary'));
    d.apply({ kind: 'presentation.formatTextRange', slideId: '256', shapeId: '2', style: { fontSize: 26 } });
    d.apply({ kind: 'presentation.setShapeName', slideId: '257', shapeId: '2', name: 'Keep chart title' });
    d.apply({ kind: 'presentation.setTableCellText', ...tableTarget, paragraphs: [{ runs: [{ text: 'New pier' }] }] });
    const before = d.state(), result = compare(d);
    assert.deepEqual(d.state(), before);
    assert.notEqual(result.snapshot, result.pptx.baseline.snapshot);
    const { counts, differences } = result.pptx;
    assert.equal(counts['slide-added'], 1);
    assert.equal(counts['slide-moved'], 1);
    assert.equal(counts.text, 2);
    assert.ok(counts['run-style']);
    assert.equal(compare(d, { ignoreStyles: true }).pptx.counts['run-style'], undefined);
    const detail = differences.items.find(i => i.kind === 'text' && i.shapeId === '2');
    assert.equal(detail.before, original);
    assert.equal(detail.slideId, '256');
    assert.equal(detail.restore.validated, true);
    assert.equal(detail.restore.baseRevision, before.revision);
    assert.equal(differences.items.find(i => i.cellId && i.kind === 'text').after, 'New pier');
    const page = { limit: 1, offset: 1, snapshot: result.snapshot, baselineSnapshot: result.pptx.baseline.snapshot };
    assert.deepEqual(compare(d, page).pptx.differences.items[0], differences.items[1]);
    assert.throws(() => compare(d, { ...page, baselineSnapshot: undefined }), /快照/u);
    const apply = () => d.apply(detail.restore.command, { baseRevision: detail.restore.baseRevision });
    apply();
    assert.equal(text(d), original);
    assert.equal(shape(d, '2').name, 'Keep chart title');
    assert.equal(compare(d).pptx.counts.text, 1);
    assert.throws(() => compare(d, page), /快照/u);
    assert.throws(apply, /stale/u);
    d.undo();
    assert.equal(text(d), detail.after);
    d.acceptSaved(d.outputReceipt());
    assert.equal(compare(d).pptx.differences.total, 0);
    d.undo();
    assert.equal(compare(d).pptx.counts.text, 1);
  });
});

test('K270/271 | image geometry, notes, chart workbook and timing differences are separately addressable', () => {
  const d = doc('23'), notes = doc('05'), deck = doc('07');
  withoutArchives(() => {
    d.apply({ kind: 'presentation.setImageCrop', slideId: '256', shapeId: '5', crop: { left: 5, right: 2, top: 3, bottom: 4 } });
    const { counts, differences } = compare(d).pptx;
    assert.equal(counts.crop, 1);
    assert.equal(counts['resource-content'], undefined);
    d.apply(differences.items.find(x => x.kind === 'crop').restore.command);
    assert.equal(compare(d).pptx.counts.crop, undefined);
    notes.apply({ kind: 'presentation.setNotesText', slideId: '256', paragraphs: [{ runs: [{ text: 'Check delivery time' }] }] });
    assert.equal(compare(notes).pptx.differences.items.find(x => x.kind === 'notes').after, 'Check delivery time');
    deck.apply({ kind: 'presentation.addAnimation', slideId: '256', shapeId: '2', preset: 'fly-in', trigger: 'onClick' });
    deck.acceptSaved(deck.outputReceipt());
    const effect = deck.ast().presentation.slides[0].animations[0];
    deck.apply({ kind: 'presentation.updateAnimation', slideId: '256', animationId: effect.id, delayMs: 200, durationMs: 750 });
    assert.ok(compare(deck).pptx.differences.items.some(row => row.kind === 'timing' && row.path && row.after?.attributes?.dur === '750'));
    const chart = shape(deck, '5', 1);
    deck.apply({ kind: 'presentation.setChartData', slideId: '257', shapeId: '5', series: chart.series.map(s => ({
      index: s.index, values: s.values.map(v => v + 1),
    })) });
    const item = compare(deck).pptx.differences.items.find(x => x.kind === 'chart-series' && x.field === 'values');
    assert.equal(item.before[0], 42);
    assert.equal(item.after[0], 43);
  });
});

const plan = (d, action, options) => read(d, { scope: 'plan', snapshot: read(d, {}).snapshot, action, ...options }).pptx;
test('K254–257 | native pages keep master, layout and formatting, bad bindings roll back before publication', () => {
  const d = doc('17'), images = doc('23');
  const pages = ['First briefing', '第二次检查'].map(text => ({ bindings: [{ shapeId: '2', text }] }));
  const source = d.ast(), state = d.state(), slide = source.presentation.slides[0];
  withoutArchives(() => {
    const proposal = plan(d, 'fill-template', { page: 1, pages });
    assert.equal(d.ast(), source);
    assert.deepEqual(d.state(), state);
    assert.equal(proposal.ids.length, 2);
    assert.ok(proposal.quality.layout.tested >= 2);
    assert.throws(() => plan(d, 'fill-template', { page: 1, pages: [{ bindings: [{ slotIndex: 95, text: 'abc' }] }] }));
    d.apply(proposal.command);
    for (const [index, page] of pages.entries()) {
      const child = d.ast().presentation.slides[index + 1];
      assert.equal(child.id, proposal.ids[index]);
      assert.equal(child.layout.partPath, slide.layout.partPath);
      assert.equal(child.master.partPath, slide.master.partPath);
      assert.equal(shape(d, '2', index + 1).text, page.bindings[0].text);
      assert.equal(shape(d, '2', index + 1).textBody.paragraphs[0].runs[0].fontSize, 34);
    }
    d.undo(); assert.equal(d.ast(), source); d.redo();
    const previous = images.ast();
    const imagePage = imageResourceId => ({ bindings: [{ shapeId: '5', imageResourceId }] });
    const valid = imagePage(shape(images, '5', 1).resourceId);
    assert.throws(() => plan(images, 'fill-template', { page: 1, pages: [valid, imagePage('ppt/presentation.xml')] }), /图像/u);
    assert.equal(images.ast(), previous);
    assert.equal(images.state().canUndo, false);
    const ok = plan(images, 'fill-template', { page: 1, pages: [valid] });
    assert.doesNotMatch(JSON.stringify(ok), /dataBase64/u);
    images.apply(ok.command);
    assert.deepEqual(images.readPreviewResource(shape(images, '5', 1).resourceId).bytes,
      images.readPreviewResource(valid.bindings[0].imageResourceId).bytes);
  });
  assert.equal(shape(reopen(d), '2', 2).text, '第二次检查');
  const checked = reopen(images);
  assert.deepEqual(checked.readPreviewResource(shape(checked, '5', 1).resourceId).bytes,
    images.readPreviewResource(shape(images, '5', 1).resourceId).bytes);
});

test('K258 | native table continuation preserves header, merge blocks and non-target slides', () => {
  const d = doc('07');
  const partial = { ...tableTarget, rowsPerPage: 3, headerRows: 1 };
  const origin = d.ast().presentation.slides;
  const inspect = d => d.ast().presentation.slides.slice(0, 2).map((_, i) => shape(d, '5', i).rows.map(r => r.cells[0].text));
  withoutArchives(() => {
    d.apply({ kind: 'presentation.mergeTableCells', slideId: '256', shapeId: '5',
      startCellId: '5:cell:2:1', endCellId: '5:cell:2:2' });
    const prior = d.ast();
    const result = plan(d, 'split-table', partial);
    assert.equal(d.ast(), prior);
    d.apply(result.command);
    assert.equal(d.ast().presentation.slides[2].id, origin[1].id);
    assert.equal(d.ast().presentation.slides[3].id, origin[2].id);
    assert.deepEqual(inspect(d), [['Station','North Pier','Outer Bay'], ['Station','Tide Beacon','Total']]);
    assert.equal(shape(d, '5').rows[2].cells[1].columnSpan, 2);
    d.undo(); assert.equal(d.ast(), prior); d.redo();
  });
  const cold = reopen(d);
  assert.deepEqual(inspect(cold), inspect(d));
  assert.equal(shape(cold, '5').rows[2].cells[1].columnSpan, 2);
  const conflict = doc('07');
  conflict.apply({ kind: 'presentation.mergeTableCells', slideId: '256', shapeId: '5',
    startCellId: '5:cell:1:1', endCellId: '5:cell:3:1' });
  const prior = conflict.ast();
  const result = plan(conflict, 'split-table', partial);
  assert.equal(result.command, undefined);
  assert.equal(result.conflicts[0].cellId, '5:cell:1:1');
  assert.equal(prior, conflict.ast());
});

test('K260–262 | explicit title repair is section-scoped, undoable and preserves unrelated runs', () => {
  const d = doc('17');
  const sectionId = d.ast().presentation.sections[0].id;
  const sizes = d => d.ast().presentation.slides.map((_, i) => shape(d, '2', i).textBody.paragraphs[0].runs[0].fontSize);
  withoutArchives(() => {
    d.apply({ kind: 'presentation.formatTextRange', slideId: '256', shapeId: '2', style: { fontSize: 24 } });
    const before = d.state();
    const check = plan(d, 'title-styles', {});
    assert.equal(check.source, 'majority');
    assert.equal(check.expected.fontSize, 34);
    assert.equal(check.deviations[0].direct.fontSize, 24);
    assert.equal(check.command, undefined);
    const proposed = plan(d, 'title-styles', { sectionId, style: { fontSize: 28 } });
    assert.equal(proposed.command.commands.length, 2);
    assert.throws(() => plan(d, 'title-styles', { sectionId: 'absent', style: { fontSize: 25 } }));
    assert.deepEqual(d.state(), before);
    d.apply(proposed.command);
    assert.deepEqual(sizes(d), [28, 28, 34, 34, 34, 34]);
    d.undo(); assert.deepEqual(sizes(d), [24, 34, 34, 34, 34, 34]);
    d.redo();
  });
  assert.deepEqual(sizes(reopen(d)), sizes(d));
});

test('K257/273 | candidate layout and delivery report separate clipped characters and unknown coverage', () => {
  const d = doc('45'), state = d.state();
  withoutArchives(() => {
    const target = { slideId: '256', shapeId: '2' };
    const cmd = { kind: 'document.batch', commands: [
      { kind: 'presentation.setTextBoxProperties', ...target, properties: { verticalOverflow: 'clip' } },
      { kind: 'presentation.setShapeText', ...target, paragraphs: [{ runs: [{ text: '长标题测量 '.repeat(35), fontSize: 32 }] }] },
    ] };
    const trial = d.preflight(cmd, { checkQuality: true });
    const change = trial.quality.layout.changes.find(i => i.after.shapeId === target.shapeId);
    assert.ok(change.after.clippedRanges.length);
    assert.ok(change.alternatives.includes('continue-on-next-slide'));
    assert.doesNotMatch(JSON.stringify(trial.quality), /长标题测量/u);
    assert.deepEqual(d.state(), state);
    d.apply(cmd);
    const delivery = read(d, { scope: 'delivery', page: 1, issueKind: 'text-overflow' }).pptx;
    assert.equal(delivery.status, 'blocked');
    assert.ok(delivery.unchecked.includes('glyph-coverage'));
    assert.ok(delivery.issues.items.some(i => i.shapeId === '2' && i.code === 'text-overflow'));
    d.undo();
    assert.notEqual(read(d, { scope: 'delivery', page: 1 }).pptx.status, 'ready');
  });
});

test('K002/005–008/027/055 | old roots, relationship tables and resource copies survive replacement, undo and compilation', async () => {
  const { createHash } = await import('node:crypto');
  const hash = value => createHash('sha256').update(value).digest('hex');
  const fingerprint = ast => hash(JSON.stringify(ast));
  const input = bytes('23'), original = hash(input);
  const d = open('not-on-disk.pptx', input);
  const old = d.ast(), initial = fingerprint(old);
  const file = shape(d, '5').resourceId;
  const alternate = old.resourcePaths.find(path => path !== file);
  const binary = d.readPreviewResource(file).bytes;
  const digest = hash(binary);
  const other = hash(d.readPreviewResource(alternate).bytes);
  const render = () => renderPage(d, { page: 1, width: 480 }).metadata.sha256;
  const before = render();
  withoutArchives(() => {
    binary.fill(0);
    assert.equal(hash(d.readPreviewResource(file).bytes), digest);
    assert.throws(() => old.presentation.slides.splice(1), TypeError);
    assert.throws(() => old.source.relationshipSets[0].relationships.pop(), TypeError);
    assert.throws(() => { old.presentation.slides[0].elements[0].bounds.x = 0 }, TypeError);
    const snap = read(d, {}).snapshot;
    const cmd = { kind: 'presentation.replaceImage', slideId: '256', shapeId: '5', imageResourceId: alternate };
    const receipt = d.apply(cmd);
    assert.equal(receipt.revision, 1);
    assert.notEqual(render(), before);
    assert.equal(d.ast().source, old.source);
    assert.equal(hash(d.readPreviewResource(shape(d, '5').resourceId).bytes), other);
    assert.equal(hash(d.readPreviewResource(shape(d, '6').resourceId).bytes), digest);
    assert.throws(() => d.preview({ view: 'pptx-agent-resource', resource: file, selector: { snapshot: snap } }), /快照/u);
    assert.throws(() => d.apply({ ...cmd, imageResourceId: '../ppt/presentation.xml' }));
    d.undo(); assert.equal(d.ast(), old); assert.equal(render(), before);
    d.redo();
  });
  const cold = reopen(d, 'incremental');
  assert.equal(hash(cold.readPreviewResource(shape(cold, '5').resourceId).bytes), other);
  assert.equal(fingerprint(old), initial);
  assert.equal(hash(input), original);
  assert.equal(hash(d.readPreviewResource(file).bytes), digest);
  assert.equal(hash(unzipSync(input)[file]), digest);
});

test('K011/028/029/039/043/051 | new shape is searchable immediately, identities retire and repeated styles do nothing', () => {
  const d = doc('07');
  const search = query => read(d, { scope: 'search', query }).pptx.matches;
  const add = text => ({ kind: 'presentation.addTextShape', slideId: '256', text,
    bounds: { x: 500000, y: 700000, width: 2500000, height: 600000 } });
  withoutArchives(() => {
    const state = d.state(), s = shape(d, '2');
    const rename = name => ({ kind: 'presentation.setShapeName', slideId: '256', shapeId: '2', name });
    const format = { kind: 'presentation.formatTextRange', slideId: '256', shapeId: '2',
      style: { color: s.textBody.paragraphs[0].runs[0].color } };
    for (const cmd of [rename(s.name), { kind: 'presentation.setSlideHidden', slideId: '256', hidden: false },
      format, { ...format, range: { start: 1, end: 4 } }]) assert.equal(d.apply(cmd).changed, false);
    assert.deepEqual(d.state(), state);
    const named = d.apply(rename('Unique 07 title'));
    assert.deepEqual(named.changedNodeIds, ['pptx:shape:256:2']);
    assert.deepEqual(named.changedParts, ['ppt/slides/slide1.xml']);
    assert.equal(named.structuralChanges[0].property, 'name');
    assert.equal(d.apply(rename('Unique 07 title')).changed, false);
    assert.equal(d.state().revision, 1);
    d.apply(add('Unique-739'));
    const stale = search('Unique-739').items[0].shape;
    const anchor = { shapes: [stale], text: 'forged', visibleText: 'forged' };
    assert.equal(selection(d, anchor), 'Unique-739');
    assert.equal(d.preview({ view: 'search', query: 'Unique-739' }).matches[0].shape, stale);
    d.apply(replace('Unique-739', 'Unique-742'));
    assert.equal(search('Unique-739').total, 0);
    assert.equal(search('Unique-742').items[0].shape, stale);
    d.apply({ kind: 'presentation.deleteShape', slideId: '256', shapeId: stale });
    assert.throws(() => selection(d, anchor));
    d.undo(); d.undo();
    assert.equal(search('Unique-739').total, 1);
    d.undo(); d.apply(add('Unique-739'));
    assert.notEqual(search('Unique-739').items[0].shape, stale);
    assert.throws(() => d.apply({ ...rename('retired'), shapeId: stale }));
    assert.equal(d.state().canRedo, false);
  });
  assert.equal(read(reopen(d), { scope: 'search', query: 'Unique-739' }).pptx.matches.total, 1);
});

test('K019/020/021/024/096/097 | range precision, table ownership, external source refusal and complete timing pagination', () => {
  const runs = doc('13'), table = doc('07'), linked = doc('093'), cues = doc('58');
  withoutArchives(() => {
    const query = (start, end) => read(runs, { scope: 'text', slideId: '256', shapeId: '3', range: { start, end } }).pptx;
    const matches = read(runs, { scope: 'search', query: 'Calibration' }).pptx.matches.items;
    for (const item of matches.filter(m => m.slideId === '256' && m.shape === '3' && m.paragraph === 0)) {
      assert.equal(query(item.offset, item.offset + item.length).text, 'Calibration');
    }
    const initial = query(7, 18).runs.items;
    assert.equal(initial[1].hyperlink.target, 'https://reports.example.invalid/citations');
    runs.apply({ kind: 'presentation.replaceTextMatch', slideId: '256', shapeId: '3', paragraph: 0,
      offset: 21, length: 11, search: 'Calibration', replacement: 'Review' });
    assert.deepEqual(query(7, 18).runs.items, initial);
    assert.equal(query(21, 27).text, 'Review');
    const cells = column => read(table, { scope: 'table', ...tableTarget, cellId: '5:cell:1:' + column }).pptx.cell;
    assert.deepEqual([cells(0).text, cells(1).text], ['North Pier', '42']);
    table.apply({ kind: 'presentation.mergeTableCells', slideId: '256', shapeId: '5',
      startCellId: tableTarget.cellId, endCellId: '5:cell:1:1' });
    assert.deepEqual([cells(0).columnSpan, cells(0).text, cells(1).covered, cells(1).text, cells(1).ownerCellId],
      [2, 'North Pier\n42', true, undefined, tableTarget.cellId]);
    const chart = { scope: 'chart', page: 2, shapeId: '2' };
    assert.equal(read(linked, chart).pptx.chart.source.kind, 'external');
    assert.throws(() => read(linked, { ...chart, address: 'A1' }), /无法访问/u);
    for (const item of [{ shapeId: '6', preset: 'motion-path', trigger: 'shapeClick', triggerShapeId: '4', durationMs: 900 },
      { shapeId: '7', preset: 'appear', trigger: 'onClick', paragraphBuild: 'p' }]) {
      cues.apply({ kind: 'presentation.addAnimation', slideId: '256', ...item });
    }
    const selector = { scope: 'timing', page: 1, detail: true };
    const all = read(cues, { ...selector, limit: 100 });
    assert.ok(all.pptx.nodes.total > 20);
    const rows = [];
    for (let offset = 0; offset < all.pptx.nodes.total; offset += 7) {
      rows.push(...read(cues, { ...selector, snapshot: all.snapshot, offset, limit: 7 }).pptx.nodes.items);
    }
    assert.deepEqual(rows, all.pptx.nodes.items);
    const [first, second] = all.pptx.animations.items;
    assert.deepEqual([first.targetShapeId, first.triggerShapeId, first.durationMs, second.paragraphBuild], ['6','4',900,'p']);
  });
  assert.ok(shape(reopen(runs), '3').text.startsWith('Before Calibration / Review'));
  assert.equal(shape(reopen(table), '5').rows[1].cells[0].columnSpan, 2);
});

test('K038/040 | page, image and text batch is all-or-nothing, including bytes and history', () => {
  const d = doc('23');
  const origin = d.ast(), state = d.state();
  const add = { kind: 'presentation.addSlide', position: 0 };
  const image = { kind: 'presentation.addImage', slideId: '256', name: 'New image',
    imageResourceId: shape(d, '5').resourceId, bounds: { x: 762000, y: 820000, width: 660000, height: 330000 } };
  const fresh={kind:image.kind,slideId:image.slideId,name:'Distinct image',bounds:image.bounds,mimeType:'image/png',
    dataBase64:Buffer.from(unzipSync(bytes('24'))['ppt/media/image.png']).toString('base64')};
  const title = shape(d, '10').text;
  const fail = { kind: 'presentation.deleteShape', slideId: '256', shapeId: 'missing' };
  withoutArchives(() => {
    assert.throws(() => d.apply({ kind: 'document.batch', commands: [add, image, fresh, fail] }));
    assert.deepEqual(d.state(), state); assert.equal(d.ast(), origin);
    const result = d.apply({ kind: 'document.batch', commands: [add, image, fresh, replace(title, 'Added in batch')] });
    assert.equal(result.resourceChanges.added.length,1);
    const [reused,inserted]=d.ast().presentation.slides[1].elements.slice(-2);
    assert.equal(reused.resourceId,image.imageResourceId);
    assert.notEqual(inserted.resourceId,reused.resourceId);
    assert.equal(d.state().revision, 1);
    assert.equal(shape(d, '10', 1).text, 'Added in batch');
    d.undo(); assert.equal(d.ast(), origin); assert.equal(d.state().canUndo, false);
    d.redo(); assert.equal(shape(d, '10', 1).text, 'Added in batch');
  });
  const cold=reopen(d);
  assert.equal(shape(cold, '10', 1).text, 'Added in batch');
  const [reused,inserted]=cold.ast().presentation.slides[1].elements.slice(-2);
  assert.equal(reused.resourceId,image.imageResourceId);
  assert.notEqual(reused.relationshipId,shape(cold,'5',1).relationshipId);
  assert.equal(cold.readPreviewResource(inserted.resourceId).bytes.toString('base64'),fresh.dataBase64);
});

test('K005/036/066 | reject malformed snapshots, ambiguous slide identities and stale group selectors', async () => {
  const { freezePptxSnapshot } = await runtime('ast/immutable.js');
  const invalid = { nested: [{ data: new Uint8Array(10) }] };
  for (let n = 0; n < 2; n++) assert.throws(() => freezePptxSnapshot(invalid), /immutable/u);
  const archive = unzipSync(bytes('07')), path = 'ppt/slides/slide1.xml';
  archive[path] = Buffer.from(Buffer.from(archive[path]).toString().replace('cNvPr id="3"', 'cNvPr id="2"'));
  const input = zipSync(archive);
  const bad = open('duplicates.pptx', input), good = doc('07');
  const rename = { kind: 'presentation.setShapeName', slideId: '256', shapeId: '2', name: 'Caution' };
  withoutArchives(() => {
    const warnings = read(bad, {}).pptx;
    assert.equal(warnings.readOnly, true);
    assert.equal(warnings.identityConflicts.items[0].shapeId, '2');
    assert.equal(warnings.identityConflicts.items[0].partPath, path);
    assert.ok(bad.preview().warnings.length);
    assert.throws(() => read(bad, heading), /重复/u);
    assert.equal(read(bad, { scope: 'shape', page: 2, shapeId: '2' }).pptx.shape.slideId, '257');
    assert.throws(() => bad.apply(rename), /重复/u);
    assert.throws(() => bad.preflight(rename), /重复/u);
    assert.equal(bad.state().revision, 0);
    const expectedTarget = read(good, heading).pptx.shape;
    assert.throws(() => good.apply({ ...rename, slideId: '257', expectedTarget }), /重新定位/u);
    assert.throws(() => good.apply({ ...rename, expectedTarget: { ...expectedTarget, groupPath: ['4'] } }), /重新定位/u);
    assert.equal(good.state().revision, 0);
    good.apply({ ...rename, expectedTarget });
    assert.equal(read(good, heading).pptx.shape.name, 'Caution');
  });
  assert.deepEqual(bad.serialize(), Buffer.from(input));
});

test('K001/003/013–016/033/035/041/042 | manual title, tool notes and manual cell survive detached views and six history steps', async () => {
  const { RunningTree } = await from('tree', 'startup.js');
  const area = mkdtempSync(join(tmpdir(), 'mokrew-pptx-mixed-'));
  const path = join(area, 'copy.pptx'), input = bytes('07');
  writeFileSync(path, input);
  const home = process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(area, 'home');
  const engine = new RunningTree(join(area, 'state'));
  try {
    const { id: workspace } = await engine.dispatch('workspace.add', { path: area });
    const { id } = await engine.dispatch('document.open', { workspace, path });
    const dispatch = (action, input = {}) => engine.dispatch(action, { id, ...input });
    const invoke = async (name, input) => {
      let reply = await engine.dispatch('tool.invoke', { workspace, name, input });
      if (reply.detailResource) reply = JSON.parse(engine.resources.bytes(reply.detailResource).toString());
      if (!reply.ok) throw new Error(reply.text);
      return JSON.parse(reply.text);
    };
    const readTool = pptx => invoke('document_read', { id, pptx });
    const session = engine.tree.startById('mokrew.document.pptx').get(id).native;
    await dispatch('document.mode', { edit: true });
    const first = await readTool();
    const note = { kind: 'presentation.setNotesText', slideId: '256', paragraphs: [{ runs: [{ text: 'Keep live notes' }] }] };
    const manual = replace(original, 'Updated title for 07');
    const cell = { kind: 'presentation.setTableCellText', ...tableTarget, paragraphs: [{ runs: [{ text: 'New harbor' }] }] };
    const baseline = doc('07');
    const initial = baseline.ast().presentation.slides[0].notes.text;
    const check = async n => {
      const read = await readTool(heading);
      const state = read.document, pin = read.content.snapshot;
      const overview = await readTool();
      const [slide, notes, table] = await Promise.all([{ scope: 'slide', page: 1 }, { scope: 'notes', page: 1 },
        { scope: 'table', ...tableTarget }].map(s => readTool({ ...s, snapshot: pin })));
      assert.ok([overview, slide, notes, table].every(q => q.content.snapshot === pin));
      assert.equal(read.content.pptx.paragraphs.items[0].text, n ? manual.replacement : original);
      assert.equal(slide.content.pptx.shapes.items.find(x => x.shapeId === '2').text, n ? manual.replacement : original);
      assert.equal(notes.content.pptx.notes.lines.items[0].text, n >= 2 ? 'Keep live notes' : initial);
      assert.equal(table.content.pptx.cell.text, n >= 3 ? 'New harbor' : 'North Pier');
      assert.equal(state.dirty, n > 0);
      assert.equal(session.state().dirty, n > 0);
      assert.deepEqual(session.preview().presentation.slides[0].elements.map(n => n.text), baseline.preview().presentation.slides[0].elements.map(n => n.text));
      assert.equal(renderPage(session, { width: 480 }).metadata.sha256, renderPage(baseline, { width: 480 }).metadata.sha256);
      return state.revision;
    };
    guard = true;
    await dispatch('document.command', { command: manual, revision: first.document.revision });
    baseline.apply(manual);
    const next = await check(1);
    await assert.rejects(() => readTool({ scope: 'table', ...tableTarget, snapshot: first.content.snapshot }), /快照/u);
    await assert.rejects(() => invoke('document_edit', { id, revision: first.document.revision, command: note }), /版本/u);
    await invoke('document_edit', { id, revision: next, command: note });
    baseline.apply(note);
    const revision = await check(2);
    await dispatch('document.command', { command: cell, revision });
    baseline.apply(cell);
    let current = await check(3);
    for (const [direction, target] of [['undo', 2], ['undo', 1], ['undo', 0], ['redo', 1], ['redo', 2], ['redo', 3]]) {
      await dispatch('document.command', { direction, revision: current });
      baseline[direction]();
      const newer = await check(target);
      assert.ok(newer > current);
      current = newer;
    }
    guard = false;
    assert.deepEqual(readFileSync(path), input);
    const saved = await invoke('document_read', { path, pptx: heading });
    assert.equal(saved.content.pptx.paragraphs.items[0].text, original);
    assert.equal(saved.document.readSource, 'saved');
    assert.equal((await readTool(heading)).content.pptx.paragraphs.items[0].text, manual.replacement);
    assert.equal(session.lastCompilation(), undefined);
    await assert.rejects(() => invoke('document_read', { id, word: { scope: 'overview' } }), /格式/u);
    const provider = engine.tree.startById('mokrew.document.pptx');
    const driver = provider.driver;
    let count = 0, stop = 1;
    const race = async () => {
      provider.driver = { ...driver, async projection(live, request, signal) {
        const result = await driver.projection(live, request, signal);
        if (live.native === session && request.view === 'pptx-agent-ast' && ++count <= stop) {
          const revision = (await dispatch('document.status')).revision;
          const command = { ...cell, paragraphs: [{ runs: [{ text: stop === 1 ? 'First concurrent edit' : 'Interleaved ' + count }] }] };
          await dispatch('document.command', { command, revision });
        }
        return result;
      } };
      try { return await readTool({ scope: 'table', ...tableTarget }); }
      finally { provider.driver = driver; }
    };
    guard = true;
    const concurrent = await race();
    assert.equal(count, 2);
    assert.equal(concurrent.content.pptx.cell.text, 'First concurrent edit');
    assert.equal(concurrent.document.astRevision, concurrent.content.revision);
    assert.equal(concurrent.document.revision, (await dispatch('document.status')).revision);
    stop = 4;
    count = 0;
    await assert.rejects(() => race(), /持续更改/u);
    assert.equal(count, 4);
    guard = false;
    await dispatch('document.save');
    const savedPin = await readTool(heading);
    await dispatch('document.command', { direction: 'undo', revision: savedPin.document.revision });
    const undone = await readTool({ scope: 'table', ...tableTarget });
    assert.equal(undone.content.pptx.cell.text, 'Interleaved 3');
    assert.notEqual(savedPin.content.snapshot, undone.content.snapshot);
    await dispatch('document.discard', { revision: undone.document.revision });
    const second = await engine.dispatch('document.open', { workspace, path });
    assert.notEqual(second.id, id);
    const fresh = await invoke('document_read', { id: second.id, pptx: { scope: 'table', ...tableTarget } });
    assert.equal(fresh.content.pptx.cell.text, 'Interleaved 4');
    assert.notEqual(fresh.content.snapshot, first.content.snapshot);
    const docs = engine.tree.startById('mokrew.documents');
    const io = docs.files;
    let disk = 0, projections = 0;
    docs.files = { ...io, readFileSync() { disk++; throw new Error('unexpected file read'); } };
    provider.driver = { ...driver, projection(...args) { projections++; return driver.projection(...args); } };
    guard = true;
    try {
      await assert.rejects(() => readTool(heading), /关闭/u);
      await assert.rejects(() => invoke('document_edit', { id, revision: current, command: manual }), /关闭/u);
      await assert.rejects(() => invoke('document_read', { id: second.id, word: { scope: 'overview' } }), /格式/u);
      assert.equal(projections, 0);
      await assert.rejects(() => invoke('document_read', { id: second.id, pptx: { ...heading, snapshot: first.content.snapshot } }), /快照/u);
      assert.equal(disk, 0);
    } finally {
      docs.files = io;
      provider.driver = driver;
    }
  } finally {
    guard = false;
    await engine.close();
    if (home === undefined) delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR = home;
    rmSync(area, { recursive: true, force: true });
  }
});

test('K079/204/205/209/232 | five generations keep crop, title metrics, media bytes and relationship counts', () => {
  let input = bytes('23');
  const summary = d => {
    const title = shape(d, '10'), image = shape(d, '5');
    return { bounds: title.bounds, image: image.bounds, crop: image.crop, media: d.readPreviewResource(image.resourceId).bytes,
      layout: read(d, { scope: 'layout', page: 1, shapeId: '10' }).pptx.boxes.items[0].lines,
      paths: d.ast().resourcePaths, relationships: d.ast().source.relationshipSets.map(s => [s.sourcePart, s.relationships.length]) };
  };
  const initial = summary(open('copy.pptx', input));
  for (let round = 1; round <= 5; round++) {
    const d = open('copy.pptx', input);
    assert.deepEqual(d.serialize(), input);
    d.apply({ kind: 'presentation.setShapeName', slideId: '256', shapeId: '5', name: 'Native image ' + round });
    const state = d.state();
    input = d.serialize({ archiveMode: 'incremental' });
    assert.deepEqual(d.state(), state);
    assert.deepEqual(unzipSync(d.serialize({ archiveMode: 'full' })), unzipSync(input));
    const cold = open('reopen.pptx', input);
    assert.deepEqual(summary(cold), initial, 'first generation with drift: ' + round);
    assert.equal(shape(cold, '5').name, 'Native image ' + round);
    cold.close(); d.close();
  }
});

test('K180/182/278 | native External click sequence, empty tmRoot, undo, compile and edit again', async () => {
  const originalDeck = doc('07');
  const entries = unzipSync(bytes('07'));
  const path = 'ppt/slides/slide1.xml';
  const empty = '<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"/></p:par></p:tnLst></p:timing>';
  entries[path] = Buffer.from(Buffer.from(entries[path]).toString().replace('</p:sld>', empty + '</p:sld>'));
  const emptyRoot = open('empty-root.pptx', zipSync(entries));
  for (const deck of [originalDeck, emptyRoot]) {
    const slide = () => deck.ast().presentation.slides[0];
    const before = slide();
    withoutArchives(() => {
      deck.apply({ kind: 'presentation.addAnimation', slideId: '256', shapeId: '2', trigger: 'onClick', preset: 'fade', durationMs: 750 });
      deck.undo();
      assert.deepEqual(slide(), before);
      deck.redo();
    });
    const [effect] = slide().animations;
    assert.equal(effect.durationMs, 750);
    assert.equal(new Set(slide().timingNodeIds).size, slide().timingNodeIds.length);
    assert.equal((await deck.validateSchema({})).invalidParts, 0);
    for (const archiveMode of ['full', 'incremental']) {
      const saved = deck.serialize({ archiveMode });
      const xml = Buffer.from(unzipSync(saved)[path]).toString();
      assert.match(xml, /nodeType="mainSeq"[^>]*>.*?delay="indefinite".*?nodeType="clickEffect".*?style.visibility.*?filter="fade"/su);
      assert.match(xml, /evt="onPrev".*?sldTgt.*?evt="onNext".*?sldTgt/su);
      const restored = open('restored.pptx', saved);
      const effects = () => restored.ast().presentation.slides[0].animations;
      assert.deepEqual(effects(), slide().animations);
      withoutArchives(() => {
        restored.apply({ kind: 'presentation.updateAnimation', slideId: '256', animationId: effect.id, durationMs: 1250 });
        assert.equal(effects()[0].durationMs, 1250);
        restored.apply({ kind: 'presentation.removeAnimation', slideId: '256', animationId: effect.id });
        assert.equal(effects().length, 0);
        assert.equal(restored.ast().presentation.slides[0].timing, undefined);
      });
      restored.close();
    }
    deck.close();
  }
});

test('K096/111 | UTF-16 selections never split a displayed character across runs or inside ZWJ and variation sequences', () => {
  const d = doc('07');
  const value = '汉e\u0301👩🏽‍🔬✈️🇨🇳Z';
  const anchor = { slideId: '256', shapeId: '2' };
  const lookup = (start, end) => read(d, { ...heading, range: { start, end } }).pptx;
  const substitute = (offset, search, replacement) => ({ kind: 'presentation.replaceTextMatch', ...anchor, paragraph: 0,
    offset, length: search.length, search, replacement });
  withoutArchives(() => {
    d.apply({ kind: 'presentation.setShapeText', ...anchor, paragraphs: [
      { runs: [{ text: '汉e' }, { text: value.slice(2), bold: true }] },
    ] });
    assert.equal(text(d), value);
    const state = d.state();
    for (const unsafe of ['e', '\u0301', '👩', '🏽', '🔬', '✈', '🇨']) {
      const at = value.indexOf(unsafe);
      assert.throws(() => lookup(at, at + unsafe.length));
      assert.throws(() => d.apply(substitute(at, unsafe, '!')));
      assert.equal(read(d, { scope: 'search', query: unsafe, page: 1 }).pptx.matches.items
        .some(row => row.shape === '2' && row.offset === at), false);
      if (unsafe !== 'e') assert.equal(d.apply(replace(unsafe, '?')).changed, false);
    }
    assert.throws(() => d.apply(replace('汉', '\ud83d')), /surrogate/u);
    assert.throws(() => d.apply({ kind: 'presentation.setShapeTextCharacters', ...anchor,
      replacements: [{ paragraphIndex: 0, runIndex: 0, expected: '汉e', text: '汉z' }] }), /character/u);
    assert.throws(() => d.apply({ kind: 'presentation.formatTextRange', ...anchor,
      range: { start: 3, end: 4 }, style: { bold: true } }), /character/u);
    assert.deepEqual(d.state(), state);
    const measured = read(d, { scope: 'layout', page: 1, shapeId: '2' }).pptx.boxes.items[0];
    assert.ok(measured.limitations.includes('cross-run-grapheme'));
    for (const { index, segment } of new Intl.Segmenter('zh', { granularity: 'grapheme' }).segment(value)) {
      assert.equal(lookup(index, index + segment.length).text, segment);
      assert.equal(selection(d, { range: { shapeId: '2', start: index, end: index + segment.length } }), segment);
      d.apply(substitute(index, segment, '改'));
      assert.equal(text(d), value.slice(0, index) + '改' + value.slice(index + segment.length));
      d.undo();
      assert.equal(text(d), value);
    }
    d.apply(substitute(1, 'e\u0301', 'é'));
  });
  assert.equal(text(reopen(d)), value.replace('e\u0301', 'é'));
});

test('K018/252/273 | stale group paths fail, expected page pixels do not excuse unrelated drift in the deck', () => {
  const nested = doc('85'), d = doc('07');
  withoutArchives(() => {
    const child = { scope: 'shape', slideId: '258', shapeId: '71', groupPath: ['79','78'] };
    assert.deepEqual(read(nested, child).pptx.shape.groupPath, child.groupPath);
    assert.throws(() => read(nested, { ...child, groupPath: ['78','79'] }), /组合路径/u);
    const expectedChanges = [{ slideId: '257', region: shape(d, '2', 1).bounds }];
    const report = (extra = {}) => read(d, { scope: 'delivery', compareSaved: true, issueKind: 'visual-change', expectedChanges, ...extra }).pptx;
    assert.deepEqual(report().visualChanges, []);
    const title = shape(d, '2', 1);
    d.apply({ kind: 'presentation.setShapeTextCharacters', slideId: '257', shapeId: '2',
      replacements: [{ paragraphIndex: 0, runIndex: 0, expected: title.text, text: 'Second page' }] });
    const expected = report();
    assert.equal(expected.issues.total, 0);
    assert.deepEqual(expected.visualChanges.map(change => change.slideId), ['257']);
    assert.ok(expected.visualChanges[0].changedPixels > 0);
    d.apply({ kind: 'presentation.setShapeTransform', slideId: '256', shapeId: '2', bounds: { ...shape(d, '2').bounds, x: 0 } });
    const both = report();
    assert.equal(both.measured, 3);
    assert.deepEqual(both.issues.items.map(item => item.slideId), ['256']);
    assert.ok(both.issues.items[0].outsidePixels > 0);
    assert.throws(() => report({ expectedChanges: [...expectedChanges, ...expectedChanges] }));
    const pin = { baselineSnapshot: both.baselineSnapshot, snapshot: read(d, {}).snapshot };
    d.acceptSaved(d.outputReceipt());
    assert.throws(() => report(pin), /快照/u);
    assert.deepEqual(report().visualChanges, []);
  });
});

test('K061/062/064/205/209/210/212 | bit-identical no-op, dual compiler and conformance matrix including signed and opaque packages', () => {
  const opaque = readFileSync(join(fixtures, 'comparison-36-opaque-mce-lexicals.pptx'));
  for (const key of ['31', '36', '37', '38', '39', '71', 'X36']) {
    const source = key === 'X36' ? opaque : bytes(key);
    const d = open(key + '.pptx', source);
    const family = key === '37' ? 'strict' : 'transitional';
    const irregular = ['36', '38', '39', 'X36'].includes(key);
    const part = irregular ? 'package/dispatch.xml' : 'ppt/presentation.xml';
    const check = deck => {
      const { source, presentation } = deck.ast();
      assert.equal(source.conformance, family);
      assert.equal(source.presentationPart, part);
      assert.equal(presentation.slides[0].partPath, irregular ? 'package/hall/inspection.xml' : 'ppt/slides/slide1.xml');
      return { slides: presentation.slides.map(s => [s.id, s.partPath, s.elements.map(o => [o.id, o.type, o.text])]),
        graph: source.relationshipSets, resources: deck.ast().resourcePaths };
    };
    const initial = check(d);
    withoutArchives(() => {
      read(d, { scope: 'slides' });
      renderPage(d, { width: 320 });
      renderPage(d, { width: 640 });
      d.preview();
    });
    for (const archiveMode of ['full', 'incremental']) assert.deepEqual(Buffer.from(d.serialize({ archiveMode })), source, key);
    if (key === '39') {
      assert.throws(() => d.apply(replace(text(d), 'Not permitted')), /signed/u);
      d.apply({ kind: 'document.removeDigitalSignatures' });
      const unsigned = reopen(d);
      assert.equal(unsigned.ast().presentation.package.specialParts.signatures.length, 0);
      d.undo();
      assert.deepEqual(Buffer.from(d.serialize()), source);
      assert.deepEqual(check(d), initial);
      d.close();
      continue;
    }
    const newTitle = 'Reopen ' + key;
    withoutArchives(() => d.apply(replace(text(d), newTitle)));
    const full = d.serialize({ archiveMode: 'full' }), incremental = d.serialize({ archiveMode: 'incremental' });
    assert.deepEqual(unzipSync(full), unzipSync(incremental), key);
    const a = open('full.pptx', full), b = open('incremental.pptx', incremental);
    assert.equal(text(a), newTitle);
    assert.deepEqual(check(a), check(b), key);
    assert.deepEqual(check(a).graph, initial.graph, key);
    assert.deepEqual(check(b).resources, initial.resources, key);
    d.close(); a.close(); b.close();
  }
});

test('K273 | a missing picture and broken internal jump on the same page block delivery independently', async () => {
  const { deliveryReport } = await runtime('render/delivery.js');
  const deck = doc('23'), ast = deck.ast();
  const [first] = ast.presentation.slides;
  const elements = first.elements.map(item => item.id === '5' ? { ...item, resourceId: 'ppt/media/absent.png' } :
    item.id === '6' ? { ...item, clickAction: { kind: 'slide', targetSlideId: 'absent' } } : item);
  const snapshot = { ...ast, presentation: { ...ast.presentation, slides: [{ ...first, elements }] } };
  const current = { ast: snapshot, entries: new Map(), snapshot: 'local@0' };
  const report = withoutArchives(() => deliveryReport(current, current, { page: 1, limit: 100 }));
  assert.equal(report.status, 'blocked');
  assert.equal(report.issues.items.find(issue => issue.code === 'missing-resource').shapeId, '5');
  assert.equal(report.issues.items.find(issue => issue.code === 'broken-link').shapeId, '6');
  assert.ok(report.unchecked.includes('glyph-coverage'));
  assert.notEqual(read(deck, { scope: 'delivery', page: 1 }).pptx.status, 'ready');
});

test('K151/263/264/265 | multi-plot conversion and external data do not bypass preview or transactional checks', () => {
  const combo = doc('79'), linked = doc('093');
  withoutArchives(() => {
    const kind = (page) => read(linked, { page, scope: 'chart', shapeId: '2' }).pptx.chart.source.kind;
    assert.equal(kind(1), 'embedded');
    assert.equal(kind(2), 'external');
    assert.throws(() => read(linked, { scope: 'chart', page: 2, shapeId: '2', address: 'A1' }), /无法访问/u);
    const target = { slideId: '257', shapeId: '5' };
    const capabilities = read(combo, { ...target, scope: 'capabilities' }).pptx.capabilities;
    const convert = capabilities.operations.find(row => row.command === 'presentation.setChartType');
    assert.equal(convert.status, 'blocked');
    assert.equal(convert.reason, 'multiple-plots');
    const proposal = { kind: convert.command, ...target, chartType: 'line' };
    const before = combo.ast(), state = combo.state();
    let error;
    assert.throws(() => combo.preflight(proposal), err => { error = err.message; return /single/u.test(error) });
    assert.throws(() => combo.apply(proposal), err => err.message === error);
    assert.equal(combo.ast(), before);
    assert.equal(shape(combo, '5', 1).plots.length, 2);
    assert.deepEqual(combo.state(), state);
  });
});

test('K180/182 | moving the middle click to an independent trigger preserves order until the explicit move', () => {
  const d = doc('58');
  const slide = () => d.ast().presentation.slides[0];
  const effects = () => slide().animations;
  const order = () => effects().map(i => i.targetShapeId);
  const edit = (kind, props) => d.apply({ kind: 'presentation.' + kind, slideId: '256', ...props });
  withoutArchives(() => {
    for (const shapeId of ['5','6','7']) edit('addAnimation', { shapeId, preset: 'fade', trigger: 'onClick', durationMs: 750 });
    const animationId = effects()[1].id;
    edit('updateAnimation', { animationId, trigger: 'shapeClick', triggerShapeId: '4' });
    assert.deepEqual(order(), ['5','6','7']);
    assert.equal(effects()[1].triggerShapeId, '4');
    edit('moveAnimation', { animationId, position: 2 });
    assert.deepEqual(order(), ['5','7','6']);
    d.undo(); assert.deepEqual(order(), ['5','6','7']); d.redo();
    assert.equal(new Set(slide().timingNodeIds).size, slide().timingNodeIds.length);
  });
  const saved = d.serialize({ archiveMode: 'incremental' });
  const xml = Buffer.from(unzipSync(saved)[slide().partPath]).toString();
  assert.equal(xml.match(/nodeType="mainSeq"/gu).length, 1);
  assert.deepEqual(open('mixed.pptx', saved).ast().presentation.slides[0].animations, effects());
});

test('K025 | native numerator and denominator reads, stale expected value and adjacent formula isolation', () => {
  const d = doc('49'), target = { slideId: '256', shapeId: '4', paragraph: 0, equation: 0 };
  const slot = (d, address, options) => read(d, { scope: 'math', ...target, address, ...options }).pptx.node;
  const current = read(d, { scope: 'math', ...target });
  const address = '0.0.1', numerator = '0.0.0';
  const command = { ...target, kind: 'presentation.setMathSlot', address, expected: slot(d, address).expected, text: '19' };
  withoutArchives(() => {
    assert.equal(command.expected, '4');
    assert.equal(slot(d, numerator).expected, 'x^2');
    d.apply(command);
    const before = d.ast();
    assert.equal(slot(d, address).expected, '19');
    assert.equal(slot(d, numerator).expected, 'x^2');
    assert.throws(() => slot(d, '0.0.7'), /失效/u);
    assert.throws(() => slot(d, address, { snapshot: current.snapshot }), /快照/u);
    assert.throws(() => d.apply({ ...command, text: '7' }), /changed/u);
    assert.throws(() => d.apply({ ...command, equation: 88 }));
    assert.equal(d.ast(), before);
  });
  assert.equal(slot(reopen(d), address).expected, '19');
});

test('K151 | embedded and linked workbooks with identical local rIds on the very same slide', () => {
  // Compose the input fixture only. Retain both native chart parts and their separate relationship tables.
  const parts = unzipSync(bytes('093'));
  const page = 'ppt/slides/slide1.xml', rels = 'ppt/slides/_rels/slide1.xml.rels';
  const xml = path => Buffer.from(parts[path]).toString();
  const frame = xml('ppt/slides/slide2.xml').match(/<p:graphicFrame\b[\s\S]*?<\/p:graphicFrame>/u)[0]
    .replace('id="2"', 'id="99"').replace('name="Chart 2"', 'name="Linked chart"');
  const link = xml('ppt/slides/_rels/slide2.xml.rels').match(/<Relationship Id="rIdMokrewChart257_2"[^>]+\/>/u)[0];
  parts[page] = Buffer.from(xml(page).replace('</p:spTree>', frame + '</p:spTree>'));
  parts[rels] = Buffer.from(xml(rels).replace('</Relationships>', link + '</Relationships>'));
  const d = open('combined.pptx', zipSync(parts));
  const reference = doc('093');
  const chart = (d, shapeId, page = 1, address) => read(d, { page, shapeId, scope: 'chart', address }).pptx.chart;
  withoutArchives(() => {
    const local = chart(d, '2'), external = chart(d, '99');
    assert.equal(local.source.kind, 'embedded');
    assert.equal(external.source.kind, 'external');
    assert.deepEqual(external.source, chart(reference, '2', 2).source);
    assert.deepEqual(external.series, chart(reference, '2', 2).series);
    assert.equal(external.sourceCell, undefined);
    assert.throws(() => chart(d, '99', 1, 'Sheet1!A1'), /无法访问/u);
    assert.deepEqual(chart(d, '2', 1, 'Sheet1!A1').sourceCell, chart(reference, '2', 1, 'Sheet1!A1').sourceCell);
    assert.equal(d.state().dirty, false);
  });
});

const textMetrics = (d, page, shapeId, width = 960) =>
  read(d, { scope: 'layout', page, shapeId, width }).pptx.boxes.items[0];

test('K106–108 | scoped embedded font variants, raw and compressed sources, OS/2 restrictions and precise fallback ranges', async () => {
  const { GlobalFonts } = await import('@napi-rs/canvas');
  const d = doc('46'), icons = doc('50');
  const metrics = (d, shapeId) => textMetrics(d, 1, shapeId);
  withoutArchives(() => {
    for (const [index, variant] of ['regular', 'bold', 'italic', 'boldItalic'].entries()) {
      const id = String(index + 4), measured = metrics(d, id);
      const font = measured.fonts.find(f => f.source === 'embedded');
      assert.equal(font.variant, variant);
      assert.equal(font.access.embedding, 'installable');
      assert.equal(font.access.editable, true);
      assert.equal(font.encoding, index % 2 ? 'eot' : 'sfnt');
      assert.match(font.digest, /^[a-f0-9]{64}$/u);
      assert.equal(GlobalFonts.has('MokrewEmbedded' + font.digest), false);
      const span = measured.fontRanges.find(r => measured.fonts[r.font] === font);
      assert.equal(shape(d, id).text.slice(span.start, span.end), shape(d, id).textBody.paragraphs.at(-1).text);
    }
    for (const [id, encoding] of [['4', 'eot-mtx'], ['5', 'sfnt']]) {
      const font = metrics(icons, id).fonts.find(f => f.source === 'embedded');
      assert.equal(font.encoding, encoding);
      assert.equal(font.access.preview, true);
      assert.equal(font.access.editable, false);
      assert.equal(font.access.embedding, 'preview-print');
    }
    assert.deepEqual(metrics(d, '4'), metrics(d, '4'));
  });
  const z = unzipSync(bytes('46'));
  z['ppt/fonts/metric-bold.fntdata'] = new Uint8Array(80);
  const source = zipSync(z), damaged = open('damaged-variant.pptx', source);
  const box = metrics(damaged, '5');
  const span = box.fontRanges.find(r => box.fonts[r.font].fallback);
  assert.ok(span.start > 0);
  assert.equal(box.fonts[span.font].requested, 'Echo Ink Fixture Metric');
  assert.equal(box.fonts[span.font].reason, 'missing-font-resource');
  assert.equal(metrics(damaged, '4').fonts.at(-1).source, 'embedded');
  assert.equal(shape(damaged, '5').textBody.paragraphs.at(-1).runs[0].fontFamily, 'Echo Ink Fixture Metric');
  assert.deepEqual(Buffer.from(damaged.serialize()), Buffer.from(source));
  damaged.apply({ kind: 'presentation.setShapeName', slideId: '256', shapeId: '4', name: 'Retain fonts' });
  const fontParts = parts => Object.fromEntries(Object.entries(parts).filter(([path]) => path.startsWith('ppt/fonts/')));
  assert.deepEqual(fontParts(unzipSync(damaged.serialize())), fontParts(z));
});

test('K106/114–117 | text overflow, measured shrink, expansion, columns and stable geometry across resolutions and five saves', () => {
  const d = doc('45'), original = d.ast(), history = d.state();
  const reading = id => textMetrics(d, 2, id);
  const scale = reading('5').scale;
  withoutArchives(() => {
    const fixed = reading('4'), shrink = reading('5'), grow = reading('6');
    assert.ok(fixed.overflow.y && fixed.clippedRanges.length && !fixed.expansion.amount && fixed.scale === 1);
    assert.ok(shrink.scale < shrink.initialScale && shrink.initialScale === 0.8 && shrink.lineSpaceReduction === 5);
    assert.equal(shrink.overflow.y, 0);
    assert.equal(shrink.clippedRanges.length, 0);
    assert.ok(grow.expansion.amount > 0 && grow.scale === 1 && !grow.overflow.y && !grow.clippedRanges.length);
    for (const [page, id] of [[1, '4'], [1, '7'], [2, '5']]) {
      const one = textMetrics(d, page, id);
      for (const width of [480, 960, 1920]) assert.deepEqual(textMetrics(d, page, id, width), one);
    }
    const columns = textMetrics(d, 1, '7');
    assert.deepEqual([...new Set(columns.lines.map(l => l.column))], [0, 1]);
    assert.ok(columns.lines[0].bounds.x > columns.lines.at(-1).bounds.x);
    assert.equal(columns.lines.at(-1).end, shape(d, '7').text.length);
    assert.equal(d.ast(), original);
    assert.deepEqual(d.state(), history);
    const body = shape(d, '5', 1).textBody;
    d.apply({ kind: 'presentation.setShapeText', slideId: '257', shapeId: '5', paragraphs: [
      ...body.paragraphs.map(p => ({ runs: p.runs.map(r => ({ text: r.text, fontSize: r.fontSize })) })),
      { runs: [{ text: 'One more full paragraph for this check', fontSize: 20.5 }] },
    ] });
    assert.ok(reading('5').scale < scale);
    d.undo();
    assert.equal(reading('5').scale, scale);
  });
  let live = d;
  for (let pass = 0; pass < 5; pass++) {
    live.apply({ kind: 'presentation.setShapeName', slideId: '257', shapeId: '5', name: 'Cycle ' + pass });
    live = reopen(live);
    const measured = textMetrics(live, 2, '5');
    assert.equal(measured.scale, scale);
    assert.equal(measured.initialScale, 0.8);
    assert.equal(shape(live, '5', 1).textBody.paragraphs[0].runs[0].fontSize, 20.5);
  }
});

test('K095/110/112/113 | native paragraph spacing, repeated empty paragraphs, baseline shifts and decimal tabs', () => {
  const d = doc('22'), w = doc('21'), target = { slideId: '256', shapeId: '6' };
  const metrics = () => textMetrics(d, 1, '6');
  const paragraphs = properties => ({ kind: 'presentation.setParagraphProperties', ...target, properties });
  const original = shape(d, '6').text;
  const blank = ['  Keep spaces  ', '', '', ' End '];
  withoutArchives(() => {
    w.apply({ kind: 'presentation.setShapeText', slideId: '256', shapeId: '2',
      paragraphs: blank.map(text => ({ runs: [{ text }] })) });
    assert.equal(shape(w, '2').text, blank.join('\n'));
    assert.deepEqual(read(w, heading).pptx.paragraphs.items.map(p => p.text), blank);
    const points = value => ({ kind: 'points', value });
    d.apply(paragraphs({ lineSpacing: points(28), spaceBefore: points(2), spaceAfter: points(4), marginLeft: 30, indent: -30,
      bullet: { kind: 'number', type: 'arabicPeriod', startAt: 9 } }));
    const fixed = metrics().lines;
    assert.deepEqual(fixed.map(l => l.marker), ['9.', '10.', '11.']);
    assert.equal(fixed[2].baseline[0].y - fixed[0].baseline[0].y, 2 * 34 * 12700);
    assert.equal(fixed[2].bounds.y + fixed[2].bounds.height - fixed[0].bounds.y, 96 * 12700);
    d.apply(paragraphs({ lineSpacing: { kind: 'percent', value: 150 } }));
    const proportional = metrics().lines;
    assert.ok(proportional[1].bounds.height > fixed[1].bounds.height);
    d.apply({ ...target, kind: 'presentation.formatTextRange', range: { start: 16, end: 20 }, style: { fontSize: 26, bold: true, spacing: 1.2 } });
    const bigger = metrics();
    assert.equal(bigger.lines[0].bounds.height, proportional[0].bounds.height);
    assert.ok(bigger.lines[1].bounds.height > proportional[1].bounds.height);
    assert.equal(bigger.lines[2].baseline[0].y - proportional[2].baseline[0].y, bigger.lines[1].bounds.height - proportional[1].bounds.height);
    d.apply({ ...target, kind: 'presentation.formatTextRange', range: { start: 16, end: 20 }, style: { baseline: 30 } });
    const after = metrics(), raised = after.fonts.find(f => f.shift > 0);
    assert.equal(raised.size, 26 * 0.65);
    assert.equal(raised.variant, 'bold');
    assert.equal(raised.tracking, 1.2);
    assert.ok(after.lines[1].bounds.width < bigger.lines[1].bounds.width);
    assert.equal(shape(d, '6').text, original);
    for (const width of [480, 1920]) assert.deepEqual(textMetrics(d, 1, '6', width), after);
    d.apply({ kind: 'presentation.setShapeText', ...target, paragraphs: ['A\t3.14','B\t123.4'].map(text =>
      ({ alignment: 'left', runs: [{ text, fontSize: 16, fontFamily: 'Arial' }] })) });
    const before = metrics();
    const stops = [{ position: 120, alignment: 'decimal' }];
    d.apply(paragraphs({ tabStops: stops, defaultTabSize: 40, marginRight: 10 }));
    const columns = metrics().lines;
    assert.equal(columns.length, 2);
    const decimal = columns.map(l => l.tabs[0].end.x);
    assert.ok(decimal[1] < decimal[0]);
    const stable = d.ast();
    for (const tabStops of [[...stops, ...stops], [{ alignment: 'bogus', position: 20 }], Array(33).fill(stops[0])]) {
      assert.throws(() => d.apply(paragraphs({ tabStops })));
      assert.equal(d.ast(), stable);
    }
    d.apply(paragraphs({ tabStops: [] }));
    assert.notEqual(metrics().lines[0].tabs[0].end.x, decimal[0]);
    d.undo();
    assert.deepEqual(metrics().lines, columns);
    d.undo();
    assert.deepEqual(metrics(), before);
    d.redo();
  });
  const saved = reopen(d);
  assert.deepEqual(textMetrics(saved, 1, '6').lines, metrics().lines);
  assert.deepEqual(shape(saved, '6').textBody.paragraphs[1].tabStops, [{ position: 120, alignment: 'decimal' }]);
  assert.deepEqual(read(reopen(w), heading).pptx.paragraphs.items.map(p => p.text), blank);
});

test('K055/172 | caption staging and moving a page with edited speaker notes preserve original resources and layout', () => {
  const media = doc('55'), notes = doc('05');
  const video = d => shape(d, '90').mediaCaptions;
  const before = video(media), source = media.ast().source;
  const caption = readFileSync(join(fixtures, 'pptx-55-harbor-english.vtt'));
  const slide = notes.ast().presentation.slides[0];
  const newText = '北岸交接，复核时间';
  const note = d => read(d, { scope: 'notes', slideId: slide.id }).pptx.notes.lines.items[0].text;
  withoutArchives(() => {
    media.apply({ kind: 'presentation.addMediaCaption', slideId: '256', shapeId: '90', label: 'Check', language: 'en-US',
      dataBase64: caption.toString('base64') });
    assert.equal(media.ast().source, source);
    const id = video(media).at(-1).resourceId;
    assert.deepEqual(Buffer.from(media.readPreviewResource(id).bytes), caption);
    assert.equal(video(media).length, before.length + 1);
    media.undo();
    assert.deepEqual(video(media), before);
    assert.throws(() => media.readPreviewResource(id));
    media.redo();
    notes.apply({ kind: 'presentation.setNotesText', slideId: slide.id, paragraphs: [{ runs: [{ text: newText }] }] });
    notes.apply({ kind: 'presentation.moveSlide', slideId: slide.id, position: 1 });
    assert.equal(note(notes), newText);
    assert.equal(notes.ast().presentation.slides[1].id, slide.id);
  });
  const fresh = reopen(notes), moved = fresh.ast().presentation.slides[1];
  assert.equal(note(fresh), newText);
  assert.equal(moved.layout.partPath, slide.layout.partPath);
  assert.deepEqual(moved.elements.map(n => n.text), slide.elements.map(n => n.text));
  assert.equal(video(reopen(media)).at(-1).label, 'Check');
});

test('K057/211 | compiled part inspection is explicitly pinned, cancellable and cannot publish into the Editor', async () => {
  const d = doc('07');
  withoutArchives(() => {
    d.apply(replace(original, 'Check output parts'));
    read(d, { scope: 'quality' });
    assert.equal(d.lastCompilation(), undefined);
  });
  const before = d.ast(), state = d.state(), snapshot = read(d, {}).snapshot;
  const preview = d.inspectPackage({ section: 'overview' });
  assert.equal(preview.outputSnapshot, snapshot);
  assert.equal(preview.basis, 'compiled-parts');
  assert.equal(preview.revision, state.revision);
  assert.equal(d.ast(), before);
  assert.deepEqual(d.state(), state);
  const target = { part: before.presentation.slides[0].partPath };
  const stopped = AbortSignal.abort();
  calls.length = 0;
  await assert.rejects(() => d.validateSchema(target, stopped), { name: 'AbortError' });
  assert.throws(() => d.inspectPackage({ section: 'overview' }, stopped), { name: 'AbortError' });
  assert.deepEqual(calls, []);
  const pending = d.validateSchema(target);
  d.apply(replace('Check output parts', 'Newer draft'));
  const current = d.ast(), next = d.state();
  const result = await pending;
  assert.equal(result.invalidParts, 0);
  assert.equal(result.outputSnapshot, snapshot);
  assert.equal(result.revision, state.revision);
  assert.notEqual(read(d, {}).snapshot, result.outputSnapshot);
  assert.equal(current, d.ast());
  assert.deepEqual(next, d.state());
  assert.equal(text(d), 'Newer draft');
  assert.equal(d.lastCompilation(), undefined);
});

test('K114/116 | independent anchor, rotation and empty text area, previewed resize is only an explicit Editor command', () => {
  const d = doc('45'), target = { slideId: '256', shapeId: '2' };
  const update = properties => d.apply({ ...target, kind: 'presentation.setTextBoxProperties', properties });
  const original = shape(d, '2').bounds;
  const inspect = () => textMetrics(d, 1, '2');
  const draft = d.state();
  const grow = textMetrics(d, 2, '6');
  assert.deepEqual(d.state(), draft);
  assert.equal(grow.resize.bounds.height, shape(d, '6', 1).bounds.height + grow.expansion.amount);
  withoutArchives(() => {
    d.apply(grow.resize);
    assert.equal(textMetrics(d, 2, '6').expansion.amount, 0);
    d.undo();
    assert.deepEqual(textMetrics(d, 2, '6'), grow);
    d.apply({ kind: 'presentation.setShapeTransform', ...target, bounds: { ...original, height: 1400000 } });
    const y = ['top','middle','bottom'].map(anchor => {
      update({ anchor, topInset: 7, bottomInset: 11, leftInset: 4, rightInset: 18 });
      return inspect().lines[0].baseline[0].y;
    });
    assert.ok(y[0] < y[1] && y[1] < y[2]);
    assert.ok(Math.abs(y[1] - (y[0] + y[2]) / 2) <= 1);
    d.apply({ kind: 'presentation.setShapeTransform', ...target, bounds: shape(d, '2').bounds, rotation: 90 });
    assert.equal(inspect().anchor, 'bottom');
    const [a, b] = inspect().lines[0].baseline;
    assert.ok(Math.abs(a.x - b.x) < 2 && a.y < b.y);
    update({ leftInset: 500, rightInset: 500 });
    const zero = inspect();
    assert.ok(zero.clippedRanges.length);
    assert.deepEqual(inspect(), zero);
  });
});

test('K186 | medium transition default and native explicit duration share the presentation timing resolver', async () => {
  const { pptxTransitionDuration } = await from('pptx-shared', 'pptx-transition.js');
  const d = doc('55');
  const original = d.ast().presentation.slides[0].transition;
  assert.equal(original.durationMs, undefined);
  assert.equal(original.speed, 'med');
  assert.equal(pptxTransitionDuration(original), 750);
  withoutArchives(() => {
    d.apply({ kind: 'presentation.setSlideTransition', slideId: '256', transition: { durationMs: 1200 }, patch: true });
    assert.equal(pptxTransitionDuration(d.ast().presentation.slides[0].transition), 1200);
    d.undo();
    assert.equal(pptxTransitionDuration(d.ast().presentation.slides[0].transition), 750);
    d.redo();
  });
  const restored = reopen(d).ast().presentation.slides[0].transition;
  assert.equal(restored.durationMs, 1200);
  assert.equal(restored.advanceOnClick, true);
  assert.equal(pptxTransitionDuration(restored), 1200);
});

test('K163–165 | hierarchy deletion promotes descendants, palette reset preserves nodes, conversion and split undo', () => {
  const d = doc('65'), style = doc('67'), list = doc('72'), drawing = doc('66');
  const target = { slideId: '257', shapeId: '31' };
  const graph = d => shape(d, '31', 1).diagram.hierarchy;
  const node = (d, title) => graph(d).find(n => n.title === title);
  const initial = graph(d);
  const selected = { ...target, nodeId: node(d, 'Gauge log').id };
  const parent = title => graph(d).find(n => n.id === node(d, title).parentId)?.title;
  const levels = () => {
    for (const n of graph(d)) if (n.parentId) assert.equal(graph(d).find(x => x.id === n.parentId).depth, n.depth - 1);
    assert.equal(graph(d).filter(n => !n.parentId).length, 1);
  };
  withoutArchives(() => {
    for (const direction of ['promote', 'demote']) {
      d.apply({ ...selected, kind: 'presentation.changeDiagramNodeLevel', direction });
      assert.equal(parent('Gauge log'), direction === 'promote' ? 'Shift lead' : 'Intake');
      assert.equal(parent('Gauge audit'), 'Gauge log');
      levels();
    }
    const before = graph(d);
    d.apply({ ...selected, kind: 'presentation.deleteDiagramNode' });
    levels();
    assert.equal(parent('Gauge audit'), 'Intake');
    assert.deepEqual(graph(d).map(n => n.title), before.filter(n => n.id !== selected.nodeId).map(n => n.title));
    assert.throws(() => d.apply({ ...target, kind: 'presentation.deleteDiagramNode', nodeId: node(d, 'Canal dispatch').id }), /root/u);
    d.undo(); d.undo(); d.undo();
    assert.deepEqual(graph(d), initial);
    d.redo(); d.redo(); d.redo();
    const native = { shapeId: '31', slideId: '256' };
    const first = shape(style, '31').diagram;
    style.apply({ ...native, kind: 'presentation.setDiagramPalette', palette: 'accent3' });
    style.apply({ ...native, kind: 'presentation.resetDiagramStyle' });
    const reset = shape(style, '31').diagram;
    assert.equal(reset.appearance.palette, 'accent1');
    assert.deepEqual(reset.labels, first.labels);
    assert.deepEqual(reset.connections, first.connections);
    const original = list.ast().presentation.slides[0].elements[0];
    list.apply({ ...native, kind: 'presentation.convertListToDiagram', shapeId: original.id });
    assert.deepEqual(shape(list, original.id).diagram.labels, original.textBody.paragraphs.map(p => p.text));
    list.undo();
    assert.deepEqual(shape(list, original.id), original);
    const diagram = shape(drawing, '31');
    const image = diagram.diagram.drawing.find(s => s.fill?.resourceId);
    const resource = drawing.readPreviewResource(image.fill.resourceId).bytes;
    drawing.apply({ ...native, kind: 'presentation.splitDiagramShapes' });
    const split = shape(drawing, '31').children.find(s => s.fill?.resourceId === image.fill.resourceId);
    assert.deepEqual(split.bounds, image.bounds);
    assert.notEqual(split.fill.relationshipId, image.fill.relationshipId);
    drawing.undo();
    assert.deepEqual(shape(drawing, '31'), diagram);
    assert.deepEqual(drawing.readPreviewResource(image.fill.resourceId).bytes, resource);
  });
  assert.deepEqual(graph(reopen(d)), graph(d));
  assert.deepEqual(shape(reopen(style), '31').diagram.connections, shape(style, '31').diagram.connections);
});

test('K026/169 | duplicate the native model and its preview together, move only the copy and retire both identities', () => {
  const d = doc('81'), diagram = doc('60');
  const models = (d, shapeId) => read(d, { scope: 'model3d', page: 1, shapeId }).pptx.models.items;
  const source = models(d, '87')[0];
  assert.deepEqual(models(d, '77'), [source]);
  assert.equal(source.display.camera.perspective.fov, '2550000');
  assert.equal(source.display.transform.rotation.ay, '660000');
  assert.equal(source.display.lighting[0].color.val, 'FFFFFF');
  assert.equal(source.display.viewport.viewportSz, '4800000');
  assert.equal(source.preview, 'fallback-picture');
  assert.equal(source.placement, 'paired-frame');
  const before = d.ast();
  const slideId = '256';
  let copy;
  withoutArchives(() => {
    const request = { scope: 'diagram', page: 1, shapeId: '31' };
    const second = read(diagram, request).pptx.nodes.items.filter(item => item.text)[1];
    const one = read(diagram, { ...request, nodeId: second.id }).pptx.nodes;
    assert.equal(one.total, 1);
    assert.equal(one.items[0].text, 'Gate review');
    assert.equal(one.items[0].editable, true);
    d.apply({ kind: 'presentation.duplicateShape', slideId, shapeId: '87', offsetX: 100000 });
    copy = models(d)[1];
    assert.equal(models(d).length, 3);
    assert.equal(new Set(models(d).flatMap(m => [m.primaryDrawingId, m.drawingId])).size, 6);
    assert.equal(copy.fallback.bounds.x, source.fallback.bounds.x + 100000);
    assert.deepEqual(copy.sources, source.sources);
    assert.deepEqual(copy.display, source.display);
    d.undo();
    assert.equal(d.ast(), before);
    d.redo();
    const target = { slideId, shapeId: copy.drawingId };
    d.apply({ ...target, kind: 'presentation.setShapeTransform', bounds: { ...copy.fallback.bounds, x: 5700000 }, rotation: 12 });
    d.apply({ ...target, kind: 'presentation.setImageCrop', crop: { left: 6, right: 5, top: 2, bottom: 1 } });
    const changed = models(d, copy.primaryDrawingId)[0];
    assert.equal(changed.fallback.editsAffectModelData, false);
    assert.equal(changed.fallback.crop.left, 6);
    assert.deepEqual(changed.sources, source.sources);
    assert.deepEqual(models(d, '87')[0], source);
  });
  const output = d.serialize({ archiveMode: 'incremental' }), packageParts = unzipSync(output);
  const slide = Buffer.from(packageParts['ppt/slides/slide1.xml']).toString();
  assert.equal(slide.match(/<am3d:model3d\b/gu).length, 3);
  assert.match(slide, /<p:xfrm rot="720000"><a:off x="5700000"/u);
  for (const path of [source.partPath, source.raster.partPath]) assert.deepEqual(packageParts[path], unzipSync(bytes('81'))[path]);
  const saved = open('saved-model.pptx', output);
  assert.deepEqual(models(saved), models(d));
  saved.apply({ kind: 'presentation.deleteShape', slideId, shapeId: copy.drawingId });
  assert.deepEqual(models(saved), [source, models(doc('81'))[1]]);
  assert.deepEqual(models(reopen(saved)), models(saved));
  saved.undo();
  assert.deepEqual(models(saved), models(d));
  const paired = doc('81');
  paired.apply({ kind: 'presentation.duplicateShapes', slideId, shapeIds: ['87', '88'], dx: 10000, dy: 50000 });
  assert.equal(models(paired).length, 4);
  assert.deepEqual(models(reopen(paired)), models(paired));
});

test('K068/168 | 51 and 093 require no external fetch, and a cover edit preserves embedded and linked sources', () => {
  const fetch = globalThis.fetch;
  let attempts = 0;
  globalThis.fetch = () => { attempts++; throw new Error('unexpected external fetch'); };
  try {
    const d = doc('51'), external = doc('093');
    const objects = d => d.ast().presentation.slides.flatMap(s => s.elements.filter(e => e.type === 'embedded-object').map(e => e.embeddedObject));
    const before = objects(d);
    assert.equal(before[2].kind, 'linked');
    assert.equal(before[2].automaticUpdate, false);
    assert.ok(before[0].sourcePartPath.endsWith('.xlsx') && before[1].sourcePartPath.endsWith('.bin'));
    withoutArchives(() => {
      assert.equal(read(external, { scope: 'chart', page: 2, shapeId: '2' }).pptx.chart.source.kind, 'external');
      read(d, { scope: 'slide', page: 2 });
      d.apply({ kind: 'presentation.setShapeText', slideId: '256', shapeId: '2', paragraphs: [{ runs: [{ text: 'Revised cover' }] }] });
      assert.deepEqual(objects(d), before);
    });
    const input = unzipSync(bytes('51')), output = d.serialize(), files = unzipSync(output);
    for (const source of before.slice(0, 2)) {
      assert.deepEqual(files[source.sourcePartPath], input[source.sourcePartPath]);
      assert.deepEqual(files[source.fallback.resourceId], input[source.fallback.resourceId]);
    }
    assert.deepEqual(objects(open('retained.pptx', output)), before);
    assert.equal(attempts, 0);
  } finally { globalThis.fetch = fetch; }
});

test('K058/235 | negative controls catch direct part mutation and filesystem writes in an Editor transaction', async () => {
  const { spawnSync } = await import('node:child_process');
  const area = mkdtempSync(join(tmpdir(), 'mokrew-editor-probes-'));
  try {
    const guard = pathToFileURL(resolve('scripts/pptx-ast-guard.mjs')).href;
    const packageUrl = pathToFileURL(join(tree, 'node_modules/@mokrew/document/dist/opc/opc/package.js')).href;
    for (const [expression, expected] of [
      ["writeArchiveText(new Map(), 'ppt/slides/slide1.xml', '<bogus/>')", 'writeArchiveText'],
      ["writeFileSync('blocked.pptx', '')", 'fs.writeFileSync'],
      ["renameSync('missing.pptx', 'blocked.pptx')", 'fs.renameSync'],
    ]) {
      const env = { ...process.env };
      delete env.MOKREW_PPTX_GUARD_REPORT;
      const result = spawnSync(process.execPath, ['--import', guard, '--input-type=module', '-e', [
        "import { writeFileSync, renameSync } from 'node:fs';",
        'import { writeArchiveText } from ' + JSON.stringify(packageUrl) + ';',
        'globalThis.__mokrewPptxEditGuard.run(() => ' + expression + ", [{}, { kind: 'invalid.test' }]);",
      ].join('\n')], { cwd: area, env, encoding: 'utf8' });
      assert.equal(result.status, 1);
      assert.ok(result.stderr.includes('PPTX Editor invoked ' + expected), result.stderr);
      assert.deepEqual(readdirSync(area), []);
    }
  } finally { rmSync(area, { recursive: true, force: true }); }
});

test('K141 | stable cell addresses resolve after preceding batch operations, row and column edits, undo, and save', async () => {
  const d = doc('07');
  const table = { slideId: '256', shapeId: '5' };
  const cell = (d, cellId) => read(d, { scope: 'table', ...table, cellId }).pptx.cell;
  const before = cell(d, tableTarget.cellId);
  const key = before.cellKey;
  assert.ok(key.startsWith('pptx:cell:'));
  assert.equal(cell(d, key).text, 'North Pier');
  const row = { kind: 'presentation.insertTableRow', ...table, referenceRowId: '5:row:0', position: 'before' };
  const column = { kind: 'presentation.insertTableColumn', ...table, referenceColumnId: '5:column:0', position: 'before' };
  const edit = { kind: 'presentation.setTableCellText', ...table, cellId: key, paragraphs: [{ runs: [{ text: 'Edited by stable key' }] }] };
  const command = { kind: 'document.batch', commands: [row, column, edit] };
  withoutArchives(() => {
    d.apply(row);
    assert.equal(cell(d, key).row, 2);
    assert.equal(cell(d, key).text, before.text);
    assert.equal(cell(d, tableTarget.cellId).text, 'Station');
    d.undo();
    assert.deepEqual(cell(d, key), before);
    d.preflight(command);
    assert.deepEqual(cell(d, key), before);
    d.apply(command);
    assert.equal(cell(d, key).id, '5:cell:2:1');
    assert.equal(cell(d, key).text, 'Edited by stable key');
    assert.equal(read(d, { scope: 'text', ...table, cellId: key }).pptx.paragraphs.items[0].text, 'Edited by stable key');
    const current = shape(d, '5');
    assert.ok(current.rows.every(r => r.cells.length === current.columns.length));
    assert.equal(new Set(current.rows.map(r => r.nativeId)).size, current.rows.length);
    assert.equal(new Set(current.columns.map(c => c.nativeId)).size, current.columns.length);
    d.apply({ kind: 'presentation.deleteTableRow', ...table, rowId: '5:row:2' });
    assert.throws(() => cell(d, key), /已删除/u);
    const gone = d.ast();
    assert.throws(() => d.apply(edit), /已删除/u);
    assert.equal(d.ast(), gone);
    d.undo();
    assert.throws(() => d.apply({ ...edit, cellId: key.replace(':256:', ':257:') }), /不符/u);
  });
  const restored = reopen(d, 'incremental');
  assert.equal(cell(restored, key).text, 'Edited by stable key');
  assert.equal(cell(restored, key).id, '5:cell:2:1');
  assert.equal((await restored.validateSchema({ part: 'ppt/slides/slide1.xml' })).invalidParts, 0);
});

test('K143/146 | 2 × 2 ownership and borders, overlap refusal and all-or-nothing 2 × 3 range paste', () => {
  const d = doc('07'), table = { shapeId: '5', slideId: '256' };
  const cell = (row, col) => read(d, { scope: 'table', ...table, cellId: '5:cell:' + row + ':' + col }).pptx.cell;
  const merge = { kind: 'presentation.mergeTableCells', ...table, startCellId: cell(1, 0).cellKey, endCellId: cell(2, 1).cellKey };
  const before = grid(shape(d, '5')), borders = shape(d, '5').rows.map(r => r.cells.map(c => c.borders));
  const values = [['  1 ', 'North\nPier', ''], ['x', '2', ' y ']];
  const paste = { kind: 'presentation.pasteTableRange', ...table, values };
  withoutArchives(() => {
    d.apply(merge);
    const owner = cell(1, 0);
    for (const [r,c] of [[1,0],[1,1],[2,0],[2,1]]) {
      const current = cell(r, c);
      assert.equal(current.covered, r !== 1 || c !== 0);
      assert.equal(current.ownerCellKey, owner.cellKey);
      assert.deepEqual(current.borders, borders[r][c]);
    }
    const merged = d.ast();
    assert.throws(() => d.apply({ ...merge, startCellId: cell(2, 1).cellKey, endCellId: cell(3, 2).cellKey }), /overlap/u);
    assert.equal(d.ast(), merged);
    d.apply({ kind: 'presentation.splitTableCell', ...table, cellId: owner.cellKey });
    for (const [r,c] of [[1,0],[1,1],[2,0],[2,1]]) {
      assert.equal(cell(r, c).covered, false);
      assert.deepEqual(cell(r,c).borders, borders[r][c]);
    }
    d.undo(); d.undo();
    const unmerged = d.ast();
    assert.throws(() => d.apply({ ...paste, startCellId: cell(4, 0).cellKey }));
    assert.equal(d.ast(), unmerged);
    d.apply({ ...paste, startCellId: cell(1, 0).cellKey });
    const matrix = shape(d, '5').rows.slice(1,3).map(r => r.cells.slice(0,3).map(c => c.text));
    assert.deepEqual(matrix, values);
    d.undo();
    assert.deepEqual(grid(shape(d, '5')), before);
    d.redo();
  });
  assert.deepEqual(grid(shape(reopen(d), '5')), grid(shape(d, '5')));
});

test('K141 | replay keeps keys allocated by insert and subdivision, corrupt journals cannot publish', () => {
  const d = doc('07'), recovery = doc('07'), table = { slideId: '256', shapeId: '5' };
  const cell = (d, cellId) => read(d, { scope: 'table', ...table, cellId }).pptx.cell;
  const batch = { kind: 'document.batch', commands: [
    { kind: 'presentation.insertTableRow', ...table, referenceRowId: '5:row:0', position: 'before' },
    { kind: 'presentation.insertTableColumn', ...table, referenceColumnId: '5:column:0', position: 'before' },
    { kind: 'presentation.splitTableCell', ...table, cellId: '5:cell:0:0', rows: 2, columns: 2 },
  ] };
  withoutArchives(() => {
    const record = JSON.parse(JSON.stringify(d.apply(batch).replayCommand));
    const keys = ['5:cell:0:0','5:cell:1:1'].map(id => cell(d, id).cellKey);
    assert.equal(record.trackIds.length, 4);
    const original = recovery.ast();
    for (const trackIds of [[], [-1], [0xffffffff], [...record.trackIds, 1], [1, 2, 2, 3], '42']) {
      assert.throws(() => recovery.replay({ ...record, trackIds }), /track identity/);
      assert.equal(recovery.ast(), original);
      assert.equal(recovery.undo(), false);
    }
    recovery.replay(record);
    for (const [index, key] of keys.entries()) {
      assert.deepEqual(cell(recovery, key), cell(d, key));
      const edit = { kind: 'presentation.setTableCellText', ...table, cellId: key, paragraphs: [{ runs: [{ text: 'replay-' + index }] }] };
      const result = d.apply(edit);
      recovery.replay(result.replayCommand ?? edit);
      assert.equal(cell(recovery, key).text, 'replay-' + index);
    }
    assert.deepEqual(grid(shape(recovery,'5')), grid(shape(d,'5')));
  });
});

test('K022 | page, thread and reply selectors see one new reply value without updating another page or its text', () => {
  const d = doc('52');
  const page = { scope: 'comments', page: 2, detail: true };
  const before = read(d, page).pptx.comments;
  const other = read(d, { ...page, page: 1 }).pptx.comments;
  const root = before.items[0], reply = root.replies.items[0];
  const body = d.ast().presentation.slides[1].elements;
  const message = '仅此回复改变 🔍';
  const check = s => {
    const current = read(s, page).pptx.comments.items[0];
    const thread = read(s, { ...page, commentId: root.nodeId }).pptx;
    assert.equal(thread.comment.text, root.text);
    assert.equal(current.replies.items[0].text, message);
    assert.equal(thread.replies.items[0].text, message);
    for (const commentId of [reply.nodeId, reply.commentId]) {
      const value = read(s, { scope: 'comments', slideId: '257', commentId }).pptx.comment;
      assert.equal(value.text, message);
      assert.equal(value.parentCommentId, root.commentId);
      assert.equal(value.authorId, reply.authorId);
      assert.equal(value.parentNodeId, root.nodeId);
      assert.throws(() => read(s, { ...page, page: 1, commentId }));
    }
    assert.deepEqual(read(s, { ...page, page: 1 }).pptx.comments, other);
    assert.deepEqual(s.ast().presentation.slides[1].elements.map(e => e.text), body.map(e => e.text));
    assert.equal(read(s, { ...page, detail: false }).pptx.comments.items[0].replies, undefined);
  };
  withoutArchives(() => {
    d.apply({ kind: 'presentation.updateModernComment', slideId: '257', commentId: root.commentId, replyId: reply.commentId, text: message });
    check(d);
    d.undo();
    assert.deepEqual(read(d, page).pptx.comments, before);
    d.redo();
  });
  check(reopen(d));
});

test('K023 | unsaved theme fonts, resolved title layout references and independent handout master settings', () => {
  const d = doc('17'), paper = doc('42');
  const title = read(d, { scope: 'shape', page: 1, shapeId: '2' }).pptx;
  const masterPartPath = title.slide.master.partPath, layoutPartPath = title.slide.layout.partPath;
  const master = { scope: 'master', masterPartPath, detail: true };
  const handout = { scope: 'auxiliary-master', masterPartPath: read(paper, { scope: 'auxiliary-master' }).pptx.masters.items.find(m => m.kind === 'handout').masterPartPath };
  const notes = d => read(d, { scope: 'auxiliary-master' }).pptx.masters.items.find(m => m.kind === 'notes');
  const before = notes(paper);
  function check(d, paper) {
    const design = read(d, master).pptx, layout = read(d, { ...master, layoutPartPath }).pptx;
    assert.equal(design.master.theme.fonts.majorLatin, 'Aptos Display');
    assert.equal(layout.layout.masterPartPath, masterPartPath);
    assert.ok(layout.shapes.items.some(s => s.placeholder?.type === 'title'));
    for (const source of [design, layout]) assert.ok(source.referencedBy.items.some(s => s.slideId === title.slide.slideId && s.page === 1 && s.layoutPartPath === layoutPartPath));
    const changed = read(d, { scope: 'shape', page: 1, shapeId: '2' }).pptx;
    assert.equal(changed.slide.theme.fonts.majorLatin, 'Aptos Display');
    assert.equal(changed.slide.layout.partPath, layoutPartPath);
    assert.equal(read(paper, handout).pptx.master.printLayout.count, 4);
    assert.deepEqual(notes(paper), before);
  }
  withoutArchives(() => {
    d.apply({ kind: 'presentation.setSlideMasterFonts', masterPartPath, fonts: { majorLatin: 'Aptos Display' } });
    paper.apply({ kind: 'presentation.setHandoutLayout', masterPartPath: handout.masterPartPath, count: 4 });
    check(d, paper);
    d.undo(); paper.undo();
    assert.notEqual(read(d, master).pptx.master.theme.fonts.majorLatin, 'Aptos Display');
    assert.notEqual(read(paper, handout).pptx.master.printLayout?.count, 4);
    d.redo(); paper.redo();
  });
  check(reopen(d), reopen(paper));
});

test('K142 | fixture 28 preserves 2D merges, total widths, rounding and final row/column constraints', () => {
  const table = { shapeId: '6', slideId: '256' };
  const total = xs => xs.reduce((a,b) => a+b, 0);
  for (const axis of ['Row', 'Column']) {
    const rows = axis === 'Row', label = axis.toLowerCase(), tracks = label + 's', field = rows ? 'height' : 'width';
    const trackId = i => '6:' + label + ':' + i;
    const sizes = t => t[tracks].map(member => member[field]);
    const get = d => shape(d, '6');
    const remove = i => ({ ...table, kind: 'presentation.deleteTable' + axis, [label + 'Id']: trackId(i) });
    for (const [at, position] of [[0, 'before'], [4, 'after'], [1, 'after']]) {
      const d = doc('28'), initial = get(d);
      const index = position === 'before' ? at : at + 1;
      withoutArchives(() => {
        d.apply({ ...table, kind: 'presentation.insertTable' + axis, ['reference' + axis + 'Id']: trackId(at), position });
        const t = get(d);
        assert.equal(t[tracks].length, 6);
        assert.ok(t.rows.every(r => r.cells.length === t.columns.length));
        const row = rows && index === 0 ? 2 : 1, column = !rows && index === 0 ? 2 : 1;
        const owner = t.rows[row].cells[column];
        assert.equal(owner.text, initial.rows[1].cells[1].text);
        assert.equal(owner[rows ? 'rowSpan' : 'columnSpan'], index === 2 ? 3 : 2);
        assert.equal(total(sizes(t)), total(sizes(initial)) + (rows ? initial.rows[at].height : 0));
        const sum = total(sizes(t).slice(0,4));
        d.apply({ ...table, kind: 'presentation.distributeTable' + axis + 's', startId: trackId(3), endId: trackId(0) });
        assert.deepEqual(sizes(get(d)).slice(0,4), Array.from({length:4}, (_, i) => Math.floor(sum/4) + Number(i < sum%4)));
        assert.equal(total(sizes(get(d))), total(sizes(t)));
        d.undo();
      });
      const expanded = reopen(d);
      assert.deepEqual(grid(get(expanded)), grid(get(d)));
      assert.deepEqual(sizes(get(expanded)), sizes(get(d)));
      withoutArchives(() => {
        d.apply(remove(index));
        assert.deepEqual(grid(get(d)), grid(initial));
        assert.equal(total(sizes(get(d))), total(sizes(initial)));
      });
      assert.deepEqual(grid(get(reopen(d))), grid(initial));
    }
    const last = doc('28'), snapshot = last.ast();
    assert.throws(() => last.apply({ ...remove(0), slideId: '258' }), /retain at least one/);
    assert.equal(last.ast(), snapshot);
  }
});

async function withCoreService(run) {
  const { RunningTree } = await from('tree', 'startup.js');
  const area = mkdtempSync(join(tmpdir(), 'mokrew-pptx-verification-'));
  const home = process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(area, 'home');
  const engine = new RunningTree(join(area, 'state'));
  try {
    const { id: workspace } = await engine.dispatch('workspace.add', { path: area });
    const files = engine.tree.startById('mokrew.documents');
    const provider = engine.tree.startById('mokrew.document.pptx');
    const openCopy = async (name, fixture = '07') => {
      const path = join(area, name + '.pptx');
      writeFileSync(path, bytes(fixture));
      const { id } = await engine.dispatch('document.open', { workspace, path });
      const call = (action, input = {}) => engine.dispatch('document.' + action, { id, ...input });
      const tool = async (name, args) => {
        let reply = await engine.dispatch('tool.invoke', { workspace, name, input: { id, ...args } });
        if (reply.detailResource) reply = JSON.parse(engine.resources.bytes(reply.detailResource).toString());
        if (!reply.ok) throw new Error(reply.text);
        return JSON.parse(reply.text);
      };
      await call('mode', { edit: true });
      const d = provider.get(id).native;
      const status = () => call('status');
      const edit = async command => call('command', { revision: (await status()).revision, command });
      return { path, id, d, call, tool, edit, status };
    };
    await run({ area, openCopy, files, engine, workspace });
  } finally {
    guard = false;
    await engine.close();
    if (home === undefined) delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR = home;
    rmSync(area, { recursive: true, force: true });
  }
}

test('K037 | readers at each cancellation boundary cannot observe a partial batch or a failed candidate', () => {
  const d = doc('07'), current = d.ast();
  const batch = { kind: 'document.batch', commands: [
    replace(original, 'Atomic title'),
    { kind: 'presentation.setTableCellText', ...tableTarget, paragraphs: [{ runs: [{ text: 'Atomic cell' }] }] },
  ] };
  const inspect = () => [read(d, heading).revision, text(d), read(d, { scope: 'table', ...tableTarget }).pptx.cell.text, d.state().canUndo];
  const old = inspect();
  let count = 0;
  const signal = { throwIfAborted() {
    count++;
    assert.equal(d.ast(), current);
    assert.deepEqual(inspect(), old);
  } };
  withoutArchives(() => {
    assert.throws(() => d.apply({ ...batch, commands: [...batch.commands, { ...batch.commands[1], shapeId: 'gone' }] }, { signal }));
    assert.deepEqual(inspect(), old);
    count = 0;
    const result = d.apply(batch, { signal });
    assert.ok(count >= 4);
    assert.deepEqual(inspect(), [result.revision, 'Atomic title', 'Atomic cell', true]);
    assert.equal(result.revision, 1);
    d.undo();
    assert.equal(d.ast(), current);
    assert.equal(d.state().canUndo, false);
  });
});

test('K007/033/206 | identical GUI, Agent and headless edits with detached source, undo, redo and output comparison', () =>
  withCoreService(async ({ openCopy }) => {
    const gui = await openCopy('manual'), agent = await openCopy('tool'), native = doc('07');
    const command = replace(original, 'All three matching');
    const all = [gui.d, agent.d, native];
    const inspect = d => ({
      title: text(d), nodes: read(d, { scope: 'slide', page: 1 }).pptx.shapes.items.map(s => [s.shapeId, s.type, s.text]),
      fields: read(d, heading).pptx.paragraphs, image: renderPage(d, { width: 480 }).metadata.sha256,
      hits: read(d, { scope: 'region', snapshot: read(d, heading).snapshot, page: 1,
        region: { x: 4300000, y: 3000000, width: 20000, height: 20000 } }).pptx.hits,
      history: [d.state().dirty, d.state().canUndo, d.state().canRedo],
    });
    const compare = () => {
      const control = inspect(native);
      for (const d of [gui.d, agent.d]) assert.deepEqual(inspect(d), control);
      return control;
    };
    guard = true;
    await gui.edit(command);
    const result = await agent.tool('document_edit', { command, revision: (await agent.status()).revision });
    const expected = native.apply(command);
    assert.deepEqual(result.receipt.affectedSlideIds, expected.affectedSlideIds);
    for (const d of all) {
      assert.equal(text(d), command.replacement);
      assert.equal(d.state().revision, 1);
      assert.equal(d.lastCompilation(), undefined);
    }
    const after = compare();
    for (const direction of ['undo','redo']) {
      for (const entry of [agent,gui]) await entry.call('command', { direction, revision: (await entry.status()).revision });
      native[direction]();
      assert.equal(compare().title, direction === 'undo' ? original : command.replacement);
    }
    for (const entry of [gui,agent]) {
      rmSync(entry.path);
      const q = await entry.tool('document_read', { pptx: heading });
      assert.equal(q.content.pptx.paragraphs.items[0].text, command.replacement);
      assert.equal(q.document.readSource, 'live');
      const p = entry.d.preview().presentation;
      assert.equal(p.slides[0].elements.find(s => s.id === '2').text, command.replacement);
      assert.deepEqual(inspect(entry.d), after);
    }
    guard = false;
    const prior = unzipSync(bytes('07'));
    for (const d of all) {
      const output = d.serialize({ archiveMode: 'incremental' }), contents = unzipSync(output);
      const changes = Object.keys(contents).filter(k => !prior[k] || !Buffer.from(contents[k]).equals(prior[k]));
      assert.equal(Object.keys(contents).length, Object.keys(prior).length);
      assert.deepEqual(changes, ['ppt/slides/slide1.xml']);
      assert.deepEqual(d.lastCompilation().changedParts, changes);
      const cold = open('again.pptx', output);
      const picture = inspect(cold);
      assert.deepEqual({ ...picture, history: after.history }, after);
    }
  }));

test('K211 | actual writer output truncated or validly repacked with a broken target fails before publication, then retries', () =>
  withCoreService(async ({ openCopy }) => {
    const { d, path, edit, call, status } = await openCopy('damaged');
    const before = readFileSync(path);
    await edit(replace(original, 'Changes survive'));
    const committed = d.ast();
    for (const damage of [
      bytes => bytes.subarray(0, bytes.length - 37),
      bytes => {
        const archive = unzipSync(bytes);
        const part = 'ppt/_rels/presentation.xml.rels';
        const old = Buffer.from(archive[part]).toString();
        const bad = old.replace('slides/slide1.xml', 'slides/missing.xml');
        assert.notEqual(bad, old);
        archive[part] = Buffer.from(bad);
        return zipSync(archive);
      },
    ]) {
      globalThis.__pptxDamageOutput = damage;
      try { await assert.rejects(() => call('save'), /输出归档/u); }
      finally { delete globalThis.__pptxDamageOutput; }
      assert.deepEqual(readFileSync(path), before);
      assert.equal(d.ast(), committed);
      assert.equal(d.lastCompilation(), undefined);
      assert.ok((await status()).dirty);
    }
    await call('save');
    assert.equal(text(open('cold.pptx', readFileSync(path))), 'Changes survive');
    assert.equal((await status()).dirty, false);
    assert.equal(d.ast(), committed);
  }));

// Subprocess exits inside the filesystem adapter. No finally blocks get a chance
// to settle the pending save. A second runtime must decide from the disk hash.
async function exitDuringSave(startup, area, point) {
  const { RunningTree } = await import(startup);
  const { join } = await import('node:path');
  const { writeFileSync } = await import('node:fs');
  const engine = new RunningTree(join(area, 'state'));
  const { id: workspace } = await engine.dispatch('workspace.add', { path: area });
  const path = join(area, 'draft.pptx');
  const { id } = await engine.dispatch('document.open', { workspace, path });
  const call = (action, args = {}) => engine.dispatch('document.' + action, { id, ...args });
  await call('mode', { edit: true });
  const edit = async command => call('command', { revision: (await call('status')).revision, command });
  const target = { slideId: '256', shapeId: '5' };
  await edit({ kind: 'presentation.insertTableRow', ...target, referenceRowId: '5:row:0', position: 'before' });
  const d = engine.tree.startById('mokrew.document.pptx').get(id).native;
  const key = d.preview({ view: 'pptx-agent-ast', selector: { scope: 'table', ...target, cellId: '5:cell:0:0' } }).pptx.cell.cellKey;
  await edit({ kind: 'presentation.setTableCellText', ...target, cellId: key, paragraphs: [{ runs: [{ text: 'One recovered row' }] }] });
  await edit({ kind: 'presentation.replaceText', slideId: '256', search: 'Editable station table', replacement: 'Already undone' });
  await call('command', { revision: (await call('status')).revision, direction: 'undo' });
  writeFileSync(join(area, 'evidence.json'), JSON.stringify({ id, key }));
  const docs = engine.tree.startById('mokrew.documents'), files = docs.files;
  docs.files = { ...files, atomicWrite(target, bytes, mode, before) {
    files.atomicWrite(target, bytes, mode, (...args) => {
      before?.(...args);
      if (point === 'staged') process.exit(71);
    });
    process.exit(72);
  } };
  await call('save');
}
test('K217 | a real process exit either side of the rename recovers the right cursor, native keys and one insert', async () => {
  const { spawnSync } = await import('node:child_process');
  const { RunningTree } = await from('tree','startup.js');
  const startup = pathToFileURL(join(tree, 'node_modules/@mokrew/tree/dist/startup.js')).href;
  const home = process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  for (const point of ['staged', 'published']) {
    const area = mkdtempSync(join(tmpdir(), 'mokrew-pptx-restart-'));
    const path = join(area, 'draft.pptx'), input = bytes('07');
    process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(area, 'home');
    try {
      writeFileSync(path, input);
      const result = spawnSync(process.execPath, ['--input-type=module', '-e',
        'await (' + exitDuringSave.toString() + ')(...process.argv.slice(1))', startup, area, point],
        { encoding: 'utf8', timeout: 60000 });
      assert.equal(result.status, point === 'staged' ? 71 : 72, result.stderr);
      const { id, key } = JSON.parse(readFileSync(join(area, 'evidence.json')));
      assert.equal(readFileSync(path).equals(input), point === 'staged');
      const engine = new RunningTree(join(area, 'state'));
      try {
        const call = action => engine.dispatch('document.' + action, { id });
        const status = await call('status');
        assert.equal(status.dirty, point === 'staged');
        await call('preview');
        const current = engine.tree.startById('mokrew.document.pptx').get(id).native;
        const check = d => {
          assert.equal(shape(d,'5').rows.length, 6);
          assert.equal(read(d, {scope:'table',...tableTarget,cellId:key}).pptx.cell.text, 'One recovered row');
          assert.equal(text(d), original);
        };
        check(current);
        if (status.dirty) await call('save');
        assert.equal((await call('status')).dirty, false);
        check(open('persisted.pptx', readFileSync(path)));
      } finally { await engine.close(); }
    } finally {
      if (home === undefined) delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
      else process.env.MOKREW_DEFAULT_WORKSPACE_DIR = home;
      rmSync(area, { recursive: true, force: true });
    }
  }
});

test('K215/216 | disk full after partial staging, failed rename, lost publication acknowledgement, backup and saved cursor', () =>
  withCoreService(async ({ files, area, openCopy }) => {
    const fs = (await import('node:fs')).default;
    const { syncBuiltinESMExports } = await import('node:module');
    const { path, call, d, edit, status } = await openCopy('atomic');
    const saved = 'Saved at first cursor', next = 'Draft after save';
    const originalBytes = readFileSync(path);
    await edit(replace(original,saved));
    const io = files.files;
    async function injectFailure(stage) {
      let reached = false;
      const fail = () => {
        reached = true;
        throw Object.assign(new Error('test ' + stage), { code: 'ENOSPC' });
      };
      files.files = { ...io, atomicWrite(file, payload, mode, verify) {
        if (fs.realpathSync(file) !== fs.realpathSync(path)) return io.atomicWrite(file, payload, mode, verify);
        if (stage === 'before') fail();
        const write = fs.writeFileSync;
        try {
          if (stage === 'partial') {
            fs.writeFileSync = (fd, data, ...args) => {
              if (typeof fd !== 'number' || data !== payload) return write(fd, data, ...args);
              write(fd, data.subarray(0, 63));
              fail();
            };
            syncBuiltinESMExports();
          }
          io.atomicWrite(file, payload, mode, (...args) => {
            verify(...args);
            if (stage === 'pre-rename') fail();
          });
          if (stage === 'after') fail();
        } finally { fs.writeFileSync = write; syncBuiltinESMExports(); }
      } };
      try {
        if (stage === 'after') {
          const result = await call('save');
          assert.equal(result.dirty, false);
        } else await assert.rejects(() => call('save'), { code: 'ENOSPC' }, stage);
        assert.ok(reached);
      } finally { files.files = io; }
      assert.deepEqual(readdirSync(area).filter(f => f.endsWith('.tmp')), []);
    }
    for (const stage of ['before', 'partial', 'pre-rename']) {
      await injectFailure(stage);
      assert.deepEqual(readFileSync(path), originalBytes);
      assert.equal(text(d), saved);
      assert.equal((await status()).dirty, true);
      assert.equal(d.state().dirty, true);
    }
    await injectFailure('after');
    assert.equal(text(open(path, readFileSync(path))), saved);
    assert.equal((await status()).dirty, false);
    assert.equal(d.state().dirty, false);
    await edit(replace(saved,next));
    const report = (await call('preview', { view: 'pptx-file-versions' })).content;
    const backup = join(area, 'previous.pptx');
    const prior = await status();
    await call('save', { copy: 'pptx-backup', revision: report.revision, version: report.backup.version, path: backup });
    assert.deepEqual(readFileSync(backup), originalBytes);
    assert.equal((await status()).path, prior.path);
    assert.equal((await status()).dirty, true);
    assert.equal(d.state().dirty, true);
    assert.equal(text(d), next);
    await call('save');
    assert.equal((await status()).dirty, false);
    assert.equal(text(open(path, readFileSync(path))), next);
    await edit(replace(next, 'Unsaved again'));
    await call('command', { direction:'undo', revision: (await status()).revision });
    assert.equal((await status()).dirty, false);
    assert.equal(d.state().dirty, false);
    assert.equal(d.state().canRedo, true);
    assert.equal(text(d), next);
    await call('command', { direction:'redo', revision: (await status()).revision });
    assert.equal((await status()).dirty, true);
    assert.equal(text(d), 'Unsaved again');
  }));

test('K012 | new, recovered and imported titles use one Editor and a single undo cursor', async () => {
  const { createInitialPptxAst } = await runtime('ast/initial.js');
  const { compileInitialPptx } = await runtime('compiler/initial.js');
  const newDeck = () => open('created.pptx', compileInitialPptx(createInitialPptxAst(1)));
  const fresh = newDeck(), restored = newDeck(), imported = newDeck();
  const insert = { kind: 'presentation.addTextShape', slideId:'256', text: original,
    bounds: {x:762000,y:457200,width:10668000,height:1066800} };
  const initial = fresh.apply(insert);
  restored.replay(JSON.parse(JSON.stringify(initial.replayCommand ?? insert)));
  imported.apply({ kind: 'presentation.importSlides', dataBase64: bytes('07').toString('base64'),
    slideNumbers: [1], position:0, theme:'source' });
  for (const d of [fresh, restored, imported]) {
    const slide = d.ast().presentation.slides[0];
    const title = slide.elements.find(s => s.text === original);
    const selector = { scope:'text', slideId:slide.id, shapeId:title.id };
    const value = d => read(d, selector).pptx.paragraphs.items[0].text;
    const command = { ...replace(original,'Created, recovered or imported'), slideId:slide.id };
    const current = d.ast(), revision = d.state().revision;
    withoutArchives(() => {
      assert.throws(() => d.apply(command,{ baseRevision: revision - 1 }), /stale/);
      assert.equal(d.ast(), current);
      d.apply(command, { baseRevision:revision });
      assert.equal(value(d), command.replacement);
      d.undo();
      assert.equal(d.ast(), current);
      assert.equal(value(d), original);
      d.redo();
      assert.equal(value(d), command.replacement);
    });
    assert.equal(value(reopen(d)), command.replacement);
  }
});

test('K073 | move page 3 to the beginning, synchronize page numbers, search, thumbnails and undo', () => {
  const d = doc('07');
  const old = read(d, { scope:'slides' }).pptx.slides.items;
  const hashes = new Map(old.map(s => [s.slideId,renderPage(d,{ page:s.page,width:256 }).metadata.sha256]));
  const check = (d, ids) => {
    const pages = read(d,{scope:'slides',detail:true}).pptx;
    assert.deepEqual(pages.slides.items.map(p=>p.slideId), ids);
    assert.deepEqual(pages.showOrder.items.map(p=>p.slideId), ids);
    assert.deepEqual(d.preview().presentation.slides.map(p=>p.id), ids);
    for (const [index,id] of ids.entries()) {
      const page = index + 1;
      assert.equal(pages.slides.items[index].page, page);
      assert.equal(renderPage(d,{ page,width:256 }).metadata.sha256, hashes.get(id));
      const title = shape(d,'2',index).text;
      const result = read(d,{scope:'search',query:title}).pptx.matches.items;
      assert.ok(result.some(r => r.slideId === id && r.page === page && r.shape === '2'));
    }
  };
  const expected = ['258','256','257'];
  withoutArchives(() => {
    d.apply({kind:'presentation.moveSlide',slideId:'258',position:0});
    check(d,expected);
    d.undo();
    check(d,['256','257','258']);
    d.redo();
  });
  check(reopen(d),expected);
});

test('K076 | section and page moves retain the show roster, deleting the selected show resets selection', () => {
  const d = doc('15');
  const show = d.ast().presentation.customShows[0];
  const order = d => read(d,{scope:'slides',detail:true}).pptx;
  const check = d => {
    const details = order(d);
    assert.deepEqual(details.showOrder.items.map(s=>s.slideId), show.slideIds);
    assert.deepEqual(details.showOrder.items.map(s=>s.page), [4,1,5]);
    assert.deepEqual(details.sections.items.map(s=>s.name), ['Review','Intake','Calibration']);
    assert.deepEqual(d.ast().presentation.sections.map(s=>s.slideIds), [['260','261'],['257','256'],['258','259']]);
  };
  withoutArchives(() => {
    d.apply({kind:'presentation.setShowProperties', selection:{kind:'customShow',id:show.id}});
    d.apply({kind:'presentation.moveSection',sectionId:d.ast().presentation.sections[2].id,position:0});
    d.apply({kind:'presentation.moveSlide',slideId:'257',position:2});
    check(d);
  });
  check(reopen(d));
  const all = d => {
    assert.equal(order(d).customShows.total,0);
    assert.deepEqual(order(d).showProperties.selection, {kind:'all'});
    assert.deepEqual(order(d).showOrder.items.map(s => s.slideId), ['260','261','257','256','258']);
  };
  withoutArchives(() => {
    d.apply({kind:'presentation.deleteCustomShow', customShowId:show.id});
    all(d);
    d.undo();
    check(d);
    d.redo();
  });
  all(reopen(d));
});

test('K177 | hiding slides, explicit custom lists and disabling timing preserve stored transitions in fixture 09', () => {
  const d = doc('09');
  const order = d => read(d, { scope:'slides',detail:true }).pptx;
  const original = order(d);
  const set = {kind:'presentation.setShowProperties'};
  assert.deepEqual(original.showOrder.items.map(s=>s.page),[2,4]);
  const ids = ['260','256','259','256'];
  const check = d => {
    const {showOrder, showProperties} = order(d);
    assert.deepEqual(showOrder.items.map(s=>s.slideId),ids);
    assert.deepEqual(showOrder.items.map(s=>s.hidden), [false,true,false,true]);
    assert.equal(showProperties.useTimings,false);
    assert.equal(showProperties.loop,true);
    assert.equal(showProperties.showAnimation,false);
    assert.equal(showProperties.showNarration,true);
    assert.equal(showOrder.items[0].advanceAfterMs,undefined);
    assert.equal(d.ast().presentation.slides[4].transition.advanceAfterMs,2350);
  };
  withoutArchives(() => {
    const before=d.ast();
    for(const bad of [{selection:{kind:'customShow',id:'missing'}}, {selection:{kind:'range', start:0,end:3}},
      {selection:{kind:'range',start:2,end:6}}, {useTimings:0}, {penColor:'teal'}, {restartMilliseconds:-1}]) {
      assert.throws(()=>d.apply({...set,...bad}));
      assert.equal(d.ast(),before);
    }
    d.apply({kind:'presentation.setSlideTransition',slideId:'260',transition:{type:'wipe',direction:'d',speed:'slow',advanceOnClick:true,advanceAfterMs:2350}});
    d.apply({kind:'presentation.addCustomShow',name:'Read back',slideIds:ids});
    const id=d.ast().presentation.customShows.at(-1).id;
    d.apply({kind:'presentation.setSlideHidden',slideId:'256',hidden:true});
    d.apply({...set,selection:{kind:'customShow',id},useTimings:true,showAnimation:false});
    assert.equal(order(d).showOrder.items[0].advanceAfterMs,2350);
    d.apply({...set,useTimings:false});
    check(d);
    d.undo();
    assert.equal(order(d).showOrder.items[0].advanceAfterMs,2350);
    d.redo();
  });
  check(reopen(d));
});

test('K032/235 | refuse injected stale disk, other-session, unpinned and wrong-scope results before returning to the Agent', () =>
  withCoreService(async ({ engine, openCopy }) => {
    const { d, path, edit, tool } = await openCopy('live');
    const diskReply = read(open(path, readFileSync(path)), heading);
    const wrong = doc('07');
    wrong.apply(replace(original,'A different document'));
    await edit(replace(original,'Draft belongs to this session'));
    const expected = read(d, heading);
    const provider = engine.tree.startById('mokrew.document.pptx');
    const driver = provider.driver;
    guard = true;
    try {
      for (const result of [diskReply, read(wrong, heading), { ...expected, snapshot: undefined }, read(d, {scope:'overview'})]) {
        provider.driver = { ...driver, projection: (live, req, signal) =>
          req.view === 'pptx-agent-ast' ? result : driver.projection(live, req, signal) };
        await assert.rejects(() => tool('document_read', {pptx:heading}), /快照或范围/u);
      }
    } finally { provider.driver = driver; }
    const actual = await tool('document_read', {pptx:heading});
    assert.equal(actual.content.pptx.paragraphs.items[0].text, 'Draft belongs to this session');
    assert.equal(actual.content.snapshot,expected.snapshot);
    assert.equal(d.lastCompilation(),undefined);
  }));

test('K098/145 | XM and XC preserve native fields, links and formulas on both sides of a run edit', () => {
  for (const [file,cell] of [['adjacent-inline-equation', false], ['protected-inline-table-cell', true]]) {
    const input = readFileSync(join(fixtures,'pptx-mokrew-113-' + file + '.pptx'));
    const d = open('inline.pptx',input);
    const target = {slideId:'256',shapeId:'2',...(cell ? {cellId:'2:cell:0:0'} : {})};
    const body = d => cell ? shape(d,'2').rows[0].cells[0] : shape(d,'2');
    const items = d => body(d).textBody.paragraphs[0].runs;
    const before = body(d), runs = items(d), formula = runs.findIndex(r=>r.math);
    assert.ok(formula>0 && formula<runs.length-1);
    const selected = [formula-1,formula+1];
    const command = {kind:cell?'presentation.setTableCellCharacters':'presentation.setShapeTextCharacters', ...target,
      replacements: selected.map(i=>({paragraphIndex:0,runIndex:i>formula?i-1:i,expected:runs[i].text,text:'修' + runs[i].text}))};
    const whole = {kind:cell?'presentation.setTableCellText':'presentation.setShapeText',...target,
      paragraphs:[{runs:[{text:'would flatten structured content'}]}]};
    const check = d => {
      for (const [i,run] of items(d).entries()) {
        if (selected.includes(i)) assert.equal(run.text, '修' + runs[i].text);
        else assert.deepEqual(run,runs[i]);
      }
      assert.deepEqual(body(d).fill,before.fill);
      assert.deepEqual(body(d).borders,before.borders);
      const value = items(d).map(r=>r.text).join('');
      assert.equal(read(d,{scope:'text',...target}).pptx.paragraphs.items[0].text,value);
      if (cell) assert.equal(read(d,{scope:'table',...target}).pptx.cell.text,value);
      return renderPage(d,{page:1,width:800}).metadata.sha256;
    };
    let picture;
    withoutArchives(()=>{
      assert.throws(()=>d.apply(whole), /equation/);
      assert.equal(body(d),before);
      d.apply(command);
      picture = check(d);
      d.undo(); assert.equal(body(d),before);
      d.redo();
    });
    const xml = input => Buffer.from(unzipSync(input)['ppt/slides/slide1.xml']).toString();
    const math = input => xml(input).match(/<m:oMath\b[^>]*>[\s\S]*?<\/m:oMath>/gu);
    const output = d.serialize();
    assert.ok(math(input)?.length);
    assert.deepEqual(math(output),math(input));
    assert.equal(check(open('restored.pptx',output)),picture);
  }
});

test('K132 | resource selector returns distinct SVG original and PNG fallback unchanged after a frame edit', () => {
  const d=doc('25'), source=unzipSync(bytes('25'));
  const target={page:1,shapeId:'5'};
  const readSources=d=>{
    const {snapshot,pptx}=read(d,{scope:'shape',...target});
    const {vector,embedded,fallbackResourceId}=pptx.shape.pictureSources;
    assert.equal(fallbackResourceId,embedded.resourceId);
    assert.deepEqual([vector.mimeType,embedded.mimeType],['image/svg+xml','image/png']);
    assert.notEqual(vector.resourceId,embedded.resourceId);
    for(const item of [vector,embedded]){
      const resource=d.preview({view:'pptx-agent-resource',resource:item.resourceId,selector:{snapshot}});
      assert.equal(resource.snapshot,snapshot);
      assert.equal(resource.mimeType,item.mimeType);
      assert.deepEqual(resource.bytes,Buffer.from(source[item.resourceId]));
    }
    return [vector,embedded];
  };
  const prior=readSources(d);
  withoutArchives(()=>{
    const bounds=shape(d,'5').bounds;
    d.apply({kind:'presentation.setShapeTransform',slideId:'256',shapeId:'5',bounds:{...bounds,x:bounds.x+500}});
    assert.deepEqual(readSources(d),prior);
  });
  assert.deepEqual(readSources(reopen(d)),prior);
});

test('K222 | bounded ZIP inputs accept the exact count and size limits, refuse excesses and leave the next session healthy', async () => {
  const {readOoxmlArchive}=await from('document','opc/opc/package.js');
  const input=bytes('07'), before=Buffer.from(input), base=readOoxmlArchive(input);
  const total=[...base.values()].reduce((n,part)=>n+part.length,0);
  const largest=Math.max(...[...base.values()].map(part=>part.length));
  for(const [key,limit] of Object.entries({maxEntries:base.size,maxCompressedBytes:input.length,
    maxPartUncompressedBytes:largest,maxTotalUncompressedBytes:total})){
    assert.equal(readOoxmlArchive(input,{[key]:limit+1}).size,base.size);
    assert.equal(readOoxmlArchive(input,{[key]:limit}).size,base.size);
    assert.throws(()=>readOoxmlArchive(input,{[key]:limit-1}),/limit/);
    assert.deepEqual(input,before);
  }
  const excessive=zipSync(Object.fromEntries(Array.from({length:20001},(_,i)=>['a/'+i+'.xml',new Uint8Array()])),{level:0});
  assert.throws(()=>open('excess.pptx',excessive),e=>e.diagnostic?.code==='invalid-archive' && /count limit/.test(e.message) && e.diagnostic.location.byteEnd === excessive.length);
  assert.equal(text(open('ordinary.pptx',input)),original);
});

test('K034/263 | final, signed, locked and ancestor-locked targets refuse edits through all three adapters', () =>
  withCoreService(async ({openCopy}) => {
    const target={slideId:'256',shapeId:'5'};
    const crop={kind:'presentation.setImageCrop',...target,crop:{left:7,right:4,top:0,bottom:2}};
    for(const [name,fixture,lock,reason] of [
      ['signed','39',null,'signed'], ['final','25',markFinal,'marked-final'],
      ['locked','25',{kind:'presentation.setShapeLocks',...target,locks:{noSelect:true}},'noSelect'],
    ]){
      const {d,edit,status,tool,path}=await openCopy(name,fixture);
      if(lock)await edit(lock);
      const state=await status(), before=d.ast(), version=d.state();
      const inspect=()=>read(d,{scope:'capabilities',...target}).pptx.capabilities;
      assert.equal(inspect().reason,reason);
      assert.ok(inspect().operations.every(op=>op.status==='blocked'));
      if(reason==='noSelect')assert.equal(inspect().next,'inspect-locks');
      assert.throws(()=>d.preflight(crop));
      assert.throws(()=>d.apply(crop));
      await assert.rejects(()=>edit(crop));
      await assert.rejects(()=>tool('document_edit',{revision:state.revision,command:crop}));
      assert.equal(d.ast(),before);
      assert.deepEqual(d.state(),version);
      assert.equal((await status()).revision,state.revision);
      assert.deepEqual(readFileSync(path),bytes(fixture));
      if(reason==='noSelect'){
        assert.throws(()=>d.apply({...lock,locks:{noSelect:'false'}}),/Invalid PPTX lock/);
        const unlock={...lock,locks:{noSelect:false}};
        assert.throws(()=>d.apply({kind:'document.batch',commands:[unlock,lock,crop]}),/noSelect/);
        assert.equal(d.ast(),before);
        await edit({kind:'document.batch',commands:[unlock,crop]});
        assert.equal(shape(reopen(d),'5').crop.left,7);
      }
    }
    const d=doc('85'), group={slideId:'258',shapeId:'79'}, leaf={slideId:'258',shapeId:'71'};
    const command={kind:'presentation.setShapeName',...leaf,name:'Must remain locked'};
    withoutArchives(()=>{
      d.apply({kind:'presentation.setShapeLocks',...group,locks:{noSelect:true}});
      const sealed=d.ast();
      assert.equal(read(d,{scope:'capabilities',...leaf}).pptx.capabilities.reason,'noSelect');
      assert.throws(()=>d.apply(command),/noSelect/);
      assert.equal(d.ast(),sealed);
      d.undo();
      assert.equal(d.preflight(command).changed,true);
    });
  }));

test('K171/263 | distinguish opaque OLE, 3D fallback, external timing metadata and a directly editable title', () => {
  const linked=doc('59'), models=doc('81'), embedded=doc('51'), regular=doc('07');
  const cap=(d,shapeId)=>read(d,{scope:'capabilities',slideId:'256',shapeId}).pptx.capabilities;
  const trim={kind:'presentation.setMediaTrim',slideId:'256',shapeId:'6',trim:{startMs:5,endMs:1000}};
  withoutArchives(()=>{
    const native=cap(regular,'2'), fallback=cap(models,'87'), opaque=cap(embedded,'5'), workbook=cap(embedded,'4'), media=cap(linked,'6');
    assert.equal(native.operations.find(op=>op.command==='presentation.setShapeText').status,'candidate');
    assert.equal(fallback.preview,'fallback-picture');
    assert.equal(fallback.model.geometry,'preserve-only');
    assert.equal(fallback.model.imageEdits,'fallback-only');
    assert.equal(fallback.model.drawingId,'77');
    assert.equal(fallback.next,'inspect-model3d');
    assert.equal(opaque.editing,'preserve-only');
    assert.equal(opaque.next,'preserve-original');
    assert.equal(opaque.operations.length,0);
    assert.equal(workbook.editing,'partial');
    assert.equal(workbook.preview,'fallback-picture');
    assert.equal(workbook.next,'inspect-workbook-cells');
    assert.deepEqual(workbook.operations.map(op=>op.command),['presentation.setEmbeddedWorkbookCells']);
    for(const [target,capability] of [['4',workbook],['5',opaque]]) {
      assert.equal(capability.placement.command,'presentation.setShapeTransform');
      assert.equal(capability.placement.status,'candidate');
      const frame=shape(embedded,target);
      const next={...frame.bounds,x:frame.bounds.x+12000};
      embedded.apply({kind:capability.placement.command,slideId:'256',shapeId:target,bounds:next});
      assert.deepEqual(shape(embedded,target).bounds,next);
      assert.deepEqual(shape(embedded,target).embeddedObject,frame.embeddedObject);
      embedded.undo();
      assert.deepEqual(shape(embedded,target).bounds,frame.bounds);
    }
    const before=embedded.ast();
    assert.throws(()=>embedded.apply({kind:'presentation.setShapeText',slideId:'256',shapeId:'4',paragraphs:[{runs:[{text:'Invalid'}]}]}));
    assert.equal(embedded.ast(),before);
    assert.equal(media.preview,'external-dependency');
    assert.equal(media.external.fetched,false);
    assert.equal(media.external.trim,'metadata-only');
    assert.equal(media.next,'check-local-source');
    assert.equal(media.operations.find(op=>op.command===trim.kind).status,'candidate');
    linked.apply(trim);
    assert.deepEqual(shape(linked,'6').mediaTrim,trim.trim);
  });
  const restored=reopen(linked);
  assert.deepEqual(shape(restored,'6').mediaTrim,trim.trim);
  assert.equal(shape(restored,'6').externalSource,shape(linked,'6').externalSource);
  assert.deepEqual(embedded.serialize(),bytes('51'));
});

test('K069/213 | the real service preserves encrypted files across cancellation, invalid credentials and failed saves', () =>
  withCoreService(async ({area,engine,workspace,files})=>{
    const {createPptxDocumentSessionWithPassword}=await runtime('session.js');
    const {inspectOfficeCompoundContainer}=await from('document','opc/ooxml/encryption.js');
    const password='Fictitious-Dispatch-39';
    for(const mode of ['standard','agile']){
      const name='comparison-39-'+mode+'-dispatch-vault.pptx';
      const input=readFileSync(join(fixtures,name)),path=join(area,name);
      writeFileSync(path,input);
      const initial=readdirSync(area).sort();
      assert.equal(inspectOfficeCompoundContainer(input).method,mode);
      const load=(password,signal)=>engine.dispatch('document.open',{workspace,path,password},signal);
      await assert.rejects(()=>load('invalid'),{code:'office-password-required'});
      await assert.rejects(()=>load(password,AbortSignal.abort()),{name:'AbortError'});
      assert.deepEqual(readdirSync(area).sort(),initial);
      assert.deepEqual(readFileSync(path),input);
      const {id}=await load(password);
      const call=(name,fields={})=>engine.dispatch('document.'+name,{id,workspace,...fields});
      const d=engine.tree.startById('mokrew.document.pptx').get(id).native;
      const next='Encrypted draft '+mode;
      const {revision}=await call('mode',{edit:true});
      await call('command',{revision,command:{kind:'presentation.setShapeName',slideId:'256',shapeId:'2',name:next}});
      assert.throws(()=>d.serialize(),/encrypted/);
      assert.ok(!JSON.stringify(await call('status')).includes(password));
      const io=files.files;
      let inspected=false;
      files.files={...io,atomicWrite(_file,data){
        assert.equal(inspectOfficeCompoundContainer(data).method,'agile');
        assert.equal(data.includes(Buffer.from(next)),false);
        inspected=true;
        throw new Error('controlled write failure');
      }};
      try{ await assert.rejects(()=>call('save'),/controlled write failure/); }
      finally{ files.files=io; }
      assert.ok(inspected);
      assert.deepEqual(readFileSync(path),input);
      assert.deepEqual(readdirSync(area).sort(),initial);
      assert.equal((await call('status')).dirty,true);
      await call('save');
      const output=readFileSync(path);
      assert.equal(inspectOfficeCompoundContainer(output).method,'agile');
      assert.deepEqual(readdirSync(area).sort(),initial);
      const cold=await createPptxDocumentSessionWithPassword(path,output,{password});
      assert.equal(shape(cold,'2').name,next);
      cold.close();
    }
  }));

test('K123 | fixture 85 group corners, inverse mapping, rotated nested flips and zero extent', async () => {
  const {pageFrame,childDrawingFrame,convertDrawingPoint}=await from('pptx-shared','drawing-frame.js');
  const d=doc('85');
  const close=(a,b)=>assert.ok(Math.hypot(a.x-b.x,a.y-b.y)<0.0001);
  const transform=(p,g)=>{
    const c=g.childBounds,b=g.bounds,radians=g.rotation*Math.PI/180;
    const x=((p.x-c.x)/c.width-0.5)*b.width*(g.flipHorizontal?-1:1);
    const y=((p.y-c.y)/c.height-0.5)*b.height*(g.flipVertical?-1:1);
    return {x:b.x+b.width/2+x*Math.cos(radians)-y*Math.sin(radians),
      y:b.y+b.height/2+x*Math.sin(radians)+y*Math.cos(radians)};
  };
  withoutArchives(()=>{
    const bounds=shape(d,'79',2).bounds;
    d.apply({kind:'presentation.setShapeTransform',slideId:'258',shapeId:'79',
      bounds:{...bounds,x:2600000,y:1800000},rotation:32,flipHorizontal:true});
    const inner=shape(d,'79',2).children[0];
    d.apply({kind:'presentation.setShapeTransform',slideId:'258',shapeId:inner.id,
      bounds:inner.bounds,rotation:15,flipVertical:true});
    const root=shape(d,'79',2), child=root.children[0],leaf=child.children[0];
    const a=childDrawingFrame(pageFrame,root.id,root,root.childBounds);
    const b=childDrawingFrame(a,child.id,child,child.childBounds);
    const project=p=>convertDrawingPoint(p,b,pageFrame);
    const points=[[0,0],[1,0],[1,1],[0,1],[0.5,0.5]].map(([x,y])=>({
      x:leaf.bounds.x+x*leaf.bounds.width,y:leaf.bounds.y+y*leaf.bounds.height}));
    for(const p of points){
      close(project(p),transform(transform(p,child),root));
      close(convertDrawingPoint(project(p),pageFrame,b),p);
    }
    const center=project(points[4]);
    const hits=read(d,{scope:'region',snapshot:read(d,{}).snapshot,page:3,
      region:{x:center.x-1,y:center.y-1,width:2,height:2}}).pptx.hits.items;
    const hit=hits.find(s=>s.shapeId===leaf.id);
    assert.deepEqual(hit.groupPath,['79','78']);
    hit.polygon.forEach((p,i)=>close(p,project(points[i])));
    const zero=childDrawingFrame(a,child.id,{...child,bounds:{...child.bounds,width:0}},child.childBounds);
    assert.equal(convertDrawingPoint(center,pageFrame,zero),undefined);
    assert.equal(convertDrawingPoint(points[4],zero,pageFrame),undefined);
  });
});

test('K178 | fixture 41 typed identity guards, intentional conversion, legacy replay, untouched tags and custom XML', () => {
  const input=bytes('41'), d=open('properties.pptx',input);
  const readMeta=d=>read(d,{scope:'overview',detail:true}).pptx.customProperties.items[0];
  const previous=readMeta(d);
  assert.deepEqual(previous,{name:'HarborNotice',valueType:'lpwstr',propertyId:2});
  const same={kind:'presentation.setCustomProperty',name:previous.name,valueType:'lpwstr',value:'New dispatch time'};
  const different={...same,valueType:'i4',value:52};
  const explicit={...different,expectedPropertyId:previous.propertyId,expectedValueType:previous.valueType};
  const value=d=>d.ast().presentation.package.properties.custom[0];
  const legacy=open('legacy.pptx',input);
  withoutArchives(()=>{
    const before=d.ast();
    for(const invalid of [different,{...different,recovering:true},{...same,createOnly:true},{...same,expectedPropertyId:3},{...explicit,expectedValueType:'i4'}]){
      assert.throws(()=>d.apply(invalid),/同名|身份或类型/u);
      assert.equal(d.ast(),before);
    }
    d.apply(explicit);
    assert.equal(readMeta(d).valueType,'i4');
    assert.equal(value(d).value,52);
    legacy.replay(different);
    assert.deepEqual(value(legacy),value(d));
    assert.throws(()=>d.apply(explicit),/身份或类型/u);
    d.undo();
    assert.equal(d.ast(),before);
    d.apply(same);
    assert.equal(value(d).value,same.value);
    assert.deepEqual(readMeta(d),previous);
  });
  const saved=d.serialize({archiveMode:'incremental'});
  const before=unzipSync(input), after=unzipSync(saved);
  for(const k of ['ppt/tags/tag1.xml','ppt/tags/tag2.xml','customXml/harborPlanning.xml']){
    assert.ok(before[k]);
    assert.deepEqual(before[k],after[k]);
  }
  assert.deepEqual(Object.keys(after).filter(k=>!Buffer.from(after[k]).equals(before[k])),['docProps/custom.xml']);
  assert.deepEqual(value(open('reopened.pptx',saved)),value(d));
  assert.deepEqual(value(reopen(legacy)),value(legacy));
});

test('K194/198 | workbench, slide, thumbnail and page share a revision, stale page response is refused', () =>
  withCoreService(async({openCopy,engine})=>{
    const {d,tool,path,edit}=await openCopy('pinned');
    const old=renderPage(d,{page:1,width:320});
    await edit(replace(original,'Changed while projection was pending'));
    rmSync(path);
    const service=engine.tree.startById('mokrew.document.pptx'), driver=service.driver;
    const pin=read(d,heading).snapshot;
    const after=d.state();
    guard=true;
    try{
      const projection=d.preview();
      assert.equal(projection.snapshot,pin);
      assert.equal(projection.revision,after.revision);
      assert.equal(projection.presentation.slides[0].elements.find(s=>s.id==='2').text,text(d));
      for(const width of [320,1280]){
        const output=renderPage(d,{page:1,width});
        assert.equal(output.metadata.slideId,'256');
        assert.equal(output.snapshot,pin);
        assert.equal(output.revision,after.revision);
        assert.notEqual(output.metadata.sha256,old.metadata.sha256);
      }
      service.driver={...driver,projection:async(live,request,signal)=>{
        const current=await driver.projection(live,request,signal);
        return request.view==='pptx-agent-page'?old:current;
      }};
      await assert.rejects(()=>tool('document_render',{page:1,width:320}),/快照或范围/u);
    }finally{service.driver=driver;}
    const rendered=await tool('document_render',{page:1,width:320});
    assert.equal(rendered.snapshot,pin);
    assert.equal(rendered.sha256,renderPage(d,{page:1,width:320}).metadata.sha256);
    assert.deepEqual(d.state(),after);
    assert.equal(d.lastCompilation(),undefined);
  }));

const inheritedTitleArchive = () => unzipSync(readFileSync(join(fixtures,
  'regressions/slide-layouts/pptx-75-inherited-title-layout-switch.pptx')));
const titleEdit = style => ({ kind: 'presentation.formatTextRange', slideId: '256', shapeId: '2', style });
const titleDetails = d => read(d, { ...heading, detail: true }).pptx.paragraphs.items[0].runs.items[0];
test('K009/086 | only direct size is written, even when it equals the inherited size, clear restores live defaults', () => {
  const parts = inheritedTitleArchive();
  const path = 'ppt/slides/slide1.xml';
  const color = '<a:solidFill><a:srgbClr val="15364E"/></a:solidFill>';
  parts[path] = Buffer.from(Buffer.from(parts[path]).toString().replace(color, ''));
  const d = open('inherited-color.pptx', zipSync(parts));
  const palette = (master, color) => ({ kind: 'presentation.setSlideMasterPalette',
    masterPartPath: 'ppt/slideMasters/slideMaster' + master + '.xml', colors: { dk1: color } });
  astOnly(() => {
    const before = titleDetails(d);
    assert.equal(before.fontSize, undefined);
    assert.equal(before.effective.fontSize, 30);
    assert.equal(before.sources.fontSize, 'layout.level1');
    assert.equal(before.sources.color, 'masterStyle.level1');
    assert.equal(before.sources.bold, 'run');
    assert.equal(d.apply(titleEdit({ fontSize: null })).changed, false);
    assert.equal(d.apply(titleEdit({ fontSize: 30 })).changed, true);
    assert.equal(titleDetails(d).sources.fontSize, 'run');
    assert.equal(titleDetails(d).color, undefined);
    d.apply(palette(1, '#214365'));
    const changed = titleDetails(d);
    assert.equal(changed.effective.color, '#214365');
    assert.equal(changed.effective.fontSize, 30);
    assert.equal(changed.color, undefined);
    assert.equal(before.effective.color, '#000000');
  });
  for (const archiveMode of ['full', 'incremental']) {
    const output = d.serialize({ archiveMode });
    const xml = Buffer.from(unzipSync(output)[path]).toString();
    const rpr = xml.match(/<a:rPr\b[^>]*?(?:\/>|>.*?<\/a:rPr>)/su)[0];
    assert.match(rpr, /\bsz="3000"/u);
    assert.doesNotMatch(rpr, /solidFill|schemeClr|srgbClr|typeface/u);
    const current = open('change-master.pptx', output);
    astOnly(() => {
      current.apply(palette(3, '#865432'));
      current.apply({ kind: 'presentation.setSlideLayout', slideId: '256', layoutPartPath: 'ppt/slideLayouts/slideLayout14.xml' });
      const changed = titleDetails(current);
      assert.equal(changed.effective.color, '#865432');
      assert.equal(changed.effective.fontSize, 30);
      assert.equal(changed.sources.fontSize, 'run');
      assert.equal(changed.effective.fontFamily, 'Menlo');
      assert.equal(current.apply(titleEdit({ fontSize: null })).changed, true);
      const restored = titleDetails(current);
      assert.equal(restored.fontSize, undefined);
      assert.equal(restored.effective.fontSize, 25);
      assert.equal(restored.sources.fontSize, 'layout.level1');
      assert.equal(restored.effective.bold, true);
      assert.equal(restored.effective.color, '#865432');
      current.undo();
      assert.equal(titleDetails(current).fontSize, 30);
      current.redo();
    });
    assert.deepEqual(titleDetails(reopen(current, archiveMode)), titleDetails(current));
  }
});

test('K084 | master title font, layout geometry, run paint and an explicit false retain separate sources', () => {
  const parts = inheritedTitleArchive();
  const path = 'ppt/slideLayouts/slideLayout6.xml';
  parts[path] = Buffer.from(Buffer.from(parts[path]).toString().replace('<a:latin typeface="Georgia"/>', ''));
  const d = open('sources.pptx', zipSync(parts));
  astOnly(() => {
    const before = titleDetails(d);
    const origins = read(d, { ...heading, detail: true }).pptx.placeholderSources;
    assert.equal(origins.transform, 'layout');
    assert.equal(origins.layout.partPath, path);
    assert.equal(before.sources.fontFamily, 'masterStyle.level1');
    assert.equal(before.effective.fontFamily, '+mj-lt');
    assert.equal(before.sources.resolvedFontFamily, 'theme.majorLatin');
    assert.equal(before.sources.color, 'run');
    const measured = textMetrics(d, 1, '2');
    assert.equal(measured.lineCount, 1);
    assert.equal(measured.scale, 1);
    assert.equal(measured.fonts[0].size, 30);
    assert.deepEqual(measured.clippedRanges, []);
    const title = shape(d, '2');
    assert.equal(title.geometry.textBounds.right, title.bounds.width);
    assert.equal(title.geometry.textBounds.bottom, title.bounds.height);
    d.apply({ kind: 'presentation.setSlideMasterFonts', masterPartPath: origins.master.partPath, fonts: { majorLatin: 'Georgia' } });
    assert.equal(titleDetails(d).effective.resolvedFontFamily, 'Georgia');
    assert.equal(read(d, { scope: 'styles', page: 1 }).pptx.runs.items[0].effective.fontFamily, 'Georgia');
    d.apply(titleEdit({ bold: false, color: '#426382' }));
    assert.equal(titleDetails(d).effective.bold, false);
    assert.equal(titleDetails(d).effective.color, '#426382');
    d.apply({ kind: 'presentation.setSlideMasterPalette', masterPartPath: origins.master.partPath, colors: { dk1: '#AB8136' } });
    assert.equal(titleDetails(d).effective.color, '#426382');
    d.apply({ kind: 'presentation.setSlideLayout', slideId: '256', layoutPartPath: 'ppt/slideLayouts/slideLayout14.xml' });
    const after = titleDetails(d);
    assert.equal(after.sources.fontFamily, 'layout.level1');
    assert.equal(after.effective.fontFamily, 'Menlo');
    assert.equal(after.effective.resolvedFontFamily, undefined);
    assert.equal(after.effective.color, '#426382');
    assert.equal(after.effective.bold, false);
    assert.equal(shape(d, '2').bounds.x, 1320000);
    assert.equal(read(d, { ...heading, range: { start: 0, end: 3 }, detail: true }).pptx.runs.items[0].text, 'Lay');
  });
  assert.deepEqual(titleDetails(reopen(d)), titleDetails(d));
});

test('K085 | identical body roles keep idx bindings when reversed, duplicate idx is surfaced and rejected on creation', async () => {
  const layoutPartPath = 'ppt/slideLayouts/slideLayout4.xml';
  const layout = { kind: 'presentation.setSlideLayout', slideId: '256', layoutPartPath };
  const d = doc('07');
  const slots = deck => read(deck, { scope: 'template', page: 1, layoutPartPath }).pptx.slots.items.filter(slot => slot.type === 'body');
  astOnly(() => {
    d.apply(layout);
    for (const { index, shapeId } of slots(d)) {
      d.apply({ kind: 'presentation.setShapeText', slideId: '256', shapeId, paragraphs: [{ runs: [{ text: 'Slot ' + index }] }] });
    }
  });
  const parts = unzipSync(d.serialize({ archiveMode: 'full' }));
  const markup = Buffer.from(parts[layoutPartPath]).toString();
  const [, left, right] = markup.match(/<p:sp>.*?<\/p:sp>/gsu);
  const reversed = markup.replace(left, '__LEFT__').replace(right, left).replace('__LEFT__', right);
  parts[layoutPartPath] = Buffer.from(reversed);
  const reordered = open('reorder.pptx', zipSync(parts));
  astOnly(() => {
    const result = slots(reordered);
    assert.deepEqual(result.map(slot => slot.index), [2, 1]);
    for (const slot of result) {
      const current = shape(reordered, slot.shapeId);
      assert.equal(current.text, 'Slot ' + slot.index);
      assert.equal(current.placeholderSources.layout.shapeId, slot.layoutShapeId);
      assert.equal(current.bounds.x, slot.index === 1 ? 685800 : 6477000);
    }
  });
  const conflict = reversed.replace('type="body" idx="2"', 'type="body" idx="1"');
  assert.notEqual(conflict, reversed);
  parts[layoutPartPath] = Buffer.from(conflict);
  const broken = open('ambiguous.pptx', zipSync(parts));
  const existing = shape(broken, slots(reordered).find(slot => slot.index === 1).shapeId);
  assert.equal(existing.placeholderSources.layout, undefined);
  assert.equal(existing.placeholderSources.ambiguous[0].layer, 'layout');
  assert.deepEqual(existing.placeholderSources.ambiguous[0].shapeIds.toSorted(), ['2', '3']);
  assert.ok(slots(broken).every(slot => slot.status === 'ambiguous' && !slot.shapeId));
  const source = unzipSync(bytes('07'));
  source[layoutPartPath] = parts[layoutPartPath];
  const initial = open('conflicting-layout.pptx', zipSync(source));
  const before = initial.ast();
  astOnly(() => {
    assert.throws(() => initial.apply(layout), /Ambiguous PPTX layout placeholder/u);
    assert.equal(initial.ast(), before);
  });
  const { resolvePptxSlidePlaceholders } = await runtime('presentation/presentationModel.js');
  const body = id => ({ id, placeholder: { type: 'body', index: Number(id) }, transformExplicit: true });
  const root = { id: 'a', placeholder: { type: 'obj', index: 1 } };
  const [ambiguous] = resolvePptxSlidePlaceholders([root], [], [body('3'), body('2')]);
  assert.equal(ambiguous.placeholderSources.ambiguous[0].layer, 'master');
  assert.equal(ambiguous.transformExplicit, undefined);
  assert.equal(ambiguous.placeholderSources.master, undefined);
});

test('K085 | reset follows a real layout slot to its master, preserves unbound frames and rejects competing owners', () => {
  const parts = unzipSync(bytes('17')), page = 'ppt/slides/slide1.xml';
  const original = Buffer.from(parts[page]).toString();
  const move = { kind: 'presentation.resetSlidePlaceholders', slideId: '256' };
  const mark = (xml, name, ph) => xml.replace(new RegExp('name="' + name + '"[^]*?<p:nvPr/>', 'u'),
    match => match.replace('<p:nvPr/>', '<p:nvPr><p:ph ' + ph + '/></p:nvPr>'));
  for (const idx of [77, 0xfffffffe, 0xffffffff]) {
    parts[page] = Buffer.from(mark(original, 'TextBox 3', 'type="body" idx="' + idx + '"'));
    const d = open('missing.pptx', zipSync(parts));
    const body = shape(d, '4');
    assert.equal(body.placeholder.index, idx);
    assert.equal(body.placeholderSources?.layout, undefined);
    assert.equal(shape(d, '2').placeholderSources.layout.shapeId, '2');
    const initial = shape(d, '2').bounds;
    astOnly(() => d.apply(move));
    for (const check of [d, reopen(d), reopen(d, 'incremental')]) {
      const title = shape(check, '2');
      assert.notDeepEqual(title.bounds, initial);
      assert.equal(title.placeholderSources.transform, 'master');
      assert.deepEqual(shape(check, '4').bounds, body.bounds);
      assert.equal(shape(check, '4').placeholder.index, idx);
      assert.equal(shape(check, '4').placeholderSources?.transform ?? 'direct', 'direct');
      if (check !== d) check.close();
    }
    d.close();
  }
  const rels = 'ppt/slides/_rels/slide1.xml.rels';
  parts[rels] = Buffer.from(Buffer.from(parts[rels]).toString().replace('slideLayout6.xml', 'slideLayout2.xml'));
  const slot = 'type="obj" idx="1"';
  parts[page] = Buffer.from(mark(mark(original, 'TextBox 3', slot), 'Rectangle 2', slot));
  const d = open('shared.pptx', zipSync(parts)), before = d.ast();
  astOnly(() => {
    const slots = read(d, { scope: 'template', page: 1 }).pptx.slots.items;
    assert.equal(slots.find(item => item.index === 1).status, 'ambiguous');
    assert.throws(() => d.apply(move), /Ambiguous PPTX placeholder.*slide1\.xml.*3, 4/u);
    assert.equal(d.ast(), before);
  });
  d.close();
});

test('K085 | speaker notes have one role owner regardless of idx, never borrow the footer, and protect conflicting bodies', () => {
  const parts = unzipSync(bytes('17')), part = 'ppt/notesSlides/notesSlide1.xml';
  const original = Buffer.from(parts[part]).toString();
  const body = original.match(/<p:sp><p:nvSpPr><p:cNvPr id="3".*?<\/p:sp>/su)[0];
  const other = body.replace('id="3"', 'id="27"').replace(/<a:t>.*?<\/a:t>/su, '<a:t>Other text</a:t>');
  const edit = { kind: 'presentation.setNotesText', slideId: '256', paragraphs: [{ runs: [{ text: 'Revised note' }] }] };
  const notes = d => d.ast().presentation.slides[0].notes;
  const edited = (markup, elements) => {
    parts[part] = Buffer.from(original.replace(body, markup));
    const d = open('notes.pptx', zipSync(parts));
    assert.equal(notes(d).elements.length, elements);
    const untouched = n => n.elements.filter(e => e.placeholder?.type !== 'body').map(e => [e.id, e.placeholder, e.text, e.bounds]);
    const before = untouched(notes(d));
    assert.doesNotMatch(notes(d).text, /Other text/u);
    astOnly(() => d.apply(edit));
    for (const mode of ['incremental', 'full']) {
      const cold = reopen(d, mode);
      const result = notes(cold);
      assert.equal(result.text, 'Revised note');
      assert.equal(result.elements.filter(e => e.placeholder?.type === 'body').length, 1);
      assert.equal(new Set(result.elements.map(e => e.id)).size, result.elements.length);
      assert.deepEqual(untouched(result), before);
      cold.close();
    }
    d.close();
  };
  edited('', 2);
  edited(other.replace('type="body"', 'type="ftr"'), 3);
  edited(body.replace('idx="3"', 'idx="2"'), 3);
  edited(body.replace('idx="3"', 'idx="4294967294"'), 3);
  edited(body.replace(/<p:txBody>.*?<\/p:txBody>/su, ''), 3);
  for (const conflict of [body + other, other.replace('idx="3"', 'idx="4"') + body]) {
    parts[part] = Buffer.from(original.replace(body, conflict));
    const d = open('conflicting-notes.pptx', zipSync(parts)), before = d.ast();
    astOnly(() => {
      const state = read(d, { scope: 'notes', page: 1 }).pptx.notes;
      assert.equal(state.bodyIssue, 'ambiguous-notes-body');
      assert.equal(state.lines.total, 2);
      assert.throws(() => d.apply(edit), /ambiguous-notes-body.*notesSlide1\.xml/u);
      assert.equal(d.ast(), before);
      d.apply({ kind: 'presentation.setShapeText', slideId: '256', shapeId: '2', paragraphs: edit.paragraphs });
    });
    for (const mode of ['incremental','full']) {
      const saved = d.serialize({ archiveMode: mode });
      assert.deepEqual(Buffer.from(unzipSync(saved)[part]), parts[part]);
      const cold = open('cold.pptx', saved);
      assert.equal(shape(cold, '2').text, 'Revised note');
      assert.equal(notes(cold).text, notes(d).text);
      cold.close();
    }
    d.close();
  }
});

test('K009/084 | explicit noFill suppresses fallback color and never leaks the old transparency', async () => {
  const { effectivePptxRun } = await runtime('ast/textCascade.js');
  const result = effectivePptxRun({ defaultRunProperties: { bold: true, color: '#863743', transparency: 25, textPaint: { kind: 'solid' } } },
    { bold: false, textPaint: { kind: 'none' }, fontRoles: { eastAsian: '' } });
  assert.deepEqual(result.values.textPaint, { kind: 'none' });
  assert.equal(result.values.color, undefined);
  assert.equal(result.values.transparency, undefined);
  assert.equal(result.sources.color, undefined);
  assert.equal(result.sources.textPaint, 'run');
  assert.equal(result.values.fontRoles.eastAsian, '');
  assert.equal(result.values.bold, false);
});

test('K089 | 75 + V11 measure Latin, Han and Arabic from the correct major collection without restyling explicit runs', () => {
  for (const name of ['75', 'V11']) {
    const parts = name === '75' ? inheritedTitleArchive() :
      unzipSync(readFileSync(join(fixtures, 'powerpoint-interop/V011-master-font-and-placeholder.pptx')));
    const path = 'ppt/slides/slide1.xml';
    const mixed = 'ABC中مرحبا';
    const xml = Buffer.from(parts[path]).toString();
    parts[path] = Buffer.from(xml.replace(/<a:t>(Layout color mapping|Arrival checks)<\/a:t><\/a:r>/u,
      '<a:t>' + mixed + '</a:t></a:r><a:r><a:rPr><a:latin typeface="Menlo"/></a:rPr><a:t>Fixed</a:t></a:r>'));
    const d = open(name + '-mixed.pptx', zipSync(parts));
    const masterPartPath = d.ast().presentation.slides[0].master.partPath;
    const other = deck => deck.ast().presentation.slides[0].elements.find(el => el.id === '4')?.textBody?.paragraphs[0]?.runs[0];
    const body = other(d);
    const change = (deck, majorLatin, majorEastAsian, majorComplexScript) => deck.apply({
      kind: 'presentation.setSlideMasterFonts', masterPartPath, fonts: { majorLatin, majorEastAsian, majorComplexScript },
    });
    function requested(deck) {
      const box = textMetrics(deck, 1, '2');
      return [0, 3, 4, mixed.length].map(offset => {
        const range = box.fontRanges.find(r => r.start <= offset && r.end > offset);
        assert.ok(range, name + ' missing font range ' + offset);
        return box.fonts[range.font].requested;
      });
    }
    const first = [name === '75' ? 'Georgia' : 'Arial', 'Songti SC', 'Al Bayan', 'Menlo'];
    const second = [name === '75' ? 'Georgia' : 'Tahoma', 'Heiti SC', 'Times New Roman', 'Menlo'];
    astOnly(() => {
      const theme = d.ast().presentation.slides[0].theme;
      assert.equal(requested(d)[1], theme.fonts.majorEastAsian || theme.supplementalFonts.major.Hans);
      change(d, 'Arial', 'Songti SC', 'Al Bayan');
      assert.deepEqual(requested(d), first);
      assert.deepEqual(other(d), body);
    });
    const saved = reopen(d);
    astOnly(() => {
      assert.deepEqual(requested(saved), first);
      change(saved, 'Tahoma', 'Heiti SC', 'Times New Roman');
      assert.deepEqual(requested(saved), second);
      assert.deepEqual(other(saved), body);
    });
    assert.deepEqual(requested(reopen(saved, 'incremental')), second);
  }
});

test('K090 | 56 hides its master, sets a local fill, then resets only the background', () => {
  const d = doc('56');
  const page = deck => deck.ast().presentation.slides[5];
  const old = page(d);
  assert.ok(old.showMasterShapes && old.inheritedElements.some(el => el.inheritedFrom === 'master'));
  const slideId = old.id;
  const background = { kind: 'presentation.setSlideBackground', slideId };
  function verify(deck) {
    const slide = page(deck);
    assert.equal(slide.showMasterShapes, false);
    assert.equal(slide.inheritedElements.some(el => el.inheritedFrom === 'master'), false);
    assert.equal(slide.backgroundOrigin, 'layout');
    assert.deepEqual(slide.background, old.background);
    assert.deepEqual(slide.elements.map(e => [e.id, e.text, e.bounds]), old.elements.map(e => [e.id, e.text, e.bounds]));
  }
  astOnly(() => {
    const paint = () => renderPage(d, { slideId, width: 480 }).metadata.sha256;
    d.apply({ kind: 'presentation.setSlideMasterShapes', slideId, showMasterShapes: false });
    const hidden = paint();
    d.apply({ ...background, background: { color: '#ADCF17' } });
    assert.equal(page(d).background.fill.color, '#ADCF17');
    assert.notEqual(paint(), hidden);
    assert.equal(page(d).elements, old.elements);
    d.apply({ ...background, background: null });
    verify(d);
    assert.equal(paint(), hidden);
    d.undo();
    assert.equal(page(d).background.fill.color, '#ADCF17');
    d.redo();
    verify(d);
  });
  verify(reopen(d));
  verify(reopen(d, 'incremental'));
});

test('K091 | duplicate master edits are local, assigned layout deletion is atomic across undo and redo', () => {
  const d = doc('17');
  const original = d.ast().presentation;
  const first = original.slides[0];
  const master = original.masters.find(m => m.partPath === first.master.partPath);
  const sourcePath = first.layout.partPath;
  const slot = master.layoutPartPaths.indexOf(sourcePath);
  const lookup = (deck, path) => deck.ast().presentation.layouts.find(item => item.partPath === path);
  const name = '独立版式';
  let path;
  const verify = deck => {
    assert.equal(lookup(deck, sourcePath).name, original.layouts.find(item => item.partPath === sourcePath).name);
    assert.equal(lookup(deck, path).name, name);
    assert.equal(deck.ast().presentation.slides[0].layout.partPath, path);
    assert.notEqual(lookup(deck, path).master.partPath, master.partPath);
  };
  astOnly(() => {
    d.apply({ kind: 'presentation.duplicateSlideMaster', name: '副本', masterPartPath: master.partPath });
    path = d.ast().presentation.masters.find(m => m.name === '副本').layoutPartPaths[slot];
    assert.notEqual(path, sourcePath);
    d.apply({ kind: 'presentation.renameSlideLayout', layoutPartPath: path, name });
    d.apply({ kind: 'presentation.setSlideLayout', slideId: first.id, layoutPartPath: path });
    verify(d);
    const before = d.ast();
    assert.throws(() => d.apply({ kind: 'presentation.deleteSlideLayout', layoutPartPath: path }), /in use/u);
    assert.equal(d.ast(), before);
    d.undo();
    assert.equal(d.ast().presentation.slides[0].layout.partPath, sourcePath);
    d.redo();
    verify(d);
  });
  verify(reopen(d, 'incremental'));
});

test('K093 | edit one master in 75, compare full and thumbnail raster and layout to independent reload', () => {
  const source = readFileSync(join(fixtures, 'regressions/slide-layouts/pptx-75-inherited-title-layout-switch.pptx'));
  const d = open('independent.pptx', source);
  const original = d.ast().presentation.slides;
  const masterPartPath = original[0].master.partPath;
  const unaffected = original.map((s, i) => s.master.partPath === masterPartPath ? -1 : i).filter(i => i >= 0);
  assert.ok(unaffected.length && unaffected.length < original.length);
  const projection = deck => deck.ast().presentation.slides.map(({ id }, i) => ({
    id, thumbnail: renderPage(deck, { page: i + 1, width: 240 }).metadata.sha256,
    page: renderPage(deck, { page: i + 1, width: 960 }).metadata.sha256,
    boxes: read(deck, { scope: 'layout', page: i + 1 }).pptx.boxes,
  }));
  const before = astOnly(() => projection(d));
  const after = astOnly(() => {
    d.apply({ kind: 'presentation.setSlideMasterPalette', masterPartPath, colors: {
      accent1: '#D7D713', accent2: '#136574', lt2: '#CCEEAA', dk1: '#735312',
    } });
    return projection(d);
  });
  assert.ok(after.some((item, i) => item.page !== before[i].page && item.thumbnail !== before[i].thumbnail));
  for (const i of unaffected) assert.deepEqual(after[i], before[i]);
  const full = d.serialize({ archiveMode: 'full' });
  const input = unzipSync(source), written = unzipSync(full);
  const unchanged = new Set(unaffected.flatMap(i => [original[i].partPath, original[i].layout.partPath,
    original[i].master.partPath, original[i].theme.partPath]));
  for (const part of unchanged) assert.deepEqual(written[part], input[part], part);
  const cold = open('recomputed.pptx', full);
  assert.deepEqual(astOnly(() => projection(cold)), after);
});

test('K063 | independent package walk matches forward edges, reverse owners and per-slide reachability', async () => {
  const { pptxSourceGraph } = await runtime('ast/sourceGraph.js');
  const key = (part, id) => part + '#' + id;
  for (const fixture of ['07', '31', '56']) {
    const input = bytes(fixture), parts = unzipSync(input);
    const d = open(fixture + '.pptx', input);
    const { source, presentation } = d.ast();
    // Independent of the AST graph, walk the actual OPC owners of the test files.
    const forward = new Map(), reverse = new Map();
    for (const [part, buffer] of Object.entries(parts)) {
      if (!part.endsWith('.rels')) continue;
      const owner = part === '_rels/.rels' ? '' : part.replace('/_rels/', '/').slice(0, -5);
      const links = [];
      for (const [tag] of Buffer.from(buffer).toString().matchAll(/<Relationship\s+[^>]+>/gu)) {
        const attrs = Object.fromEntries([...tag.matchAll(/(\w+)="([^"]*)"/gu)].map(([, k, v]) => [k, v.replaceAll('&amp;', '&')]));
        const dest = attrs.TargetMode === 'External' ? undefined :
          decodeURIComponent(new URL(attrs.Target, 'https://fixture.invalid/' + owner).pathname.slice(1));
        links.push({ id: attrs.Id, type: attrs.Type, raw: attrs.Target, dest, part });
        if (dest) reverse.set(dest, [...(reverse.get(dest) ?? []), key(owner, attrs.Id)]);
      }
      forward.set(owner, links);
    }
    astOnly(() => {
      const graph = pptxSourceGraph(source);
      assert.equal(graph, pptxSourceGraph(source));
      assert.equal(graph.root, 'ppt/presentation.xml');
      assert.equal(graph.part(graph.root).contentType, graph.declarations.overrides['/' + graph.root]);
      assert.equal(graph.outgoing('').find(e => e.kind === 'officeDocument').destination, graph.root);
      for (const [owner, links] of forward) {
        assert.equal(graph.outgoing(owner).length, links.length);
        for (const { id, type, raw, dest, part } of links) {
          const edge = graph.edge(owner, id);
          assert.equal(edge.owner, owner);
          assert.equal(edge.relationshipPart, part);
          assert.equal(edge.link.type, type);
          assert.equal(edge.link.target, raw);
          assert.equal(edge.destination, dest);
          assert.equal(edge.status, !dest ? 'external' : Object.hasOwn(parts, dest) ? 'internal' : 'missing');
        }
      }
      for (const [part, keys] of reverse) {
        assert.deepEqual(graph.incoming(part).map(e => key(e.owner, e.link.id)).sort(), keys.sort());
      }
      for (const { partPath } of presentation.slides) {
        const queue = [partPath], vertices = new Set(), edges = [];
        while (queue.length) {
          const owner = queue.pop();
          if (vertices.has(owner)) continue;
          vertices.add(owner);
          for (const { id, dest } of forward.get(owner) ?? []) {
            edges.push(key(owner, id));
            if (dest && Object.hasOwn(parts, dest)) queue.push(dest);
          }
        }
        const result = graph.reachable(partPath);
        assert.deepEqual(new Set(result.parts), vertices);
        assert.deepEqual(result.edges.map(e => key(e.owner, e.link.id)).sort(), edges.sort());
      }
      assert.throws(() => graph.reachable(graph.root, AbortSignal.abort()), /abort/iu);
      assert.equal(d.state().dirty, false);
    });
  }
});

test('K063 | repeated ids in different owners, unrecognized targets, fragments and external links stay distinct', async () => {
  const { pptxSourceGraph } = await runtime('ast/sourceGraph.js');
  const parts = unzipSync(bytes('07'));
  for (const [index, target] of ['../slides/slide2.xml#title', '../media/missing.png', 'https://fixture.invalid/a'].entries()) {
    const path = 'ppt/slides/_rels/slide' + (index + 1) + '.xml.rels';
    const mode = index === 2 ? ' TargetMode="External"' : '';
    parts[path] = Buffer.from(Buffer.from(parts[path]).toString().replace('</Relationships>',
      '<Relationship Id="sameId" Type="urn:custom/image" Target="' + target + '"' + mode + '/></Relationships>'));
  }
  const relPath = 'ppt/slides/_rels/slide2.xml.rels';
  const { inspectPptxPackage } = await runtime('presentation/package.js');
  const inspected = inspectPptxPackage(new Map(Object.entries(parts)));
  const damaged = pptxSourceGraph({ ...inspected.packageModel, presentationPart: inspected.parts.presentation,
    parts: Object.keys(parts).map(partPath => ({ partPath, bytes: parts[partPath].length })) });
  assert.equal(damaged.edge('ppt/slides/slide2.xml', 'sameId').status, 'missing');
  assert.throws(() => open('missing.pptx', zipSync(parts)), error =>
    error.diagnostic?.code === 'broken-relationship' && error.diagnostic.location.partPath === relPath
      && error.diagnostic.location.relationshipId === 'sameId');
  parts[relPath] = Buffer.from(Buffer.from(parts[relPath]).toString().replace('../media/missing.png', '../slides/slide1.xml'));
  const d = open('owner-scoped.pptx', zipSync(parts));
  const graph = pptxSourceGraph(d.ast().source);
  const [first, second, external] = d.ast().presentation.slides.map(s => graph.edge(s.partPath, 'sameId'));
  assert.equal(first.kind, 'unknown');
  assert.equal(first.link.target, '../slides/slide2.xml#title');
  assert.equal(first.destination, 'ppt/slides/slide2.xml');
  assert.ok(graph.incoming(first.destination).includes(first));
  assert.equal(second.destination, 'ppt/slides/slide1.xml');
  assert.equal(external.status, 'external');
  assert.equal(external.destination, undefined);
  assert.equal(graph.incoming(external.link.target).length, 0);
  assert.throws(() => graph.outgoing(first.owner).pop(), TypeError);
  assert.equal(graph.edge('', 'sameId'), undefined);
  assert.equal(d.lastCompilation(), undefined);
});

test('K010/065/207 | X36 preserves exact tokens, relative order, namespace context and foreign dependencies', () => {
  const parts = unzipSync(readFileSync(join(fixtures, 'comparison-36-opaque-mce-lexicals.pptx')));
  const path = 'package/hall/inspection.xml';
  const rels = Buffer.from(parts['package/hall/_rels/inspection.xml.rels']).toString();
  const id = rels.match(/<Relationship\b(?=[^>]*\/image")(?=[^>]*Id="([^"]+)")[^>]+>/u)[1];
  const original = Buffer.from(parts[path]).toString()
    .replace('q:receipt="signed-code-B17"', "q:receipt  =  'signed-code-&#x42;17'")
    .replace('<q:payload label="intake">', '<q:payload label="intake" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="' + id + '">')
    .replace('Client extension', '<![CDATA[Client & Retail]]><!--keep-->');
  parts[path] = Buffer.from(original);
  const d = open('unknown.pptx', zipSync(parts));
  const records = deck => deck.ast().source.opaqueMarkup.filter(record => record.partPath === path);
  const before = records(d);
  const receipt = before.find(record => record.name === 'q:receipt');
  assert.match(receipt.parent, /p:sp#2$/u);
  assert.equal(receipt.scope.q, 'urn:echoink:fixture:transfer');
  assert.deepEqual(receipt.shapeIds, ['2']);
  assert.deepEqual(before.find(record => record.name === 'q:payload').relationshipIds, [id]);
  assert.equal(before.find(record => record.name === 'q:pass').boundary, 'wrapper');
  assert.equal(before.filter(record => record.boundary === 'alternate').length, 3);
  assert.ok(before.every(r => Object.isFrozen(r) && Object.isFrozen(r.scope) && original.slice(r.characterStart, r.characterEnd) === r.lexical));
  const snapshot = d.ast();
  astOnly(() => {
    for (const shapeId of ['2', '3']) {
      assert.throws(() => d.apply({ kind: 'document.batch', commands: [
        { kind: 'presentation.setSlideBackground', slideId: '256', background: { color: '#324567' } },
        { kind: 'presentation.deleteShape', slideId: '256', shapeId },
      ] }), /保留扩展/u);
      assert.equal(d.ast(), snapshot);
    }
    d.apply({ kind: 'presentation.setSlideBackground', slideId: '256', background: { color: '#324567' } });
    d.apply(replace('Dock transfer inspection', 'Edited active branch'));
    assert.equal(text(d), 'Edited active branch');
    assert.doesNotMatch(JSON.stringify(read(d, { scope: 'shape', ...heading, detail: true })), /signed-code|<!\[CDATA/u);
  });
  const compare = rows => rows.map(r => [r.kind, r.name, r.parent, r.position, r.lexical, r.relationshipIds]);
  for (const mode of ['full', 'incremental']) {
    const cold = reopen(d, mode);
    assert.equal(text(cold), 'Edited active branch');
    assert.equal(cold.ast().presentation.slides[0].background.fill.color, '#324567');
    assert.deepEqual(compare(records(cold)), compare(before));
    assert.equal(records(cold).find(r => r.name === 'x:unknown').scope.x, 'urn:echoink:fixture:unknown');
  }
  assert.ok(d.undo() && d.undo());
  assert.deepEqual(Buffer.from(unzipSync(d.serialize())[path]).toString(), original);
});

test('K010/065/207 | preserve one private owner and its exact relationship across text edits or refuse atomically', async () => {
  const { OOXML_NAMESPACE: ns } = await from('document', 'opc/ooxml/namespaces.js');
  const { restorePptxOpaqueMarkup } = await runtime('compiler/opaqueMarkup.js');
  const { validatePptxPackageForSave } = await runtime('presentation/validation.js');
  const old = '1234567890123456', updated = old + '7', target = { slideId: '256', shapeId: '3' };
  const path = 'ppt/slides/slide1.xml', rel = 'ppt/slides/_rels/slide1.xml.rels', bin = 'ppt/attachments/source.bin';
  const parts = unzipSync(readFileSync(join(fixtures, 'arch07-shrink-16-0e740cc2b025.pptx')));
  const xml = Buffer.from(parts[path]).toString(), run = '<a:r><a:rPr sz="2400"><a:latin typeface="Courier New"/></a:rPr><a:t>' + old + '</a:t></a:r>';
  assert.ok(xml.includes(run));
  const fragment = '<q:extra r:id="rIdExtra">Review &#38; <q:k>26</q:k></q:extra>';
  const ext = '<a:extLst><a:ext uri="urn:review">' + fragment + '</a:ext></a:extLst>';
  const alternate = '<mc:AlternateContent><mc:Choice Requires="q"><a:r><a:rPr>' + ext
    + '</a:rPr><a:t>Private</a:t></a:r></mc:Choice><mc:Fallback>' + run + '</mc:Fallback></mc:AlternateContent>';
  const attribute = "q:key  =  'other-&#x42;17'";
  parts[rel] = Buffer.from(Buffer.from(parts[rel]).toString().replace('</Relationships>',
    '<Relationship Id="rIdExtra" Type="urn:review" Target="../attachments/source.bin"/></Relationships>'));
  parts[bin] = Buffer.from('original');
  parts['ppt/attachments/other.bin'] = Buffer.from('different');
  const adjacent = { kind: 'presentation.formatTextRange', slideId: '256', shapeId: '4', style: { bold: true } };
  const whole = { kind: 'presentation.setShapeText', ...target, paragraphs: [{ runs: [{ text: updated }] }] };
  const split = { kind: 'presentation.formatTextRange', ...target, range: { start: 3, end: 10 }, style: { bold: true } };
  const safe = { kind: 'presentation.setShapeTextCharacters', ...target,
    replacements: [{ paragraphIndex: 0, runIndex: 0, expected: old, text: updated }] };
  const agentText = doc => read(doc, { scope: 'shape', ...target, detail: true }).pptx.shape.text;
  for (const [namespace, native, token] of [
    ['urn:review:unsupported', run.replace('</a:rPr>', ext + '</a:rPr>'), fragment],
    [ns.drawingml, run.replace('</a:rPr>', ext + '</a:rPr>'), fragment],
    [ns.drawing2010, run.replace('</a:rPr>', ext + '</a:rPr>'), fragment],
    [ns.drawing2010 + '/unknown', run.replace('<a:rPr ', '<a:rPr ' + attribute + ' '), attribute],
    [ns.drawing2010 + '/unknown', alternate, alternate.slice(alternate.indexOf('<mc:Choice'), alternate.indexOf('<mc:Fallback>'))],
  ]) {
    const inputXml = xml.replace('<p:sld ', '<p:sld xmlns:mc="' + ns.markupCompatibility + '" xmlns:q="' + namespace
      + '" mc:Ignorable="q" ').replace(run, native);
    parts[path] = Buffer.from(inputXml);
    const input = zipSync(parts), d = open('private.pptx', input);
    try {
      const snapshot = d.ast(), source = snapshot.source, original = new Map(Object.entries(parts));
      assert.equal(agentText(d), old);
      astOnly(() => {
        for (const change of native === alternate ? [whole] : [whole, split]) {
          assert.throws(() => d.preflight(change), /保留扩展/u);
          assert.throws(() => d.apply({ kind: 'document.batch', commands: [adjacent, change] }), /保留扩展/u);
          assert.equal(d.ast(), snapshot);
          assert.equal(d.undo(), false);
        }
      });
      assert.deepEqual(Buffer.from(d.serialize()), Buffer.from(input));
      for (const invalid of [run, native + native]) {
        const output = new Map(original).set(path, Buffer.from(inputXml.replace(native, invalid)));
        assert.throws(() => restorePptxOpaqueMarkup(output, original, source.opaqueMarkup), /保留扩展/u);
      }
      if (native === alternate) {
        const rebound = new Map(original).set(path, Buffer.from(inputXml.replace(namespace, 'urn:review:other')));
        assert.throws(() => restorePptxOpaqueMarkup(rebound, original, source.opaqueMarkup), /保留扩展/u);
      }
      if (token !== attribute) {
        const rebound = new Map(original).set(rel, Buffer.from(parts[rel].toString().replace('source.bin', 'other.bin')));
        assert.throws(() => validatePptxPackageForSave(rebound, undefined, source), /保留扩展的关系/u);
      }
      astOnly(() => {
        assert.ok(d.apply({ kind: 'document.batch', commands: [adjacent, safe] }).changed);
        assert.equal(agentText(d), updated);
        assert.ok(d.undo());
        assert.equal(agentText(d), old);
        assert.ok(d.redo());
      });
      for (const archiveMode of ['full', 'incremental']) {
        const saved = d.serialize({ archiveMode }), output = unzipSync(saved);
        assert.equal(Buffer.from(output[path]).toString().split(token).length, 2);
        assert.deepEqual(Buffer.from(output[bin]), parts[bin]);
        assert.deepEqual(Buffer.from(output[rel]), parts[rel]);
        const cold = open('cold.pptx', saved);
        try { assert.equal(agentText(cold), updated); }
        finally { cold.close(); }
      }
    } finally { d.close(); }
  }
});

test('K010/065/207 | only a recognized, unambiguous native owner may retire a drawing and its paired syntax', () => {
  const remove = (slideId, shapeId) => ({ kind: 'presentation.deleteShape', slideId, shapeId });
  const table = remove('256', '6');
  const wrongSite = unzipSync(bytes('28')), part = 'ppt/slides/slide1.xml';
  const xml = Buffer.from(wrongSite[part]).toString();
  const altered = xml.replace(/<a:ext uri="[^"]+">(?=<a16:rowId )/u, '<a:ext uri="urn:unregistered">');
  assert.notEqual(altered, xml);
  wrongSite[part] = Buffer.from(altered);
  for (const [input, cmd] of [
    [zipSync(wrongSite), table],
    [bytes('36'), remove('257', '2')],
    [readFileSync(join(fixtures, 'regressions/relationship-witnesses/pptx-relationships-transitional-metadata.pptx')), remove('256','91')],
    [bytes('79'), remove('258', '5')],
    [readFileSync(join(fixtures, 'regressions/drawing-order/pptx-02-multi-shape-compatibility-order.pptx')), remove('256', '5')],
  ]) {
    const d = open('protected.pptx', input);
    try {
      const snapshot = d.ast();
      astOnly(() => {
        assert.throws(() => d.preflight(cmd), /保留扩展/u);
        assert.throws(() => d.apply(cmd), /保留扩展/u);
        assert.equal(d.ast(), snapshot);
        assert.equal(d.undo(), false);
      });
      assert.deepEqual(Buffer.from(d.serialize()), Buffer.from(input));
    } finally { d.close(); }
  }
  for (const [id, cmd] of [['28', table], ['49', remove('257','5')], ['68', remove('256','70')], ['55', remove('256','90')], ['81', remove('256','87')]]) {
    const d = doc(id);
    try {
      const prior = d.ast();
      astOnly(() => {
        assert.ok(d.preflight(cmd).changed);
        assert.ok(d.apply(cmd).changed);
        assert.ok(d.undo());
        assert.equal(d.ast(), prior);
        assert.ok(d.redo());
      });
      const cold = reopen(d);
      try {
        const slide = cold.ast().presentation.slides.find(s => s.id === cmd.slideId);
        assert(!slide.elements.some(shape => shape.id === cmd.shapeId));
        assert(!cold.ast().source.opaqueMarkup.some(r => r.partPath === slide.partPath && r.shapeIds.includes(cmd.shapeId)));
      } finally { cold.close(); }
    } finally { d.close(); }
  }
});

test('K010/065/207 | unregistered payload in a known namespace protects its drawing, including paired model previews', async () => {
  const { restorePptxOpaqueMarkup } = await runtime('compiler/opaqueMarkup.js');
  const parts = unzipSync(bytes('81')), part = 'ppt/slides/slide1.xml', rel = 'ppt/slides/_rels/slide1.xml.rels';
  const xml = Buffer.from(parts[part]).toString(), original = new Map(Object.entries(parts));
  const remove = { kind: 'presentation.deleteShape', slideId: '256', shapeId: '87' };
  const camera = { kind: 'presentation.setObject3d', slideId: '256', shapeId: '87', aspect: 'modelCamera', settings: { fieldOfView: 41 } };
  const move = { kind: 'presentation.setShapeTransform', slideId: '256', shapeId: '87', transformProperty: 'x', value: 1500000 };
  const adjacent = { kind: 'presentation.setSlideBackground', slideId: '256', background: { color: '#334455' } };
  const wrongHost = '<a14:useLocalDpi xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" val="0"/>';
  const clip = '<ma:embedAnim xmlns:ma="http://schemas.microsoft.com/office/drawing/2018/animation/model3d" animId="0"><ma:animPr length="12s"/>';
  for (const [tag, uri, content] of [
    ['direct', '', '<am3d:futureAction val="23"/>'],
    ['direct', '', '<a:futureAction val="23"/>'],
    ['am3d', 'urn:animation', clip + '<a:futureAction/></ma:embedAnim>'],
    ['am3d', 'urn:animation', clip + '<am3d:futureAction/></ma:embedAnim>'],
    ['am3d', 'urn:future', '<am3d:futureAction val="23"/>'],
    ['am3d', 'urn:future', '<a:futureAction val="23"/>'],
    ['am3d', 'urn:future', '<am3d:camera/>'],
    ['am3d', '{28A0092B-C50C-407E-A947-70E740481C1C}', wrongHost],
    ['a', 'urn:future', '<a:futureAction r:id="rIdEmbeddedPrism"/>'],
  ]) {
    const token = tag === 'direct' ? content : '<' + tag + ':extLst><a:ext uri="' + uri + '">' + content + '</a:ext></' + tag + ':extLst>';
    const authored = xml.replace('fov="2550000"', "fov  =  '25&#53;0000'");
    const modified = tag !== 'a' ? authored.replace('</am3d:model3d>', token + '</am3d:model3d>')
      : xml.replace('descr="Survey prism preview"/>', 'descr="Survey prism preview">' + token + '</p:cNvPr>');
    assert.notEqual(modified, xml);
    const input = zipSync({ ...parts, [part]: Buffer.from(modified) });
    const d = open('protected.pptx', input);
    try {
      const snapshot = d.ast();
      astOnly(() => {
        assert.throws(() => d.preflight(remove), /保留扩展/u);
        assert.throws(() => d.apply({ kind: 'document.batch', commands: [adjacent, remove] }), /保留扩展/u);
        assert.equal(d.ast(), snapshot);
        assert.equal(d.undo(), false);
      });
      assert.deepEqual(Buffer.from(d.serialize()), Buffer.from(input));
      assert.throws(() => restorePptxOpaqueMarkup(new Map(original), new Map(original).set(part, Buffer.from(modified)),
        snapshot.source.opaqueMarkup), /保留扩展/u);
      if (tag !== 'a') {
        assert.throws(() => d.preflight(move), /保留扩展/u);
        assert.throws(() => d.apply(move), /保留扩展/u);
        assert.equal(d.ast(), snapshot);
      }
      assert.ok(d.preflight(camera).changed);
      assert.ok(d.apply({ kind: 'document.batch', commands: [adjacent, camera] }).changed);
      assert.ok(d.undo());
      assert.ok(d.redo());
      for (const archiveMode of ['full', 'incremental']) {
        const saved = d.serialize({ archiveMode }), output = unzipSync(saved);
        const savedXml = Buffer.from(output[part]).toString();
        assert.equal(savedXml.split(token).length, 2);
        if (tag !== 'a') {
          const firstChoice = text => text.match(/<mc:Choice [\s\S]*?<\/mc:Choice>/u)[0];
          const expected = firstChoice(modified).replace('25&#53;0000', '2460000');
          assert.equal(firstChoice(savedXml), expected);
          for (const damage of [savedXml.replace('2460000', '2460001'), savedXml.replace(token, '')]) {
            assert.notEqual(damage, savedXml);
            assert.throws(() => restorePptxOpaqueMarkup(new Map(original).set(part, Buffer.from(damage)),
              new Map(original).set(part, Buffer.from(modified)), snapshot.source.opaqueMarkup, d.ast().presentation.slides),
              /保留扩展/u);
          }
        }
        assert.deepEqual(output[rel], parts[rel]);
        const cold = open('cold.pptx', saved);
        try {
          const slide = cold.ast().presentation.slides[0];
          assert.equal(slide.background.fill.color, '#334455');
          assert.ok(slide.models3d.length);
          assert.equal(slide.models3d[0].display.camera.perspective.fov, '2460000');
          assert.deepEqual(slide.models3d.slice(1), snapshot.presentation.slides[0].models3d.slice(1));
          assert.throws(() => cold.preflight(remove), /保留扩展/u);
        } finally { cold.close(); }
      }
    } finally { d.close(); }
  }
  const duplicate = xml.replace('</am3d:camera>', '<am3d:perspective fov="1800000"/></am3d:camera>');
  const ambiguous = open('ambiguous.pptx', zipSync({ ...parts, [part]: Buffer.from(duplicate) }));
  try {
    const snapshot = ambiguous.ast();
    assert.throws(() => ambiguous.preflight(camera), /保留扩展/u);
    assert.throws(() => ambiguous.apply(camera), /保留扩展/u);
    assert.equal(ambiguous.ast(), snapshot);
    assert.equal(ambiguous.undo(), false);
  } finally { ambiguous.close(); }
});

test('K010/026/169/207 | retained ownership follows copied model identities before save, after undo and on reopen', () => {
  const part = 'ppt/slides/slide1.xml', rel = 'ppt/slides/_rels/slide1.xml.rels', payload = 'ppt/attachments/proof.xml';
  const input = unzipSync(bytes('81'));
  const xml = name => Buffer.from(input[name]).toString();
  const marker = '<a:futureAction r:id="rProof" val="23"/>';
  input[part] = Buffer.from(xml(part).replace('</am3d:model3d>', marker + '</am3d:model3d>'));
  input[rel] = Buffer.from(xml(rel).replace('</Relationships>',
    '<Relationship Id="rProof" Type="urn:retained" Target="../attachments/proof.xml"/></Relationships>'));
  input[payload] = Buffer.from('<proof xmlns="urn:retained"><v>unchanged</v></proof>');
  input['[Content_Types].xml'] = Buffer.from(xml('[Content_Types].xml').replace('</Types>',
    '<Override PartName="/ppt/attachments/proof.xml" ContentType="application/xml"/></Types>'));
  const slideId = '256', page = d => d.ast().presentation.slides[0];
  const ids = d => page(d).models3d.map(m => m.drawingId);
  const duplicate = shapeId => ({ kind: 'presentation.duplicateShape', slideId, shapeId, offsetX: 100000 });
  const remove = shapeId => ({ kind: 'presentation.deleteShape', slideId, shapeId });
  const move = shapeId => ({ kind: 'presentation.setShapeTransform', slideId, shapeId, transformProperty: 'x', value: 1900000 });
  function protectedIds(d, targets) {
    const prior = d.ast();
    for (const shapeId of targets) {
      for (const cmd of [remove(shapeId), move(shapeId)]) {
        assert.throws(() => d.preflight(cmd), /保留扩展/u);
        assert.throws(() => d.apply(cmd), /保留扩展/u);
        assert.equal(d.ast(), prior);
      }
    }
  }
  function copy(d, cmd) {
    const before = ids(d);
    assert.ok(d.preflight(cmd).changed);
    assert.ok(d.apply(cmd).changed);
    const created = ids(d).filter(id => !before.includes(id));
    assert.equal(created.length, cmd.shapeIds?.length ?? 1);
    return created;
  }
  const d = open('retained.pptx', zipSync(input));
  try {
    let first, second, plain;
    astOnly(() => {
      [first] = copy(d, duplicate('87'));
      protectedIds(d, ['87', first]);
      assert.ok(d.undo());
      assert.deepEqual(ids(d), ['87', '88']);
      assert.ok(d.redo());
      protectedIds(d, [first]);
      [second, plain] = copy(d, { kind: 'presentation.duplicateShapes', slideId, shapeIds: [first, '88'], dx: 20000, dy: 30000 });
      protectedIds(d, [first, second]);
      assert.ok(d.undo());
      assert.ok(!ids(d).includes(second));
      assert.ok(d.redo());
      protectedIds(d, [first, second]);
      assert.ok(d.apply(remove(plain)).changed);
      assert.ok(!ids(d).includes(plain));
      assert.ok(d.undo());
      assert.ok(d.redo());
      assert.ok(d.apply({ kind: 'presentation.setObject3d', slideId, shapeId: second,
        aspect: 'modelCamera', settings: { fieldOfView: 41 } }).changed);
      protectedIds(d, ['87', first, second]);
    });
    for (const archiveMode of ['full', 'incremental']) {
      const saved = d.serialize({ archiveMode }), output = unzipSync(saved);
      assert.equal(Buffer.from(output[part]).toString().split(marker).length - 1, 3);
      assert.deepEqual(Buffer.from(output[payload]), input[payload]);
      assert.equal(Buffer.from(output[rel]).toString().split('Id="rProof"').length - 1, 1);
      const cold = open('cold.pptx', saved);
      try {
        assert.deepEqual(ids(cold), ids(d));
        assert.ok(!ids(cold).includes(plain));
        const records = cold.ast().source.opaqueMarkup.filter(r => r.relationshipIds.includes('rProof'));
        assert.deepEqual(records.map(r => r.previewShapeId).sort(), ['87', first, second].sort());
        for (const model of page(cold).models3d) {
          const value = model.drawingId === second ? '2460000' : '2550000';
          assert.equal(model.display.camera.perspective.fov, value);
        }
        astOnly(() => protectedIds(cold, ['87', first, second]));
      } finally { cold.close(); }
    }
  } finally { d.close(); }
});

test('K010/026/169 | model pair survives nearby insert, removal and reorder only at one unambiguous owner', async () => {
  const { restorePptxOpaqueMarkup } = await runtime('compiler/opaqueMarkup.js');
  const part = 'ppt/slides/slide1.xml', rel = 'ppt/slides/_rels/slide1.xml.rels', parts = unzipSync(bytes('81'));
  const raw = Buffer.from(parts[part]).toString();
  const token = "<am3d:futureAction val = '2&#51;' r:id=\"rIdEmbeddedPrism\"/>";
  const end = raw.lastIndexOf('</am3d:model3d>');
  const xml = raw.slice(0, end) + token + raw.slice(end);
  parts[part] = Buffer.from(xml);
  const sample = zipSync(parts), original = new Map(Object.entries(parts));
  const ids = d => d.ast().presentation.slides[0].models3d.map(model => model.drawingId);
  const owner = text => text.match(/<mc:Choice [\s\S]*?<\/mc:Choice>/gu).find(choice => choice.includes(token));
  assert.ok(owner(xml));
  for (const cmd of [
    { kind: 'presentation.deleteShape' },
    { kind: 'presentation.duplicateShape' },
    { kind: 'presentation.reorderShape', position: 1 },
  ]) {
    const d = open('retained-neighbor.pptx', sample);
    try {
      const edit = { ...cmd, slideId: '256', shapeId: '87' };
      astOnly(() => {
        assert.ok(d.preflight(edit).changed);
        assert.ok(d.apply(edit).changed);
        assert.ok(d.undo());
        assert.deepEqual(ids(d), ['87', '88']);
        assert.ok(d.redo());
      });
      if (cmd.position) assert.deepEqual(ids(d), ['88', '87']);
      for (const archiveMode of ['full', 'incremental']) {
        const output = d.serialize({ archiveMode }), entries = unzipSync(output);
        const current = Buffer.from(entries[part]).toString();
        assert.equal(current.split(token).length, 2);
        assert.equal(owner(current), owner(xml));
        assert.deepEqual(entries[rel], parts[rel]);
        const cold = open('cold.pptx', output);
        try {
          assert.deepEqual(ids(cold), ids(d));
          assert.throws(() => cold.preflight({ kind: 'presentation.deleteShape', slideId: '256', shapeId: '88' }), /保留扩展/u);
        } finally { cold.close(); }
      }
      for (const damage of [
        xml.replace('id="77"', 'id="78"'), xml.replace('id="87"', 'id="88"'),
        xml.replace('id="88"', 'id="97"'), xml.replace(token, ''),
        xml.replace(owner(xml), ''), xml.replace(token, token + token),
      ]) {
        assert.notEqual(damage, xml);
        const corrupt = new Map(original).set(part, Buffer.from(damage));
        assert.throws(() => restorePptxOpaqueMarkup(corrupt, original, d.ast().source.opaqueMarkup), /保留扩展/u);
      }
    } finally { d.close(); }
  }
});

test('K067/139/203 | retain missing image and unrelated text, block unsafe output, repair at the original shape, undo and reload', async () => {
  const parts = unzipSync(bytes('06')), id = 'ppt/media/image.png';
  const image = parts[id];
  const pristine = doc('06');
  delete parts[id];
  const input = zipSync(parts);
  const d = open('offline.pptx', input);
  const missing = shape(d, '5');
  assert.equal(missing.pictureSources.embedded.missingPart, id);
  assert.equal(missing.relationshipId, shape(pristine, '5').relationshipId);
  assert.deepEqual(missing.bounds, shape(pristine, '5').bounds);
  assert.equal(missing.description, shape(pristine, '5').description);
  assert.deepEqual(Buffer.from(d.serialize()), Buffer.from(input));
  const defects = () => read(d, { scope: 'quality', issueKind: 'missing-resource' }).pptx.issues;
  const page = () => renderPage(d, { page: 1, width: 480 }).metadata;
  astOnly(() => {
    assert.equal(defects().items[0].resourceId, id);
    const failure = page().failures[0];
    assert.deepEqual([failure.reason, failure.slideId, failure.shapeId, failure.resourceId], ['missing-image', '256', '5', id]);
    assert.equal(failure.relationshipId, missing.relationshipId);
    const delivery = read(d, { scope: 'delivery', page: 1, issueKind: 'unavailable-image' }).pptx;
    assert.equal(delivery.status, 'blocked');
    assert.equal(delivery.issues.items[0].shapeId, '5');
    assert.equal(renderPage(d, { page: 2, width: 480 }).metadata.failureCount, 0);
    d.apply(replace(text(d), 'Repaired artwork'));
    assert.equal(text(d), 'Repaired artwork');
    assert.equal(shape(d, '5'), missing);
  });
  const failed = d.ast();
  assert.throws(() => d.serialize(), /missing/u);
  assert.equal(d.ast(), failed);
  assert.equal(d.state().dirty, true);
  astOnly(() => {
    d.apply({ kind: 'presentation.replaceImage', slideId: '256', shapeId: '5',
      mimeType: 'image/png', dataBase64: Buffer.from(image).toString('base64') });
    assert.equal(defects().total, 0);
    assert.equal(page().failureCount, 0);
    assert.ok(d.undo());
    assert.equal(page().failures[0].reason, 'missing-image');
    assert.ok(d.redo());
    assert.equal(page().failureCount, 0);
  });
  const cold = reopen(d, 'incremental');
  assert.equal(text(cold), 'Repaired artwork');
  assert.deepEqual(shape(cold, '5').bounds, missing.bounds);
  assert.equal(renderPage(cold, { page: 1 }).metadata.incomplete, false);
  const invalid = open('invalid.pptx', readFileSync(join(fixtures, 'comparison-38-schema-invalid.pptx')));
  const diagnostic = await invalid.validateSchema({});
  assert.equal(diagnostic.invalidParts, 2);
  assert.equal(diagnostic.issueCount, 2);
  const [preset, uri] = diagnostic.issues;
  assert.equal(preset.part, 'package/hall/inspection.xml');
  assert.deepEqual([uri.code, uri.sourcePart, uri.relationshipId, uri.target, uri.origin],
    ['invalid-target-uri', preset.part, 'invalidExampleUri', 'https://example.com/a%Q0', 'inherited']);
  assert.match(diagnostic.issues[0].detail, /not-a-native-preset/u);
  assert.ok(invalid.ast().presentation.slides[0].elements.length);
  assert.equal(invalid.state().dirty, false);
});

test('K139/203/221 | bad PNG and oversized picture are isolated from usable content, geometry cancellation is reversible', () => {
  const picture = 'ppt/media/image.png';
  for (const reason of ['decode-image', 'image-budget']) {
    const parts = unzipSync(bytes('06'));
    const blob = Buffer.from(parts[picture]);
    if (reason === 'decode-image') blob.fill(0, 0, 10);
    else blob.writeUInt32BE(100000, 16);
    parts[picture] = blob;
    const d = open(reason + '.pptx', zipSync(parts));
    const result = renderPage(d, { page: 1, width: 480 }).metadata;
    assert.equal(result.failures[0].reason, reason);
    assert.equal(result.failures[0].shapeId, '5');
    assert.equal(result.failures[0].resourceId, picture);
    assert.equal(renderPage(d, { page: 2, width: 480 }).metadata.failureCount, 0);
    assert.deepEqual(Buffer.from(unzipSync(d.serialize())[picture]), blob);
  }
  const geometry = doc('82');
  const snapshot = geometry.ast();
  let calls = 0;
  const signal = { throwIfAborted() { if (++calls === 15) throw new Error('Interrupted geometry'); } };
  assert.throws(() => renderPage(geometry, { page: 1 }, signal), /Interrupted geometry/u);
  assert.equal(geometry.ast(), snapshot);
  for (const page of [2, 1]) assert.equal(renderPage(geometry, { page, width: 480 }).metadata.failureCount, 0);
});

test('K075 deletion lists incoming jumps, custom shows, sections, notes and one-based playback range', () => {
  const d = doc('15'), slideId = '258', remove = {kind:'presentation.deleteSlide', slideId};
  const impacts = (deck, options = {}) => read(deck,{scope:'slide', detail:true, slideId,...options}).pptx.deletion;
  const action = {kind:'presentation.setShapeAction', slideId:'256',shapeId:'2',action:{kind:'slide', targetSlideId:slideId}};
  const range = (start,end) => ({kind:'presentation.setShowProperties', selection:{kind:'range',start,end}});
  const other = doc('27');
  astOnly(() => {
    assert.deepEqual(impacts(other).impacts.items.filter(i=>i.source==='action').map(i=>[i.id,i.shapeId]),[['256','22'],['257','58']]);
    assert.throws(()=>other.apply(remove),/incoming slide action/);
    d.apply(range(2,5));
    d.apply(action);
    const before = d.ast(), report = impacts(d);
    assert.equal(report.allowed,false);
    assert.equal(impacts(d,{limit:1}).impacts.nextOffset,1);
    assert.deepEqual(report.impacts.items.map(i=>i.source).sort(),['action','customShow','notes','range','section']);
    assert.throws(()=>d.apply(remove),/incoming slide action/);
    assert.strictEqual(d.ast(),before);
    d.apply({...action,action:null});
    d.apply(range(3,3));
    assert.throws(()=>d.apply(remove),/playback range/);
    d.apply(range(2,5));
    d.apply({kind:'presentation.addCustomShow',name:'Solo',slideIds:[slideId,slideId]});
    assert.throws(()=>d.apply(remove),/custom show/);
    d.undo();
    assert.equal(impacts(d).allowed,true);
    d.apply(remove);
    assert.deepEqual(d.ast().presentation.showProperties.selection,range(2,4).selection);
    d.undo();
    assert.deepEqual(d.ast().presentation.showProperties.selection,range(2,5).selection);
    d.redo();
  });
  const p = reopen(d).ast().presentation;
  assert.deepEqual(p.showProperties.selection,range(2,4).selection);
  assert.deepEqual(p.sections[1].slideIds,['259']);
  assert.deepEqual(p.customShows[0].slideIds,['256','260']);
  assert.equal(p.slides.some(s=>s.id===slideId),false);
  const second = doc('15');
  second.apply(range(4,6));
  second.apply(remove);
  assert.deepEqual(reopen(second).ast().presentation.showProperties.selection,range(3,5).selection);
});

test('K077 K179 assistive order and Agent speech agree for groups, hidden and decorative objects', async () => {
  const {pptxReadingText} = await from('pptx-shared','pptx-reading-order.js');
  const d = doc('27'), tables = doc('07'), slideId = '256', first = deck => deck.ast().presentation.slides[0].elements;
  const order = deck => read(deck,{scope:'slide',slideId,detail:true,limit:100}).pptx.readingOrder;
  const bounds = deck => Object.fromEntries(first(deck).map(el=>[el.id,el.bounds]));
  const old = bounds(d);
  const check = deck => {
    const {items,basis} = order(deck);
    assert.equal(basis,'slide-tree');
    assert.deepEqual(items.filter(i=>i.order).map(i=>i.shapeId),['29','66','43']);
    assert.deepEqual(items.filter(i=>i.order).map(i=>i.text).join('\n'),pptxReadingText(first(deck)));
    assert.equal(items.find(i=>i.shapeId==='59').excluded,'hidden');
    assert.equal(items.find(i=>i.shapeId==='22').excluded,'decorative');
    assert.equal(items.find(i=>i.shapeId==='84').excluded,'parent-decorative');
    assert.equal(items.find(i=>i.shapeId==='57').excluded,'parent-description');
    assert.equal(items.find(i=>i.shapeId==='57').text,undefined);
    assert.deepEqual(items.find(i=>i.shapeId==='57').groupPath,['43']);
    assert.deepEqual(shape(deck,'43').children.map(c=>c.id),['57','40','54']);
    assert.deepEqual(bounds(deck),old);
  };
  astOnly(()=>{
    const before = first(d).map(s=>s.id);
    d.apply({kind:'presentation.reorderShape',slideId,shapeId:'57',position:0});
    assert.deepEqual(first(d).map(s=>s.id),before);
    d.apply({kind:'presentation.reorderShape',slideId,shapeId:'29',relativeToShapeId:'66',placement:'before'});
    d.apply({kind:'presentation.setShapeHidden',slideId,shapeId:'59',hidden:true});
    d.apply({kind:'presentation.setShapeDecorative',slideId,shapeId:'22',decorative:true});
    check(d);
    d.undo();
    assert.equal(order(d).items.find(i=>i.shapeId==='22').order,4);
    d.redo();
    const table = order(tables).items.find(i=>i.shapeId==='5');
    assert.match(table.text,/Station\t/);
    assert.equal(table.headerRow,shape(tables,'5').firstRow);
  });
  check(reopen(d));
});

test('K082 range links and native action targets survive reordering of 06 and 11', () => {
  for (const n of ['06','11']) {
    const d = doc(n), target = d.ast().presentation.slides.at(-1);
    const link = {kind:'presentation.setTextHyperlink',shapeId:'2',slideId:'256',hyperlink};
    const first = {start:0,end:2}, second = {start:4,end:7};
    astOnly(()=>{
      for (const range of [first,second]) d.apply({...link,range});
      d.apply({...link,range:first,hyperlink:null});
      d.apply({kind:'presentation.setShapeAction',slideId:'256',shapeId:'2',
        action:{kind:'slide',targetSlideId:target.id,tooltip:'Details'}});
      d.apply({kind:'presentation.moveSlide',slideId:target.id,position:0});
    });
    for (const deck of [d,reopen(d)]) {
      const item = shape(deck,'2',1);
      assert.equal(item.clickAction.target,target.partPath);
      assert.equal(item.clickAction.tooltip,'Details');
      const runs = item.textBody.paragraphs[0].runs;
      assert.equal(runs[0].hyperlink,undefined);
      assert.deepEqual(runs.filter(r=>r.hyperlink).map(r=>[r.text,r.hyperlink.target]),[[item.text.slice(4,7),hyperlink.target]]);
    }
  }
});

test('K075 K082 text jumps bind to created slide ids and release only their last reference', () => {
  const d = doc('11');
  d.apply({kind:'presentation.duplicateSlide',slideId:'257'});
  const slideId = d.ast().presentation.slides.at(-1).id;
  const link = {kind:'presentation.setTextHyperlink',slideId:'256',shapeId:'2',
    hyperlink:{kind:'internal',targetSlideId:slideId,tooltip:'More details'}};
  const one = {start:1,end:4}, two = {start:5,end:8};
  const remove = {kind:'presentation.deleteSlide',slideId};
  astOnly(()=>{
    assert.throws(()=>d.apply({...link,range:two,hyperlink:{kind:'internal',targetSlideId:'NO'}}),/stale/);
    for (const range of [one,two]) d.apply({...link,range});
    assert.throws(()=>d.apply(remove),/incoming/);
    d.apply({kind:'presentation.moveSlide',slideId,position:1});
  });
  const saved = reopen(d);
  const runs = shape(saved,'2').textBody.paragraphs[0].runs.filter(r=>r.clickAction);
  assert.equal(runs.length,2);
  assert.equal(runs[0].clickAction.target,saved.ast().presentation.slides[1].partPath);
  assert.equal(runs[1].clickAction.tooltip,'More details');
  assert.equal(runs[1].clickAction.relationshipId,runs[0].clickAction.relationshipId);
  saved.apply({...link,range:one,hyperlink:null});
  const again = reopen(saved);
  assert.throws(()=>again.apply(remove),/incoming/);
  again.apply({...link,range:two,hyperlink:null});
  again.apply(remove);
  assert.equal(reopen(again).ast().presentation.slides.length,3);
});

test('K074 K208 copied native chart and notes fork at the live revision while images share storage', () => {
  const d = doc('31'), sourceId='257', slideAt = (deck,id) => deck.ast().presentation.slides.find(s=>s.id===id);
  const chart = (deck,id) => slideAt(deck,id).elements.find(e=>e.type==='chart');
  const update = (id,n) => d.apply({kind:'presentation.setChartData',slideId:id,shapeId:'6',series:chart(d,id).series.map((s,i)=>({index:s.index,values:i?s.values:[42,n,52]}))});
  const note = (slideId,text) => d.apply({kind:'presentation.setNotesText',slideId,paragraphs:[{runs:[{text}]}]});
  const image = {kind:'presentation.addImage',slideId:sourceId,name:'Shared drawing',bounds:{x:200000,y:200000,width:1200000,height:900000},mimeType:'image/png',dataBase64:Buffer.from(unzipSync(bytes('06'))['ppt/media/image.png']).toString('base64')};
  d.apply(image); const picture=slideAt(d,sourceId).elements.at(-1);
  update(sourceId,47);note(sourceId,'At copy');d.apply({kind:'presentation.duplicateSlide',slideId:sourceId,name:'deliberate copy'});const copy=d.ast().presentation.slides.find(s=>s.name==='deliberate copy').id;
  update(copy,66);note(copy,'Notes changed');
  d.apply({kind:'presentation.deleteShape',slideId:sourceId,shapeId:picture.id});
  const check = deck => {
    assert.equal(slideAt(deck,sourceId).notes.text,'At copy');
    assert.equal(slideAt(deck,copy).notes.text,'Notes changed');
    assert.equal(slideAt(deck,copy).elements.at(-1).resourceId,picture.resourceId);
    for (const [id,amount] of [[sourceId,47],[copy,66]]) {
      const c = read(deck,{scope:'chart',shapeId:'6',slideId:id,address:'Review Data!B3'}).pptx.chart;
      assert.equal(c.sourceCell.value,amount);
      assert.equal(c.series.points.items[1].value,amount);
    }
  };
  check(d);
  const saved = reopen(d);
  check(saved);
  assert.notEqual(chart(saved,sourceId).partPath,chart(saved,copy).partPath);
  assert.notEqual(chart(saved,sourceId).sourceWorkbook.partPath,chart(saved,copy).sourceWorkbook.partPath);
  assert.notEqual(slideAt(saved,sourceId).notes.partPath,slideAt(saved,copy).notes.partPath);
  const verify = deck => {
    const model = deck.ast().source, parts = new Set(model.parts.map(p=>p.partPath));
    for (const set of model.relationshipSets) {
      assert.equal(new Set(set.relationships.map(r=>r.id)).size,set.relationships.length);
      for (const rel of set.relationships) if (rel.targetMode==='Internal') {
        assert.ok(parts.has(rel.resolvedTarget),set.sourcePart+' -> '+rel.resolvedTarget);
      }
    }
    assert.ok(parts.has(picture.resourceId));
  };
  verify(saved);
  for (let i=0;i<4;i++) d.undo();
  assert.equal(slideAt(d,copy),undefined);
  const after = reopen(d);
  verify(after);
  assert.equal(after.entries().has(chart(saved,copy).sourceWorkbook.partPath),false);
  assert.equal(after.entries().has(chart(saved,copy).partPath),false);
  for (let i=0;i<4;i++) d.redo();
  check(reopen(d));
});

test('K078 85/86 grouping and release retain all descendant transforms, connector sites and paint order', () => {
  for (const n of ['85','86']) {
    const d = doc(n), slideId = '258', elements = deck => deck.ast().presentation.slides[2].elements;
    const tree = nodes => nodes.map(({id,bounds,rotation,flipHorizontal,flipVertical,children,startConnection,endConnection})=>
      ({id,bounds,rotation,flipHorizontal,flipVertical,startConnection,endConnection,children:children && tree(children)}));
    const before = tree(elements(d));
    assert.ok(JSON.stringify(before).includes('startConnection'));
    astOnly(()=>{
      d.apply({kind:'presentation.groupShapes',slideId,shapeIds:elements(d).map(el=>el.id)});
      assert.equal(elements(d).length,1);
      d.apply({kind:'presentation.ungroupShape',slideId,shapeId:elements(d)[0].id});
      assert.deepEqual(tree(elements(d)),before);
    });
    assert.deepEqual(tree(elements(reopen(d))),before);
  }
});

test('K080 inactive compatibility references outlive deletion, final owners release resources without invalidating undo', () => {
  const raw = unzipSync(bytes('06')), path = 'ppt/slides/slide1.xml', src = Buffer.from(raw[path]).toString();
  const pic = src.match(/<p:pic>[^]+?<\/p:pic>/)[0].replace('id="5"','id="998"');
  const alt = '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:q="urn:mokrew:test:future"><mc:Choice Requires="q">'+pic+'</mc:Choice><mc:Fallback/></mc:AlternateContent>';
  raw[path] = Buffer.from(src.replace('</p:spTree>',alt+'</p:spTree>'));
  for (const [deck,keep] of [[open('alternate.pptx',zipSync(raw)),true],[doc('06'),false]]) {
    const before = deck.ast(), image = shape(deck,'5').resourceId, bytes = deck.readPreviewResource(image).bytes;
    deck.apply({kind:'presentation.deleteShape',slideId:'256',shapeId:'5'});
    const result = reopen(deck);
    assert.equal(result.entries().has(image),keep);
    if (keep) assert.ok(Buffer.from(result.entries().get(path)).toString().includes(pic));
    assert.equal(shape(result,'5'),undefined);
    assert.ok(before.presentation.slides[0].elements.some(e=>e.resourceId===image));
    deck.undo();
    assert.deepEqual(reopen(deck).readPreviewResource(image).bytes,bytes);
    deck.redo();
    assert.equal(reopen(deck).entries().has(image),keep);
  }
});

test('K254 K255 template evidence separates native roles, free text, missing layout and equal-name masters', async () => {
  const {slideTemplate} = await runtime('ast/inspection.js');
  const d = doc('17'), p = d.ast().presentation, slide = p.slides[0], other = doc('07');
  const layout = p.layouts.find(l=>l.partPath===slide.layout.partPath);
  const second = {...layout,partPath:'ppt/slideLayouts/other.xml',master:{partPath:'ppt/slideMasters/other.xml'}};
  astOnly(()=>{
    const view = () => read(d,{scope:'template',page:1}).pptx;
    assert.deepEqual(view().roles,['section']);
    assert.equal(view().section.id,p.sections[0].id);
    assert.equal(view().slots.items.find(s=>s.shapeId==='2').binding.masterPartPath,slide.master.partPath);
    const alt = slideTemplate({...p,layouts:[layout,second]},slide,second.partPath,second.master.partPath);
    assert.equal(alt.current,false);
    assert.equal(alt.name,layout.name);
    assert.ok(alt.slots.every(s=>s.binding.layoutPartPath===second.partPath && !s.shapeId));
    assert.throws(()=>slideTemplate({...p,layouts:[layout,second]},slide,second.partPath,layout.master.partPath));
    const absent = slideTemplate({...p,layouts:[]},slide,undefined,undefined);
    assert.deepEqual(absent.roles,[]);
    assert.ok(absent.reasons.includes('missing-layout'));
    assert.ok(read(other,{scope:'template',page:1}).pptx.reasons.includes('unclassified-freeform-text'));
    d.apply(replace('Arrival checks','目录'));
    assert.ok(view().roles.includes('agenda'));
    assert.ok(view().evidence.includes('agenda-title'));
    const pp = other.ast().presentation, pair = pp.layouts.find(l=>l.elements.filter(el=>el.placeholder?.type==='body').length===2);
    const renamed = {...pair,name:'Deux textes',effectiveElements:pair.elements.map(el=>({...el,name:'正文'}))};
    const slots = slideTemplate({...pp,layouts:[renamed]},pp.slides[0],pair.partPath,undefined).slots;
    assert.deepEqual(slots.filter(s=>s.type==='body').map(s=>[s.binding.index,s.accepts]),[[1,['text']],[2,['text']]]);
  });
});

test('K260 K261 K262 scoped role checks retain mixed emphasis and named exceptions, then commit local text and paragraph rules atomically',()=>{
  const d = doc('17'), p = d.ast().presentation, target = {slideId:'256',shapeId:'2'};
  const sample = deck => shape(deck,'2').textBody.paragraphs[0];
  const review = opts => plan(d,'role-styles',{role:'title',...opts});
  const style = {fontSize:29,alignment:'left',lineSpacing:{kind:'percent',value:112},marginLeft:12};
  withoutArchives(()=>{
    const first = read(d,{scope:'styles',limit:7}), initial = first.pptx;
    assert.ok(initial.counts.layout && initial.counts.master);
    assert.ok(initial.byOwner.slide.themeFonts.mostUsed.some(item=>item.value==='+mj-lt'));
    let items = [...initial.runs.items];
    while (items.length < initial.runs.total) {
      const report = read(d,{scope:'styles',snapshot:first.snapshot,offset:items.length,limit:7}).pptx;
      assert.deepEqual(report.byOwner,initial.byOwner);
      items.push(...report.runs.items);
    }
    for (const kind of ['layout','master','slide']) {
      const runs = items.filter(item=>item.owner===kind);
      assert.equal(runs.length,initial.counts[kind]);
      for (const field of ['direct','effective']) for (const pair of initial.byOwner[kind][field].sizes.mostUsed) {
        assert.equal(pair.runs,runs.filter(r=>String(r[field]?.fontSize)===pair.value).length);
      }
    }
    d.apply({kind:'presentation.setShapeLocks',slideId:'257',shapeId:'2',locks:{noSelect:true}});
    const old = d.ast(), status = d.state();
    const proposed = review({sectionId:p.sections[0].id,masterPartPath:p.slides[0].master.partPath,style});
    assert.equal(proposed.changesTheme,false);
    assert.equal(proposed.skipped[0].reason,'locked');
    assert.equal(review({...target,style,exceptions:[target]}).skipped[0].reason,'exception');
    assert.throws(()=>review({page:3,...target,style}));
    assert.equal(proposed.deviations[0].direct.fontSize,34);
    assert.deepEqual(d.state(),status);
    assert.equal(proposed.command.commands.length,2);
    d.apply(proposed.command);
    assert.equal(sample(d).runs[0].fontSize,29);
    assert.equal(sample(d).marginLeft,12);
    assert.equal(shape(d,'2',1).textBody.paragraphs[0].runs[0].fontSize,34);
    assert.equal(review({...target,style}).wouldChange,false);
    d.undo();
    assert.equal(sample(d).runs[0].fontSize,34);
    assert.equal(d.ast().presentation.slides[0],old.presentation.slides[0]);
    d.redo();
    d.apply({kind:'presentation.formatTextRange',slideId:'256',shapeId:'4',range:{start:0,end:3},style:{bold:true}});
    const mixed = review({role:'text-box',slideId:'256',shapeId:'4',style:{bold:false}});
    assert.equal(mixed.skipped[0].reason,'mixed-style');
    assert.equal(mixed.wouldChange,false);
  });
  const cold = reopen(d);
  assert.equal(sample(cold).alignment,'left');
  assert.deepEqual(sample(cold).lineSpacing,style.lineSpacing);
  assert.equal(sample(cold).runs[0].fontSize,29);
  assert.equal(shape(cold,'2',2).textBody.paragraphs[0].runs[0].fontSize,34);
});

test('K106 K107 K109 K119 K120 measured file identities, bidi and logical layout stay independent of viewport pixels', async () => {
  const {renderPage: raster} = await runtime('render/pageRaster.js');
  const d = doc('07'), target = {slideId:'256',shapeId:'2'};
  const sentence = 'A中BمرحباZ';
  d.apply({kind:'presentation.setShapeText',...target,paragraphs:[{runs:[{text:sentence,fontFamily:'Arial',fontSize:20.25}]}]});
  const bounds = {...shape(d,'2').bounds,x:645789,y:567123,width:8456123,height:822345};
  d.apply({kind:'presentation.setShapeTransform',...target,bounds});
  const source = {ast:d.ast(),entries:d.entries(),snapshot:read(d,{}).snapshot};
  const state = d.state(), base = read(d,{scope:'layout',page:1,detail:true,width:960}).pptx;
  const find = report => report.boxes.items.find(item=>item.shapeId==='2');
  const reference = find(base), span = reference.fontRanges;
  assert.deepEqual(span.map(r=>[r.start,r.end,r.direction]),[[0,1,'ltr'],[1,2,'ltr'],[2,3,'ltr'],[3,8,'rtl'],[8,9,'ltr']]);
  const first = reference.fonts[span[0].font], cjk = reference.fonts[span[1].font];
  assert.equal(first.source,'system');
  if (process.platform==='darwin') {
    assert.match(first.digest,/^[0-9a-f]{64}$/u);
    assert.equal(cjk.coverage,'cmap');
    assert.equal(cjk.reason,'missing-glyph');
    assert.notEqual(first.digest,cjk.digest);
    assert.equal(cjk.requested,'Arial');
  }
  const line = reference.lines[0];
  assert.equal(line.baseline[0].y,line.baseline[1].y);
  const slide = source.ast.presentation.slides[0];
  const glyphs = raster(source,slide,{width:960}).boxes.find(b=>b.shapeId==='2').glyphs;
  assert.equal(glyphs.length,sentence.length);
  assert.ok(glyphs[3].polygon[0].x > glyphs[7].polygon[0].x);
  const select = (glyph,scale) => {
    const xs = glyph.polygon.map(p=>p.x), ys = glyph.polygon.map(p=>p.y);
    const x = (Math.max(...xs)+Math.min(...xs))/2, y = (Math.max(...ys)+Math.min(...ys))/2;
    return read(d,{scope:'region',page:1,detail:true,snapshot:source.snapshot,
      region:{x:x*scale,y:y*scale,width:200*scale,height:200*scale,pixelWidth:base.size.width*scale,pixelHeight:base.size.height*scale}})
      .pptx.hits.items.find(i=>i.shapeId==='2').textRanges;
  };
  withoutArchives(()=>{
    for (const width of [480,960,1920,960,960]) {
      const result = read(d,{scope:'layout',page:1,detail:true,width}).pptx;
      assert.equal(result.layoutHash,base.layoutHash);
      assert.equal(result.fontHash,base.fontHash);
      assert.deepEqual(result.drawings,base.drawings);
      assert.deepEqual(find(result),reference);
      for (const i of [0,1,3,7,8]) assert.deepEqual(select(glyphs[i],width/base.size.width),[{start:i,end:i+1}]);
    }
    assert.deepEqual(d.state(),state);
    assert.equal(d.ast(),source.ast);
  });
  const change = bounds => d.apply({kind:'presentation.setShapeTransform',...target,bounds});
  for (let i=0;i<5;i++) {
    change({...bounds,x:bounds.x+123,y:bounds.y+475,width:bounds.width*2});
    change(bounds);
    assert.deepEqual(shape(d,'2').bounds,bounds);
  }
  const cold = reopen(d);
  assert.deepEqual(shape(cold,'2').bounds,bounds);
  assert.equal(shape(cold,'2').textBody.paragraphs[0].runs[0].fontFamily,'Arial');
  assert.equal(text(cold),sentence);
});

test('K250 transparent, opaque and decorative overlays retain geometry, reading layers and distinct evidence',()=>{
  const d = doc('07'), target = {slideId:'256',shapeId:'3'}, bounds = shape(d,'2').bounds;
  const info = () => read(d,{scope:'layout',page:1}).pptx.overlaps.candidates.find(i=>i.lower==='2'&&i.upper==='3');
  d.apply({kind:'presentation.setShapeTransform',...target,bounds});
  assert.equal(info().reason,'text-on-text');
  assert.ok(info().textRatio>0);
  d.apply({kind:'presentation.setShapeText',...target,paragraphs:[{runs:[{text:''}]}]});
  assert.equal(info().reason,'transparent');
  assert.equal(info().opacity,0);
  d.apply({kind:'presentation.setShapeStyle',...target,fill:{color:'#334455'}});
  assert.equal(info().reason,'opaque-frame');
  assert.equal(info().full,true);
  assert.equal(info().textRatio,0);
  d.apply({kind:'presentation.setShapeDecorative',...target,decorative:true});
  const intent = info();
  assert.equal(intent.reason,'decorative-overlay');
  assert.equal(intent.frameRatio,1);
  assert.ok(intent.upperLayer>intent.lowerLayer);
  assert.equal(intent.basis,'visible-character-boxes');
  assert.deepEqual(intent.upperGroupPath,[]);
});

test('K203 K221 interruption after image decode and inside path scanning cannot poison later previews',async()=>{
  const {renderPage:raster} = await runtime('render/pageRaster.js');
  const d = doc('06'), source = {ast:d.ast(),entries:d.entries(),snapshot:read(d,{}).snapshot};
  const slide = source.ast.presentation.slides[0];
  const original = slide.elements.find(e=>e.type==='image');
  let abort=false, checkpoints=0;
  const entries = new Map(source.entries);
  entries.get = function(id) {
    if (id===original.resourceId) abort=true;
    return Map.prototype.get.call(this,id);
  };
  const signal = {throwIfAborted(){ if(abort && ++checkpoints===1) throw new Error('Image interrupted'); }};
  assert.throws(()=>raster({...source,entries},slide,{width:480},signal),/Image interrupted/);
  assert.equal(renderPage(d,{page:2,width:480}).metadata.failureCount,0);
  assert.equal(renderPage(d,{page:1,width:480}).metadata.failureCount,0);
  const path = {d:'M0 0 '+'L1 1 '.repeat(250001)};
  const complex = {...slide,elements:[{...slide.elements[1],geometry:{paths:[path]}},original]};
  let ticks=0;
  assert.throws(()=>raster(source,complex,{width:480},{throwIfAborted(){ if(++ticks===20) throw new Error('Path interrupted'); }}),/Path interrupted/);
  const limited = raster(source,complex,{width:480}).metadata;
  assert.deepEqual(limited.failures.map(f=>[f.reason,f.shapeId]),[['geometry-budget',complex.elements[0].id]]);
  assert.ok(limited.resources[original.resourceId]);
  assert.equal(d.ast(),source.ast);
  assert.equal(renderPage(d,{page:2,width:480}).metadata.failureCount,0);
});

test('K031 K070 K198 restricted projections and late image, page, thumbnail and selection results fail before publication',()=>{
  const d = open('limited.pptx',bytes('52'),{agentAccess:{comments:false}});
  const query = {scope:'comments',page:1,detail:true};
  assert.throws(()=>read(d,query),/未授权/);
  assert.throws(()=>read(d,{...query,agentAccess:{comments:true}}),/授权/);
  for (const selector of [{scope:'invalid'},{scope:'overview',limit:101},{scope:'resources',partPath:'ppt/presentation.xml'},
    {scope:'overview',password:'ignored'},{view:'presentation-package'}]) assert.throws(()=>read(d,selector));
  const changed = 'Private review text';
  d.apply({kind:'presentation.updateComment',slideId:'256',commentId:'1',authorId:'0',text:changed});
  assert.equal(compare(d).pptx.counts.comments,undefined);
  assert.doesNotMatch(JSON.stringify(compare(d)),/Private review text|Confirm the gauge reference|dataBase64|password|rawXml/);
  const ctrl = new AbortController();
  ctrl.abort();
  assert.throws(()=>d.preview({view:'pptx-agent-ast',selector:query,signal:ctrl.signal}),{name:'AbortError'});
  const p = doc('06'), image = shape(p,'5').resourceId;
  const requests = [
    {view:'pptx-agent-resource',resource:image},
    {view:'pptx-agent-page',selector:{page:1,width:320}},
    {view:'pptx-agent-page',selector:{page:1,width:960}},
    {view:'pptx-agent-ast',selector:heading},
  ];
  assert.throws(()=>p.preview({view:'pptx-agent-resource',resource:'ppt/presentation.xml'}),/图像资源/);
  const delayed = requests.map(request=>({verify:p.projectionGuard(request),result:p.preview(request)}));
  for (const {verify,result} of delayed) verify(result);
  assert.throws(()=>delayed[1].verify(delayed[2].result),/快照或范围/);
  assert.throws(()=>delayed[1].verify(renderPage(p,{page:2,width:320})),/快照或范围/);
  assert.throws(()=>delayed[0].verify({...delayed[0].result,resourceId:'ppt/media/wrong.png'}),/快照或范围/);
  p.apply(replace(text(p),'New title'));
  const expected = p.state();
  const published = requests.map(request=>p.preview(request));
  for (const {verify,result} of delayed.reverse()) assert.throws(()=>verify(result),/快照或范围/);
  assert.equal(published[1].metadata.layoutHash,published[2].metadata.layoutHash);
  assert.equal(published[3].pptx.paragraphs.items[0].text,'New title');
  assert.deepEqual(p.state(),expected);
  const stale = p.projectionGuard(requests[1]);
  p.undo();
  assert.throws(()=>stale(published[1]),/快照或范围/);
  const late = p.projectionGuard(requests[0]), result = p.preview(requests[0]);
  p.close();
  assert.throws(()=>late(result),/快照或范围/);
});

test('K174 K175 independent legacy keys and reopened modern review threads retain their anchors',()=>{
  const d=doc('52'), original=d.ast().presentation.slides[0].comments;
  const xr=open('resolved.pptx',readFileSync(join(fixtures,'comparison-52-resolved-review-thread.pptx')));
  const threads = deck => deck.ast().presentation.slides[1].modernComments;
  const before = threads(xr), closed = before.find(c=>c.status==='resolved');
  const target = {slideId:'257',commentId:closed.id};
  const inspect = deck => {
    const rows = threads(deck);
    assert.equal(rows.length,before.length);
    for (const row of rows) {
      const previous = before.find(c=>c.id===row.id);
      assert.deepEqual(row.anchor,previous.anchor);
      if (row.id===closed.id) {
        assert.equal(row.status,'active');
        assert.equal(row.replies.length,closed.replies.length+1);
        assert.equal(row.replies.at(-1).text,'Reviewed after reopening');
      } else {
        assert.equal(row.text,previous.text);
        assert.equal(row.status,previous.status);
        assert.deepEqual(row.replies.map(c=>c.text),previous.replies.map(c=>c.text));
      }
    }
  };
  withoutArchives(()=>{
    assert.deepEqual(original.map(c=>c.id),['1','1']);
    assert.throws(()=>d.apply({kind:'presentation.deleteComment',slideId:'256',commentId:'1'}),/ambiguous/);
    d.apply({kind:'presentation.updateComment',slideId:'256',commentId:'1',authorId:'0',text:'Check before moving'});
    d.apply({kind:'presentation.deleteComment',slideId:'256',commentId:'1',authorId:'1'});
    d.undo();
    assert.deepEqual(d.ast().presentation.slides[0].comments[1],original[1]);
    d.redo();
    xr.apply({kind:'presentation.updateModernComment',...target,status:'active'});
    xr.apply({kind:'presentation.replyModernComment',...target,authorName:'Reviewer',authorInitials:'RV',
      authorProviderId:'local',authorUserId:'reviewer',text:'Reviewed after reopening',createdAt:'2026-12-14T03:22:00Z'});
    const shapeId=closed.anchor.shapeId;
    xr.apply({kind:'presentation.setShapeText',slideId:'257',shapeId,paragraphs:[{runs:[{text:'New title'}]}]});
    inspect(xr);
    const state=xr.state();
    assert.throws(()=>xr.apply({kind:'presentation.deleteShape',slideId:'257',shapeId}),/批注锚点/);
    assert.deepEqual(xr.state(),state);
  });
  const cold=reopen(d).ast().presentation;
  assert.equal(cold.commentAuthors.length,d.ast().presentation.commentAuthors.length);
  assert.deepEqual(cold.slides[0].comments.map(c=>[c.authorId,c.id,c.text,c.position]),[['0','1','Check before moving',original[0].position]]);
  inspect(reopen(xr));
});

test('K176 10 viewport-only zoom is transient, guide-only patch retains native view settings',()=>{
  const d=doc('10'), initial=d.ast(), view=initial.presentation.viewProperties;
  const guides=[...view.guides,{orientation:'vertical',position:254000}];
  withoutArchives(()=>{
    for(const width of [480,1920,960]) renderPage(d,{page:1,width});
    assert.equal(d.ast(),initial);
    d.apply({kind:'presentation.setViewProperties',guides});
    assert.deepEqual(d.ast().presentation.viewProperties,{...view,guides});
    d.undo();
    assert.deepEqual(d.ast().presentation.viewProperties,view);
    d.redo();
  });
  assert.deepEqual(reopen(d).ast().presentation.viewProperties,{...view,guides});
});

test('K180 K181 delay-only timing edits preserve the ordered tree, copied triggers never affect the original',()=>{
  const parts=unzipSync(bytes('48')), path='ppt/slides/slide5.xml';
  const probe='<p:extLst><p:ext uri="urn:timing:unmanaged"><q:probe xmlns:q="urn:timing:future" n="6"/></p:ext></p:extLst>';
  parts[path]=Buffer.from(Buffer.from(parts[path]).toString().replace('</p:timing>',probe+'</p:timing>'));
  const a=open('future.pptx',zipSync(parts)), b=doc('58');
  const records=(deck,slideId)=>{
    const rows=[], snapshot=read(deck,{}).snapshot;
    for(;;) {
      const page=read(deck,{scope:'timing',slideId,detail:true,snapshot,limit:37,offset:rows.length}).pptx.nodes;
      rows.push(...page.items);
      if(!page.nextOffset) return rows;
    }
  };
  for(const [deck,slideId,position] of [[a,'305',4],[b,'256',0]]) {
    if(deck===b) for(const [shapeId,trigger,preset,extra] of [['5','onClick','fade',{delayMs:60}],
      ['6','shapeClick','motion-path',{triggerShapeId:'4'}],['7','onClick','appear',{paragraphBuild:'p'}]]) {
      deck.apply({kind:'presentation.addAnimation',slideId,shapeId,preset,trigger,...extra});
    }
    const original=records(deck,slideId), first=deck.ast().presentation.slides[position].animations[0];
    const change={kind:'presentation.updateAnimation',slideId,animationId:first.id,delayMs:310};
    withoutArchives(()=>{
      deck.apply(change);
      const changed=records(deck,slideId);
      const oldPaths=new Set(original.map(r=>r.path));
      const added=changed.filter(r=>!oldPaths.has(r.path));
      const source=changed.find(row=>row.effectiveAttributes?.delay?.value==='310');
      assert.ok(source);
      assert.deepEqual(source.effectiveAttributes.delay,{source:'explicit',value:'310'});
      assert.deepEqual(source.attributes.map(attr=>[attr.name.qualifiedName,attr.value]),[['delay','310']]);
      if (deck===a) {
        // The first imported effect has no start condition yet.
        assert.deepEqual(added.map(row=>row.name.qualifiedName),['p:stCondLst','p:cond']);
        assert.equal(source.path,added[0].path+'/p:cond[1]');
        assert.deepEqual(changed.filter(r=>oldPaths.has(r.path)),original);
      } else {
        assert.deepEqual(added,[]);
        const expected=structuredClone(original);
        const condition=expected.find(row=>row.path===source.path);
        assert.deepEqual(condition.effectiveAttributes.delay,{source:'explicit',value:'60'});
        assert.deepEqual(condition.attributes.map(attr=>[attr.name.qualifiedName,attr.value]),[['delay','60']]);
        condition.effectiveAttributes.delay.value='310';
        condition.attributes[0].value='310';
        assert.deepEqual(changed,expected);
      }
      deck.undo();
      assert.deepEqual(records(deck,slideId),original);
      deck.redo();
    });
    const cold=reopen(deck);
    assert.deepEqual(records(cold,slideId),records(deck,slideId));
    assert.equal(cold.ast().presentation.slides[position].animations[0].delayMs,310);
    if(deck===a) assert.equal(records(cold,slideId).filter(n=>n.name.localName==='probe').length,1);
  }
  const d=doc('19'), slideId='256', slide=deck=>deck.ast().presentation.slides[0];
  const pairs=deck=>slide(deck).animations.filter(a=>a.trigger==='shapeClick').map(a=>[a.triggerShapeId,a.targetShapeId]);
  for(const shapeId of ['4','5']) d.apply({kind:'presentation.setShapeLocks',slideId,shapeId,locks:{noGrp:false}});
  d.apply({kind:'presentation.groupShapes',shapeIds:['4','5'],slideId});
  const group=slide(d).elements.find(e=>e.type==='group');
  d.apply({kind:'presentation.duplicateShape',slideId,shapeId:group.id,name:'Isolated click pair'});
  const copy=slide(d).elements.find(e=>e.name==='Isolated click pair').children.map(e=>e.id);
  assert.deepEqual(pairs(d),[['4','5'],copy]);
  assert.deepEqual(pairs(reopen(d)),pairs(d));
  d.apply({kind:'presentation.deleteShape',slideId,shapeId:group.id});
  assert.deepEqual(pairs(reopen(d)),[copy]);
  d.undo();
  assert.deepEqual(pairs(d),[['4','5'],copy]);
});

test('K070 K189 posters share no ownership with source video and off-screen damaged media cannot block the first page',async()=>{
  const {renderPage:raster}=await runtime('render/pageRaster.js');
  const poster = Buffer.from(unzipSync(bytes('06'))['ppt/media/image.png']);
  const extra = readFileSync(join(fixtures,'powerpoint-interop/V015-h264-color-card-poster.pptx'));
  for (const d of [doc('55'),open('V015.pptx',extra)]) {
    const original=shape(d,'90'), video = d.readPreviewResource(original.resourceId).bytes;
    const state=d.state();
    withoutArchives(()=>{
      assert.throws(()=>d.preview({view:'pptx-agent-resource',resource:original.resourceId}),/图像资源/);
      d.apply({kind:'presentation.setMediaPoster',slideId:'256',shapeId:'90',
        poster:{mimeType:'image/png',dataBase64:poster.toString('base64')}});
      assert.deepEqual(d.readPreviewResource(shape(d,'90').posterResourceId).bytes,poster);
      d.undo();
      assert.equal(shape(d,'90').posterResourceId,original.posterResourceId);
      d.redo();
      assert.ok(d.state().revision>state.revision);
    });
    const cold=reopen(d);
    assert.deepEqual(cold.readPreviewResource(shape(cold,'90').resourceId).bytes,video);
    assert.deepEqual(cold.readPreviewResource(shape(cold,'90').posterResourceId).bytes,poster);
  }
  const parts=unzipSync(bytes('59')), video='ppt/media/inspection-original.mp4';
  const blob=new Uint8Array(8*1024*1024);
  assert.ok(parts[video]);
  parts[video]=blob;
  const damaged=open('damaged-media.pptx',zipSync(parts));
  const ast=damaged.ast(), entries=new Map(damaged.entries()), requests=[];
  entries.get = function(id) {requests.push(id); return Map.prototype.get.call(this,id)};
  withoutArchives(()=>{
    assert.ok(read(damaged,{scope:'overview'}).pptx.slides.total>=3);
    const source={ast,entries,snapshot:read(damaged,{}).snapshot};
    for (const i of [0,2]) raster(source,ast.presentation.slides[i],{width:320});
    assert.equal(requests.some(id=>/\.(?:mp4|avi|wav)$/iu.test(id)),false);
    damaged.apply({kind:'presentation.setShapeName',slideId:'256',shapeId:'4',name:'Keep legacy video'});
  });
  const after=reopen(damaged);
  assert.deepEqual(after.entries().get(video),Buffer.from(blob));
  for (const id of ['4','5']) {
    const el=shape(after,id);
    for (const part of [el.resourceId,el.posterResourceId]) assert.deepEqual(after.entries().get(part),Buffer.from(parts[part]));
  }
});

test('K183 K185 K187 manual and automatic events have stable logical times, independent occurrences and paragraph steps',async()=>{
  const {pptxEffectTimeline,pptxAdvanceClock,pptxAdvanceSettings,pptxSlideSchedule} = await from('pptx-shared','pptx-timeline.js');
  const d=doc('55'), first=d.ast().presentation.slides[0].transition, second=d.ast().presentation.slides[1].transition;
  const advance=read(d,{scope:'timing',page:2,detail:true}).pptx.advance;
  assert.deepEqual(advance,{click:true,auto:true,delay:3500,origin:'slide-entry',disabled:false});
  assert.equal(pptxAdvanceSettings(first,true).auto,false);
  assert.equal(pptxAdvanceSettings(second,false).disabled,true);
  const simulate = (fps,manual) => {
    let now=0,count=0,id=0;
    const events=new Map(), stale=[];
    const clock=pptxAdvanceClock({now:()=>now,
      set:(fire,delay)=>{events.set(++id,{fire,at:now+delay}); stale.push(fire);return id},clear:id=>events.delete(id)});
    const frame=end=>{
      while(now<end) {
        now=Math.min(end,now+1000/fps);
        for(const [key,item] of [...events]) if(item.at<=now) {events.delete(key); item.fire()}
      }
    };
    const jump=()=>{count++;clock.enter(first,true,jump)};
    clock.enter(second,true,jump);
    frame(500);
    clock.pause();
    frame(5500);
    assert.equal(count,0);
    clock.resume();
    frame(8499);
    assert.equal(count,0);
    if(manual) jump();
    frame(8500);
    for(const fire of stale) fire();
    assert.equal(count,1);
    assert.equal(events.size,0);
    clock.enter({...second,advanceAfterMs:0},true,jump);
    assert.equal(events.get(id).at,now);
    frame(8700);
    clock.cancel();
    return count;
  };
  for (const manual of [true,false]) for(const rate of [24,60]) assert.equal(simulate(rate,manual),2);
  const effects=[
    {trigger:'onClick',durationMs:200,delayMs:100},
    {trigger:'withPrevious',durationMs:80,delayMs:20,autoReverse:true,repeatTimes:2},
    {trigger:'shapeClick',triggerShapeId:'4',durationMs:500,delayMs:15},
    {trigger:'afterPrevious',durationMs:125,delayMs:40},
    {trigger:'shapeClick',triggerShapeId:'4',sequenceTrigger:'afterPrevious',durationMs:100},
    {trigger:'mediaBookmark',mediaBookmarkTrigger:{mediaShapeId:'91',bookmarkName:'gate'},durationMs:40},
    {trigger:'onClick',durationMs:50},
  ];
  const intervals=pptxEffectTimeline(effects).map(c=>[c.branch,c.start,c.end]);
  assert.deepEqual(intervals,[['click:1',100,300],['click:1',120,440],['trigger:4',15,515],
    ['click:1',480,605],['trigger:4',515,615],['bookmark:91:gate',0,40],['click:2',0,50]]);
  const paragraphs=doc('58'), target={slideId:'256',shapeId:'7'};
  paragraphs.apply({kind:'presentation.setShapeText',...target,paragraphs:['First','Second','Third'].map(text=>({runs:[{text}]}))});
  paragraphs.apply({kind:'presentation.addAnimation',...target,preset:'appear',trigger:'onClick',paragraphBuild:'p'});
  const steps=deck=>read(deck,{scope:'timing',detail:true,page:1}).pptx.schedule.items.map(c=>[c.shapeId,c.paragraph,c.branch]);
  assert.deepEqual(steps(paragraphs),[['7',0,'click:1'],['7',1,'click:2'],['7',2,'click:3']]);
  paragraphs.apply(replace('Second','Revised middle'));
  assert.deepEqual(steps(reopen(paragraphs)),steps(paragraphs));
  const shape=paragraphs.ast().presentation.slides[0];
  const noText=pptxSlideSchedule({...shape,elements:[{id:'7'}]});
  assert.equal(noText[0].warning,'missing-paragraph');
  assert.equal(noText[0].enabled,false);
});

test('P068 | continue after a page number or date without editing the field itself', () => {
  const target = { slideId: '256', shapeId: '6' };
  const runs = d => shape(d, '6').textBody.paragraphs[0].runs;
  for (const token of [{kind:'slideNumber'}, {kind:'date',text:'02/28/2026'}]) {
    const d = doc('21');
    try {
      const field = withoutArchives(() => {
        const count = runs(d).length;
        d.apply({kind:'presentation.insertTextToken', ...target, token});
        assert.equal(runs(d).length, count + 1);
        const field = runs(d).at(-1);
        assert.ok(field.fieldId && field.text);
        const append = { paragraphIndex:0, runIndex:count, expected:field.text, afterField:field.fieldId, text:' next 𐐷' };
        const write = (...replacements) => d.apply({kind:'presentation.setShapeTextCharacters', ...target, replacements});
        const state = d.state(), before = d.ast();
        for (const change of [{afterField:undefined}, {afterField:'stale'}, {expected:'stale'},
          {runIndex:0}, {text:''}, {text:'\u0301'}, {text:'\n'}, {paragraphProperties:{level:1}}]) {
          assert.throws(() => write({...append, ...change}));
        }
        assert.throws(() => write(append, append));
        assert.equal(d.ast(), before);
        assert.deepEqual(d.state(), state);
        write(append);
        assert.throws(() => write(append));
        assert.deepEqual(runs(d).at(-2), field);
        assert.equal(runs(d).at(-1).fieldId, undefined);
        assert.equal(runs(d).at(-1).text, append.text);
        d.undo();
        assert.deepEqual(runs(d).at(-1), field);
        d.redo();
        return field;
      });
      for (const mode of ['full','incremental']) {
        const cold = reopen(d, mode);
        try {
          assert.deepEqual(runs(cold).at(-2), field);
          assert.equal(runs(cold).at(-1).fontFamily, field.fontFamily);
          assert.equal(runs(cold).at(-1).text, ' next 𐐷');
          assert.equal(runs(cold).at(-1).fieldId, undefined);
        } finally { cold.close(); }
      }
    } finally { d.close(); }
  }
});

test('K100 K101 K113 paragraph boundaries keep numbering, hanging indents and native restart values',()=>{
  const d=doc('22'), target={slideId:'256',shapeId:'6'};
  const change=(kind,start,end=start)=>({kind:'presentation.insertTextToken',...target,token:{kind},range:{start,end}});
  const lines=deck=>textMetrics(deck,1,'6').lines;
  const markers=deck=>lines(deck).filter(l=>l.marker).map(l=>l.marker);
  const paragraphs=deck=>shape(deck,'6').textBody.paragraphs;
  const original=paragraphs(d);
  const revise=(startAt,range)=>({kind:'presentation.setParagraphProperties',...target,range,
    properties:{bullet:{kind:'number',type:'arabicPeriod',startAt},marginLeft:12,indent:-12}});
  withoutArchives(()=>{
    d.apply(revise(3,{start:16,end:21}));
    d.apply(change('paragraphBreak',21));
    assert.deepEqual(markers(d),['3.','3.','4.','7.']);
    assert.deepEqual(paragraphs(d).slice(1,3).map(p=>[p.level,p.marginLeft,p.indent]),[[0,12,-12],[0,12,-12]]);
    assert.equal(paragraphs(d)[2].bullet.explicitStart,undefined);
    d.apply({kind:'presentation.setParagraphProperties',...target,range:{start:22,end:26},properties:{level:1}});
    assert.equal(paragraphs(d)[2].level,1);
    d.undo();
    assert.deepEqual(markers(d),['3.','3.','4.','7.']);
    assert.throws(()=>d.apply(change('joinParagraph',21,23)),/boundary/);
    d.apply(change('joinParagraph',21,22));
    assert.deepEqual(paragraphs(d).map(p=>p.text),original.map(p=>p.text));
    assert.deepEqual(markers(d),['3.','3.','7.']);
  });
  const cold=reopen(d);
  cold.apply(change('paragraphBreak',21));
  assert.deepEqual(markers(cold),['3.','3.','4.','7.']);
  cold.undo();
  cold.apply(revise(9));
  cold.apply({kind:'presentation.setShapeTransform',...target,bounds:{...shape(cold,'6').bounds,width:1350000,height:4600000}});
  assert.deepEqual(markers(cold),['9.','10.','11.']);
  for(const paragraph of [0,1]) {
    const wrapped=lines(cold).filter(line=>line.paragraph===paragraph);
    assert.ok(wrapped.length>1);
    assert.equal(new Set(wrapped.map(line=>line.bounds.x)).size,1);
  }
});

test('K102 clearing a title range resumes the master cascade without resetting adjacent runs or paragraph geometry',()=>{
  const d=doc('17'), target={slideId:'256',shapeId:'2',range:{start:0,end:4}}, before=shape(d,'2');
  const check=deck=>{
    const current=shape(deck,'2');
    assert.deepEqual(current.bounds,before.bounds);
    assert.equal(current.text,before.text);
    const para=current.textBody.paragraphs[0];
    assert.equal(para.alignment,before.textBody.paragraphs[0].alignment);
    assert.equal(para.runs[0].spacing,undefined);
    assert.equal(para.runs[0].bold,undefined);
    assert.equal(para.runs[1].bold,true);
    assert.equal(para.runs[1].fontSize,34);
    const item=read(deck,{scope:'styles',page:1}).pptx.runs.items.find(r=>r.shapeId==='2');
    assert.equal(item.sources.fontSize,'masterStyle.level1');
    assert.equal(item.effective.fontSize,44);
  };
  withoutArchives(()=>{
    d.apply({kind:'presentation.formatTextRange',...target,style:{bold:true,spacing:1.5}});
    assert.equal(shape(d,'2').textBody.paragraphs[0].runs[0].spacing,1.5);
    d.apply({kind:'presentation.clearTextFormatting',...target});
    check(d);
    d.undo();
    assert.equal(shape(d,'2').textBody.paragraphs[0].runs[0].spacing,1.5);
    d.redo();
  });
  check(reopen(d));
});

test('K103 moving a slide refreshes its native page-number field only, retaining its identity and unknown neighbouring fields',()=>{
  const d=doc('07'), slideId='256';
  d.apply({kind:'presentation.setSlideFooter',slideId,showNumber:true});
  const number=deck=>deck.ast().presentation.slides.find(s=>s.id===slideId).elements.find(e=>e.placeholder?.type==='sldNum');
  const id=number(d).textBody.paragraphs[0].runs[0].fieldId;
  const parts=unzipSync(d.serialize()), path='ppt/slides/slide1.xml';
  const xml=Buffer.from(parts[path]).toString();
  const extra='<a:r><a:t> 1 </a:t></a:r><a:fld id="{11111111-1111-1111-1111-111111111111}" type="custom-X"><a:t>Keep</a:t></a:fld>';
  parts[path]=Buffer.from(xml.replace('</a:fld>','</a:fld>'+extra));
  const deck=open('numbers.pptx',zipSync(parts));
  const value=(session,page)=>{
    const field=number(session);
    assert.equal(field.text,page+' 1 Keep');
    assert.equal(field.textBody.paragraphs[0].runs[0].fieldId,id);
    assert.equal(field.textBody.paragraphs[0].runs[2].fieldType,'custom-X');
    const value=read(session,{scope:'text',slideId,shapeId:field.id}).pptx.paragraphs.items[0].text;
    assert.equal(value,field.text);
  };
  withoutArchives(()=>{
    value(deck,1);
    deck.apply({kind:'presentation.moveSlide',slideId,position:1});
    value(deck,2);
    deck.undo();
    value(deck,1);
    deck.redo();
    deck.apply(replace(original,'Other text updated'));
  });
  const cold=reopen(deck);
  value(cold,2);
  cold.apply({kind:'presentation.moveSlide',slideId,position:0});
  value(reopen(cold),1);
});

test('K105 12 and 13 length-changing replacement visits each editable hit once, preserves cached fields, rolls back in one step',()=>{
  for (const n of ['12','13']) {
    const d=doc(n), replacement='Calibration extended', search='Calibration';
    const matches=(deck,query)=>read(deck,{scope:'search',query,limit:100}).pptx.matches.items;
    const original=matches(d,search);
    const run=()=>{
      const results=matches(d,replacement);
      assert.equal(results.length,4);
      assert.equal(results[0].page,1);
      assert.equal(results.at(-1).target,'cell');
      assert.equal(matches(d,replacement+' extended').length,0);
      if(n==='13') {
        assert.match(shape(d,'3').text,/Before Calibration extended \/ Calibration extended after/);
        assert.match(shape(d,'3').text,/Calibration cached field/);
      }
    };
    withoutArchives(()=>{
      d.apply(replace(search,replacement));
      assert.ok(matches(d,replacement).every(m=>m.slideId==='256'));
      assert.deepEqual(matches(d,search).filter(m=>m.page!==1),original.filter(m=>m.page!==1));
      d.undo();
      d.apply({kind:'presentation.replaceText',search,replacement});
      run();
      d.undo();
      assert.deepEqual(matches(d,search),original);
      d.redo();
      run();
    });
    assert.equal(matches(reopen(d),replacement).length,4);
  }
});

test('K105 57 selects notes from a versioned search, can edit only notes or cells, and keeps other parts byte-identical',()=>{
  const d=doc('57');
  const matches=(doc,query)=>read(doc,{scope:'search',query,limit:100}).pptx.matches.items;
  const search='briefing', replacement='extended briefing';
  const notes=matches(d,search).filter(m=>m.target==='notes');
  assert.ok(notes.length>1);
  const {slideId,target,offset,length}=notes.at(-1);
  const exact={kind:'presentation.replaceTextMatch',slideId,target,offset,length,search,replacement};
  withoutArchives(()=>{
    d.apply({kind:'presentation.replaceText',search,replacement});
    assert.equal(matches(d,replacement).filter(m=>m.target==='notes').length,0);
    d.apply(exact);
    assert.deepEqual(matches(d,replacement).filter(m=>m.target==='notes').map(m=>m.slideId),[slideId]);
    assert.throws(()=>d.apply(exact));
    d.undo();
    assert.deepEqual(matches(d,search).filter(m=>m.target==='notes'),notes);
    d.apply({kind:'presentation.replaceText',search,replacement,targets:['notes']});
    assert.equal(matches(d,replacement).filter(m=>m.target==='notes').length,notes.length);
  });
  const cold=reopen(d);
  assert.equal(matches(cold,replacement).filter(m=>m.target==='notes').length,notes.length);
  const table=doc('13');
  const before=shape(table,'3').text;
  table.apply({kind:'presentation.replaceText',search:'Calibration',replacement:'Corrected',targets:['cell']});
  assert.equal(shape(table,'3').text,before);
  assert.ok(matches(reopen(table),'Corrected').some(m=>m.target==='cell'));
  const original=unzipSync(bytes('57'));
  const changed=doc('57');
  changed.apply(exact);
  const saved=unzipSync(changed.serialize());
  assert.deepEqual(Object.keys(original).filter(key=>!Buffer.from(original[key]).equals(saved[key])),
    [changed.ast().presentation.slides.find(s=>s.id===slideId).notes.partPath]);
});

const comparePair=(a,b,options={})=>a.compare({scope:'comparison',against:{id:'other'},limit:100,...options},false,b).pptx;
const fromParts = (n,fn)=>{const p=unzipSync(bytes(n));fn(p);return open(n+'.pptx',zipSync(p));};
test('K268 K269 native lineage, duplicate confirmations, identical typefaces from different sources and one aggregate per theme',()=>{
  const original=doc('07');
  const deck=doc('07');
  deck.apply({kind:'presentation.duplicateSlide',slideId:'256'});
  assert.equal(comparePair(deck,original).counts['slide-added'],1);
  const ambiguous=comparePair(reopen(deck),original).differences.items.find(x=>x.kind==='slide-ambiguous');
  assert.ok(ambiguous.requiresConfirmation);
  assert.equal(ambiguous.after.length,2);
  const previous=doc('17');
  const inherited=fromParts('17',p=>{
    const path='ppt/slides/slide1.xml';
    p[path]=Buffer.from(Buffer.from(p[path]).toString().replace('<a:latin typeface="+mj-lt"/>',''));
  });
  withoutArchives(()=>{
    const change=comparePair(inherited,previous).differences.items.find(x=>x.kind==='run-style');
    assert.equal(change.before.effective.resolvedFontFamily,change.after.effective.resolvedFontFamily);
    assert.equal(change.before.sources.fontFamily,'run');
    assert.match(change.after.sources.fontFamily,/masterStyle/);
    assert.deepEqual(comparePair(inherited,previous,{ignoreStyles:true}).counts,{});
    const slide=previous.ast().presentation.slides[0];
    previous.apply({kind:'presentation.setSlideMasterFonts',masterPartPath:slide.master.partPath,fonts:{majorLatin:'Georgia'}});
    const result=compare(previous).pptx;
    assert.equal(result.counts.theme,1);
    assert.equal(result.counts['theme-impact'],1);
    assert.ok(result.differences.items.find(x=>x.kind==='theme-impact').after.count>1);
    assert.deepEqual(compare(previous,{ignoreStyles:true}).pptx.counts,{});
    const target={slideId:slide.id,shapeId:slide.elements[0].id};
    const resolved=compare(previous,target).pptx.differences.items.find(x=>x.kind==='run-style');
    assert.equal(resolved.after.effective.resolvedFontFamily,'Georgia');
    previous.apply({kind:'presentation.formatTextRange',...target,style:{bold:false}});
    assert.ok(compare(previous,target).pptx.differences.items.some(x=>x.kind==='run-style'&&x.after.effective.bold===false));
    assert.deepEqual(compare(previous,{ignoreStyles:true}).pptx.counts,{});
  });
});

test('K270 K271 digest changes vs relocation, link declarations, chart cell references and opaque metadata on two independent source ASTs',()=>{
  const original=doc('06'), vectors=doc('25'), charts=doc('31');
  const rename=fromParts('06',p=>{
    const k='ppt/slides/_rels/slide1.xml.rels';
    p[k]=Buffer.from(Buffer.from(p[k]).toString().replace('media/image.png','media/renamed.png'));
    p['ppt/media/renamed.png']=p['ppt/media/image.png'];
    delete p['ppt/media/image.png'];
  });
  const image=fromParts('06',p=>{p['ppt/media/image.png']=unzipSync(bytes('25'))['ppt/media/route-fallback.png']});
  const url=fromParts('25',p=>{
    const k='ppt/slides/_rels/slide1.xml.rels';
    p[k]=Buffer.from(Buffer.from(p[k]).toString().replace('record-17.png','unopened-19.png'));
  });
  const change=fromParts('31',p=>{
    const k='ppt/charts/chart1.xml';
    p[k]=Buffer.from(Buffer.from(p[k]).toString().replace('$B$2:$B$4','$D$2:$D$4'));
  });
  const input=readFileSync(join(fixtures,'comparison-36-opaque-mce-lexicals.pptx'));
  const originalOpaque=open('reference.pptx',input), p=unzipSync(input), k='package/hall/inspection.xml';
  p[k]=Buffer.from(Buffer.from(p[k]).toString().replace('signed-code-B17','private-receipt-343'));
  const opaque=open('proposed.pptx',zipSync(p));
  withoutArchives(()=>{
    assert.deepEqual(comparePair(rename,original).counts,{'resource-path':1});
    assert.deepEqual(comparePair(image,original).counts,{'resource-content':1});
    const ext=comparePair(url,vectors).differences.items.find(x=>x.field==='pictureSources.link');
    assert.ok(ext.after.endsWith('unopened-19.png'));
    const result=comparePair(change,charts).differences.items;
    assert.ok(result.some(x=>x.kind==='chart-source'&&x.role==='values'&&x.after.formula.endsWith('$D$2:$D$4')));
    assert.ok(!result.some(x=>x.field==='values'));
    const all=comparePair(opaque,originalOpaque).differences.items;
    const receipt=all.find(x=>x.kind==='extension'&&x.name==='q:receipt');
    assert.equal(receipt.shapeId,'2');
    assert.notEqual(receipt.before,receipt.after);
    assert.ok(!JSON.stringify(all).includes('private-receipt-343'));
  });
});

test('K094 42 auxiliary paper has its own master identities, size and layout; normal pages keep typography and geometry',()=>{
  const d=doc('42');
  const aux=deck=>read(deck,{scope:'auxiliary-master'}).pptx;
  const {masters,paperSize}=aux(d);
  assert.deepEqual(masters.items.map(m=>m.kind),['notes','handout']);
  const masterPartPath=masters.items[1].masterPartPath;
  const size={width:paperSize.height,height:paperSize.width};
  const ordinary=deck=>{
    const {slideSize,slides}=deck.ast().presentation;
    return {slideSize,slides:slides.map(s=>[s.id,s.theme.fonts,s.elements.map(el=>[el.id,el.bounds,el.textBody?.paragraphs.map(p=>p.runs.map(r=>[r.fontFamily,r.fontSize]))])])};
  };
  const before=ordinary(d);
  const image=()=>renderPage(d,{page:1,width:480}).metadata;
  const initial=image();
  withoutArchives(()=>{
    d.apply({kind:'presentation.setHandoutPaper',masterPartPath,...size});
    assert.deepEqual(aux(d).paperSize,size);
    assert.deepEqual(ordinary(d),before);
    assert.equal(aux(d).masters.items[1].printLayout.count,3);
    assert.deepEqual(image().layoutHash,initial.layoutHash);
    d.undo();
    assert.deepEqual(aux(d).paperSize,paperSize);
    d.redo();
  });
  const cold=reopen(d);
  assert.deepEqual(aux(cold).paperSize,size);
  assert.deepEqual(ordinary(cold),before);
});

test('K140 69 image-only source remains independent of an OCR draft and refuses stale or cross-slide recognition',async()=>{
  const { sha256Hex }=await from('document','metadata/sha256.js');
  const d=doc('69'),resourceId=shape(d,'5').resourceId;
  const {bytes:source,revision}=d.preview({view:'pptx-agent-resource',resource:resourceId});
  const command={kind:'presentation.addTextShape',slideId:'256',
    fromPicture:{shapeId:'5',resourceId,sourceHash:sha256Hex(source)},
    bounds:{x:75000,y:77000,width:3200000,height:950000},paragraphs:[{runs:[{text:'Reviewed picture caption'}]}]};
  const check=deck=>read(deck,{scope:'slide',page:1}).pptx.shapes.items.map(s=>s.type);
  withoutArchives(()=>{
    const before=d.state();
    assert.deepEqual(check(d),['image']);
    d.preflight(command,{baseRevision:revision});
    assert.deepEqual(d.state(),before);
    assert.throws(()=>d.apply({...command,slideId:'257'}),/图片已修改/);
    d.apply({kind:'presentation.replaceImage',slideId:'256',shapeId:'5',imageResourceId:shape(d,'5',1).resourceId});
    assert.throws(()=>d.apply(command),/图片已修改/);
    assert.deepEqual(check(d),['image']);
    d.undo();
    assert.throws(()=>d.apply(command,{baseRevision:revision}),/stale/u);
    d.apply(command);
    assert.deepEqual(check(d),['image','shape']);
    d.undo();
    assert.deepEqual(check(d),['image']);
    d.redo();
  });
  const cold=reopen(d);
  assert.deepEqual(check(cold),['image','shape']);
  assert.equal(cold.ast().presentation.slides[0].elements[1].text,command.paragraphs[0].runs[0].text);
  assert.equal(sha256Hex(cold.preview({view:'pptx-agent-resource',resource:resourceId}).bytes),command.fromPicture.sourceHash);
});

test('K256 K257 generated pages retain their live master binding, constraints refuse unfit titles without changing geometry',()=>{
  const d=doc('17');
  const proposal=titles=>plan(d,'fill-template',{page:1,requiredShapeIds:['2'],pages:titles.map(text=>({bindings:[{shapeId:'2',text}]})),
    constraints:{minFontSize:18,maxLines:1,minScale:.85}});
  const source=d.ast(), masterPartPath=source.presentation.slides[0].master.partPath;
  const verify=deck=>{
    const pages=deck.ast().presentation.slides.slice(0,3);
    assert.deepEqual(pages.map(p=>p.elements[0].text),['Arrival checks','Briefing A','Briefing B']);
    for(const page of pages){
      assert.equal(page.theme.fonts.majorLatin,'Georgia');
      const run=page.elements[0].textBody.paragraphs[0].runs[0];
      assert.equal(run.fontFamily,'+mj-lt');
      assert.equal(run.resolvedFontFamily,'Georgia');
      assert.deepEqual(page.elements[0].bounds,source.presentation.slides[0].elements[0].bounds);
    }
  };
  withoutArchives(()=>{
    assert.throws(()=>proposal(['valid','  ']),/必填/);
    assert.throws(()=>plan(d,'fill-template',{page:1,requiredShapeIds:['4'],pages:[{bindings:[{shapeId:'2',text:'A'}]}]}),/必填/);
    const refused=proposal(['valid','Long title '.repeat(50)]);
    assert.ok(refused.conflicts.some(c=>c.reason==='line-count'&&c.alternatives.includes('continue-on-next-slide')));
    assert.equal(refused.command,undefined);
    assert.equal(d.ast(),source);
    const p=proposal(['Briefing A','Briefing B']);
    d.apply(p.command);
    const before=d.ast();
    d.apply({kind:'presentation.setSlideMasterFonts',masterPartPath,fonts:{majorLatin:'Georgia'}});
    verify(d);
    d.undo();assert.equal(d.ast(),before);
    d.redo();verify(d);
  });
  verify(reopen(d));
});

test('K258 native paragraph and row heights, cancellation, numbered continuations and indivisible content',()=>{
  const d=doc('17'),table=doc('07');
  const paragraphs=shape(d,'4').textBody.paragraphs;
  const before=d.ast();
  const check=deck=>{
    const pages=deck.ast().presentation.slides;
    assert.equal(pages.length,before.presentation.slides.length+1);
    for (const [i,p] of paragraphs.entries()) {
      assert.deepEqual(shape(deck,'4',i).textBody.paragraphs.map(q=>q.text),[p.text]);
      assert.equal(shape(deck,'4',i).textBody.paragraphs[0].runs[0].fontSize,p.runs[0].fontSize);
      assert.equal(shape(deck,'2',i).text,shape(deck,'2').text);
    }
  };
  withoutArchives(()=>{
    const text={shapeId:'4',page:1};
    const rejected=plan(d,'split-text',{...text,maxHeight:1000});
    assert.equal(rejected.wouldChange,false);
    assert.equal(rejected.conflicts[0].paragraph,0);
    const proposal=plan(d,'split-text',{...text,maxLines:1});
    assert.equal(d.ast(),before);
    assert.equal(proposal.policy.notes,'repeat');
    assert.equal(proposal.pages.length,2);
    d.apply(proposal.command);
    check(d);
    d.undo();assert.equal(d.ast(),before);
    d.redo();
    const row=shape(table,'5').rows[0].height;
    const broken=plan(table,'split-table',{...tableTarget,maxHeight:row});
    assert.equal(broken.wouldChange,false);
    assert.equal(broken.conflicts[0].minimumHeight,row*2);
    const continuation=plan(table,'split-table',{...tableTarget,maxHeight:row*3});
    assert.deepEqual(continuation.pages.map(p=>p.height),[row*3,row*3]);
    table.apply(continuation.command);
    assert.equal(shape(table,'5',1).rows[0].cells[0].text,'Station');
    d.undo();
    d.apply({kind:'presentation.addAnimation',...text,slideId:'256',preset:'fade',trigger:'onClick'});
    assert.equal(plan(d,'split-text',{...text,maxLines:1}).conflicts[0].reason,'timing-targets');
    d.undo();
    d.apply(plan(d,'split-text',{...text,maxLines:1}).command);
  });
  check(reopen(d));
  const list=doc('17');
  const numbered={kind:'presentation.setShapeText',slideId:'256',shapeId:'4',
    paragraphs:['North','Center','South'].map((text,i)=>({bullet:{kind:'number',type:'arabicPeriod',...(i===0?{startAt:9}:{})},runs:[{text}]}))};
  list.apply(numbered);
  const planList=plan(list,'split-text',{page:1,shapeId:'4',maxLines:2});
  list.apply(planList.command);
  assert.equal(shape(reopen(list),'4',1).textBody.paragraphs[0].bullet.startAt,11);
});

function deliveryPlan(d, selection) {
  return withoutArchives(() => d.preview({view:'presentation-delivery-plan',selection}));
}
function delivery(d, selection, plan = deliveryPlan(d,selection)) {
  const output = d.preview({view:'presentation-export-copy',selection,confirmation:plan.confirmation});
  assert.equal(output.revision,d.state().revision);
  assert.match(output.name,/-交付副本\.pptx$/u);
  const archive = Buffer.from(output.base64,'base64');
  return { parts:unzipSync(archive), copy:open(output.name,archive) };
}
test('P083 P085 | export conventional package paths without changing the working document', async () => {
  const selection = ['conventionalPaths'];
  const { planConventionalPaths } = await runtime('ast/conventionalPaths.js');
  const original = doc('36').ast().source;
  const block = planConventionalPaths({
    ...original, parts: [...original.parts, {partPath: 'ppt/presentation.xml'}],
    relationshipSets: [{sourcePart: original.presentationPart, relationships: [{targetMode: 'External', target: 'relative/notice.xlsx'}]}],
  }, []);
  assert.equal(block.blockers.length, 1);
  assert.match(block.blockers[0], /已存在/u);
  const relative = planConventionalPaths({
    ...original, relationshipSets: [{sourcePart: original.presentationPart, relationships: [{targetMode:'External',target:'relative/notice.xlsx'}]}],
  }, []);
  assert.match(relative.blockers[0], /外部相对地址/u);
  let baseline;
  for (const n of ['36','38']) {
    const d = doc(n), source = d.ast().source;
    const before = d.state(), original = d.serialize(), plan = astOnly(() => deliveryPlan(d,selection));
    assert.deepEqual(plan.blockers, []);
    assert.deepEqual(plan.impact.conventionalPaths, [
      'package/dispatch.xml → ppt/presentation.xml',
      'package/hall/inspection.xml → ppt/slides/slide1.xml',
      'ppt/media/DECK%20detail.png → ppt/media/image1.png',
    ]);
    const { parts, copy } = delivery(d, selection, plan);
    assert.equal(copy.ast().source.presentationPart, 'ppt/presentation.xml');
    assert.deepEqual(copy.ast().presentation.slides.map(s=>s.partPath), ['ppt/slides/slide1.xml','ppt/slides/slide2.xml']);
    const next = copy.ast().source;
    const numericNodes = session => session.ast().presentation.slides.map(s=>[s.id,s.elements.map(el=>[el.id,el.type])]);
    assert.deepEqual(numericNodes(d),numericNodes(copy));
    const rename = new Map(plan.impact.conventionalPaths.map(s=>s.split(' → ')));
    const links = (src, remap) => src.relationshipSets.flatMap(set=>set.relationships.map(r=>JSON.stringify([
      remap.get(set.sourcePart) ?? set.sourcePart, r.id, r.type, r.targetMode,
      r.targetMode === 'External' ? r.target : remap.get(r.resolvedTarget) ?? r.resolvedTarget,
    ]))).sort();
    assert.deepEqual(links(source,rename),links(next,new Map()));
    const first = unzipSync(original);
    const head = 'package/hall/inspection.xml';
    const xml = n==='36' ? first[head] : Buffer.concat([first[head + '/[0].piece'],first[head + '/[1].last.piece']]);
    assert.deepEqual(Buffer.from(parts['ppt/slides/slide1.xml']),Buffer.from(xml));
    assert.deepEqual(parts['ppt/presentation.xml'],first['package/dispatch.xml']);
    assert.deepEqual(parts['ppt/media/image1.png'],first['ppt/media/DECK%20detail.png']);
    assert.deepEqual(parts['package/sensors/receipt.bin'],first['package/sensors/receipt.bin']);
    assert.deepEqual(Object.keys(parts).filter(name=>name.endsWith('.piece')), []);
    if (baseline) assert.deepEqual(parts,baseline);
    baseline=parts;
    assert.deepEqual(d.state(),before);
    assert.deepEqual(d.serialize(),original);
    const id = d.ast().presentation.slides[0].id;
    astOnly(()=>d.apply({kind:'presentation.setSlideHidden',slideId:id,hidden:true}));
    assert.throws(()=>delivery(d,selection,plan),/重新检查/u);
    const dirty = delivery(d,selection).copy;
    assert.equal(dirty.ast().presentation.slides[0].hidden,true);
    assert.equal(d.state().dirty,true);
    d.undo();
    assert.deepEqual(d.serialize(),original);
  }
});

test('K276 52 delivery removes both comment models, notes, named properties and hyperlink relationships only in a separately compiled copy',()=>{
  const d = doc('52'), selection = ['comments','notes','personalProperties','externalLinks'];
  const initial = text(d), expired = deliveryPlan(d,selection);
  d.apply(replace(initial,'未保存的修订'));
  const plan = deliveryPlan(d,selection);
  assert.equal(plan.impact.comments,5);
  assert.equal(plan.impact.notes,2);
  assert.equal(plan.impact.externalLinks,1);
  assert.deepEqual(plan.impact.personalProperties,['creator','lastModifiedBy']);
  assert.throws(()=>delivery(d,selection,expired),/重新检查/u);
  assert.throws(()=>delivery(d,['comments'],plan),/重新检查/u);
  const before = d.serialize(), state = d.state(), root = d.ast(), compilation = d.lastCompilation();
  const {parts,copy} = delivery(d,selection,plan);
  assert.equal(text(copy),'未保存的修订');
  assert.deepEqual(Object.keys(parts).filter(k=>/\/(?:comments|authors|notesSlides)\/|review-roster/u.test(k)),[]);
  for (const [part,source] of Object.entries(parts)) if (/\.(xml|rels)$/u.test(part)) {
    assert.doesNotMatch(Buffer.from(source).toString(),/commentRel|rSlideReview|\/relationships\/hyperlink|hlinkClick|lastModifiedBy|dc:creator|Walnut Exporter<\/dc:creator>|<p:extLst><\/p:extLst>/u,part);
  }
  assert.ok(copy.ast().presentation.slides.every(s=>!s.notes?.text && !s.comments.length && !s.modernComments.length));
  assert.equal(d.ast(),root);
  assert.deepEqual(d.lastCompilation(),compilation);
  assert.deepEqual(d.state(),state);
  assert.deepEqual(d.serialize(),before);
  assert.ok(state.dirty);
  d.undo();
  assert.equal(text(d),initial);
  assert.deepEqual(d.serialize(),bytes('52'));
  d.redo();
  assert.equal(text(d),'未保存的修订');
  assert.throws(()=>delivery(d,selection,plan),/重新检查/u);
  const partial = delivery(d,['personalProperties']);
  assert.ok(partial.parts['ppt/comments/thread1.xml']);
  assert.ok(partial.parts['ppt/notesSlides/notesSlide1.xml']);
  assert.equal(deliveryPlan(partial.copy,['externalLinks']).impact.externalLinks,1);
});
test('K276 05/23/25 hidden pages, cropped pixels, shared originals and external dependencies are handled independently',()=>{
  const d=doc('05'), hidden=delivery(d,['hiddenSlides']);
  assert.equal(d.ast().presentation.slides.length,5);
  assert.deepEqual(hidden.copy.ast().presentation.slides.map(s=>s.id),d.ast().presentation.slides.filter(s=>!s.hidden).map(s=>s.id));
  assert.equal(hidden.copy.ast().presentation.slides.length,4);
  const pictures=doc('23'), before=shape(pictures,'5'), source=before.resourceId;
  const plan=deliveryPlan(pictures,['croppedImages']);
  assert.deepEqual(plan.impact.retainedSharedPictures,[source]);
  const {parts,copy}=delivery(pictures,['croppedImages'],plan);
  const clipped=shape(copy,'5');
  assert.ok(clipped.naturalSize.width<before.naturalSize.width && clipped.naturalSize.height<before.naturalSize.height);
  assert.deepEqual(clipped.crop,{left:0,top:0,right:0,bottom:0});
  assert.notEqual(clipped.resourceId,source);
  assert.deepEqual(clipped.bounds,before.bounds);
  assert.equal(shape(copy,'6').resourceId,source);
  assert.deepEqual(parts[source],unzipSync(bytes('23'))[source]);
  assert.deepEqual(pictures.serialize(),bytes('23'));
  const linked=doc('25');
  assert.equal(deliveryPlan(linked,['externalLinks']).blockers.length,3);
  assert.throws(()=>delivery(linked,['externalLinks']),/外部资源/u);
  assert.equal(linked.state().dirty,false);
  const controller = new AbortController();
  controller.abort();
  assert.throws(()=>pictures.preview({view:'presentation-export-copy',selection:['croppedImages'],confirmation:plan.confirmation,signal:controller.signal}),{name:'AbortError'});
  assert.throws(()=>deliveryPlan(open('restricted.pptx',bytes('52'),{agentAccess:{comments:false}}),['comments']),/读取权限/u);
});
test('K274 83 only live AST resources are offered, including staged replacements, and revoked selections cannot export undo bytes',()=>{
  const b=open('83.pptx',readFileSync(join(fixtures,'pptx-83-licensed-presentation-dependencies.pptx')));
  const inspect = ()=>withoutArchives(()=>b.preview({view:'presentation-dependencies'}));
  const initial=inspect(), displaced=initial.assets.find(x=>x.id===shape(b,'5').resourceId);
  assert.ok(displaced.digest);
  const picture=unzipSync(bytes('23'))['ppt/media/image.png'];
  withoutArchives(()=>b.apply({kind:'presentation.replaceImage',slideId:'256',shapeId:'5',name:'a.png',mimeType:'image/png',dataBase64:Buffer.from(picture).toString('base64')}));
  const result=inspect();
  assert.ok(!result.assets.some(x=>x.id===displaced.id));
  const live=result.assets.find(x=>x.id===shape(b,'5').resourceId);
  assert.ok(live.digest);
  const pack=item=>b.preview({view:'presentation-dependency-bundle',selected:[{id:item.id,digest:item.digest,permission:true}]});
  assert.throws(()=>pack(displaced),/current bytes/u);
  const bundle=unzipSync(Buffer.from(pack(live).base64,'base64'));
  const manifest=JSON.parse(Buffer.from(bundle['manifest.json']).toString());
  assert.deepEqual(bundle[manifest.assets[0].path],picture);
  b.undo();
  assert.deepEqual(inspect(),initial);
  assert.throws(()=>pack(live),/current bytes/u);
  const linked=doc('25');
  assert.equal(withoutArchives(()=>linked.preview({view:'presentation-dependencies'})).external.length,3);
});

test('K133 K134 23 rotated picture crops are local, lossless and stable across fit, fill and keep replacements',async()=>{
  const {createCanvas}=await import('@napi-rs/canvas');
  const c=createCanvas(100,240), ctx=c.getContext('2d');
  ctx.fillStyle='#cb7620'; ctx.fillRect(0,0,100,240);
  const dataBase64=c.toBuffer('image/png').toString('base64');
  const d=doc('23'), original=d.ast(), old=shape(d,'5'), shared=shape(d,'6');
  const source=d.readPreviewResource(old.resourceId).bytes;
  const target={slideId:'256',shapeId:'5'};
  const newCrop={...old.crop,left:25};
  d.apply({kind:'presentation.setImageCrop',...target,crop:newCrop});
  d.apply({kind:'presentation.setShapeTransform',...target,bounds:old.bounds,rotation:71});
  const rotated=reopen(d);
  assert.equal(shape(rotated,'5').rotation,71);
  assert.deepEqual(shape(rotated,'5').crop,newCrop);
  assert.deepEqual(rotated.readPreviewResource(old.resourceId).bytes,source);
  d.undo(); d.undo();
  assert.equal(d.ast(),original);
  const replace={kind:'presentation.replaceImage',...target,name:'portrait.png',mimeType:'image/png',dataBase64};
  assert.throws(()=>d.apply({...replace,replacementMode:'fill',focalPoint:{x:1.2,y:0}}),/焦点/);
  assert.equal(d.ast(),original);
  for (const replacementMode of ['retain','fit','fill']) {
    const command={...replace,replacementMode,...(replacementMode==='fill'?{focalPoint:{x:.5,y:.95}}:{})};
    const before=d.state();
    withoutArchives(()=>d.apply(command));
    assert.equal(d.state().revision,before.revision+1);
    for (const deck of [d,reopen(d)]) {
      const pic=shape(deck,'5'), other=shape(deck,'6');
      assert.deepEqual(pic.bounds,old.bounds);
      assert.equal(pic.rotation,old.rotation);
      assert.equal(pic.flipHorizontal,old.flipHorizontal);
      assert.equal(pic.clickAction.target,old.clickAction.target);
      assert.deepEqual(pic.locks,old.locks);
      assert.deepEqual(other.crop,shared.crop);
      assert.equal(other.resourceId,shared.resourceId);
      assert.deepEqual(deck.readPreviewResource(shared.resourceId).bytes,source);
      const {left,right,top,bottom}=pic.crop;
      if(replacementMode==='retain') assert.deepEqual(pic.crop,old.crop);
      else {
        const aspect=100*(100-left-right)/(240*(100-top-bottom));
        assert.ok(Math.abs(aspect-pic.bounds.width/pic.bounds.height)<.0001);
        if (replacementMode==='fill') assert.ok(top>70 && bottom===0);
        else assert.ok(left<0 && right===left);
      }
    }
    d.undo(); assert.equal(d.ast(),original);
    d.redo(); assert.notEqual(shape(d,'5').resourceId,old.resourceId); d.undo();
  }
});
test('K257 template constraints respect margins, safety and protected slots, keep focal points and refuse invalid plans',()=>{
  const d=doc('17'), source=d.ast(), frame=shape(d,'2').bounds;
  const proposal=constraints=>plan(d,'fill-template',{page:1,pages:[{bindings:[{shapeId:'2',text:'Safe'}]}],constraints});
  withoutArchives(()=>{
    for(const [constraints,reason] of [
      [{margins:{left:frame.x+1}},'outside-safe-area'],
      [{fixedShapeIds:['2']},'fixed-object'],
      [{protectedAreas:[frame]},'protected-area'],
      [{maxScale:.75},'text-scale'],
    ]) {
      const p=proposal(constraints);
      assert.equal(p.conflicts[0].reason,reason);
      assert.equal(p.command,undefined);
    }
    assert.throws(()=>proposal({safeArea:{x:0,y:0,width:0,height:2}}),/EMU/);
    assert.throws(()=>proposal({fixedShapeIds:['missing']}),/固定对象/);
    assert.ok(proposal({safeArea:frame,maxScale:1}).wouldChange);
    assert.equal(d.ast(),source);
  });
  const pictures=doc('23'), imageResourceId=shape(pictures,'5',1).resourceId;
  const proposalWithPictures=plan(pictures,'fill-template',{page:1,pages:[{bindings:[{shapeId:'5',imageResourceId}]}],
    constraints:{focalPoint:{x:0,y:0}}});
  const frameBefore=shape(pictures,'5').bounds;
  pictures.apply(proposalWithPictures.command);
  for(const p of [pictures,reopen(pictures)]){
    const image=shape(p,'5',1);
    assert.deepEqual(image.bounds,frameBefore);
    assert.equal(image.crop.left,0);
    assert.equal(image.crop.top,0);
  }
});

test('K153 K155 07 native series and point indices survive filtering and original ordering, 31 validates staged range reassignment and atomic series insertion',()=>{
  const d=doc('07');
  const selected=(deck,pointIndex)=>read(deck,{scope:'chart',page:2,shapeId:'5',seriesIndex:1,pointIndex}).pptx.chart.series;
  const edit=(kind,props)=>({kind:'presentation.'+kind,slideId:'257',shapeId:'5',...props});
  assert.equal(selected(d,0).name,'Prior period');
  assert.equal(selected(d,0).selectedPoint.category,'North Pier');
  assert.equal(selected(d,1).selectedPoint.category,'Outer Bay');
  assert.throws(()=>selected(d,30),/数据点/u);
  withoutArchives(()=>d.apply({kind:'document.batch',commands:[
    edit('setChartElementFill',{seriesIndex:1,pointIndex:1,color:'#431EAB'}),
    edit('setChartSeriesFilter',{hiddenSeries:[0]}),
  ]}));
  for(const deck of [d,reopen(d)]) {
    assert.equal(selected(deck,1).selectedPoint.color,'#431EAB');
    assert.notEqual(selected(deck,0).selectedPoint.color,'#431EAB');
    assert.equal(selected(deck,1).selectedPoint.value,35);
    assert.equal(read(deck,{scope:'chart',page:2,shapeId:'5',seriesIndex:0}).pptx.chart.series.hidden,true);
  }
  const b=doc('31'), root=b.ast();
  const range="'Review Data'!$C$2:$C$4";
  const binding={kind:'presentation.setChartSeriesSource',slideId:'257',shapeId:'6',seriesIndex:0,sourceRange:range};
  const add={kind:'presentation.addChartSeries',slideId:'257',shapeId:'6',nameRange:"'Review Data'!$B$1",sourceRange:"'Review Data'!$B$2:$B$4"};
  withoutArchives(()=>{
    assert.throws(()=>b.apply({kind:'document.batch',commands:[binding,{...add,sourceRange:"'Review Data'!$D$2:$D$7"}]}));
    assert.equal(b.ast(),root);
    b.apply(binding); b.apply(add);
    b.undo(); assert.equal(shape(b,'6',1).series.length,2);
    b.undo(); assert.equal(b.ast(),root);
    b.redo(); b.redo();
  });
  for (const deck of [b,reopen(b)]){
    const series=shape(deck,'6',1).series;
    assert.equal(series[0].valueFormula,range);
    assert.deepEqual(series[0].values,[35,35,35]);
    assert.equal(series.length,3);
    assert.deepEqual(series[2].values,[42,39,52]);
    assert.equal(series[2].name,'Measured');
  }
});
test('K157 K158 K159 32 native point text and title position, 33/79 axis ranges, logarithmic safety and multi-plot identity',()=>{
  const edit=(kind,fields)=>({kind:'presentation.'+kind,slideId:'257',shapeId:'6',...fields});
  const label=doc('32'), title={x:.27,y:.25};
  label.apply(edit('setChartPointLabel',{seriesIndex:0,pointIndex:1,text:'独立标签'}));
  label.apply(edit('setChartElementPosition',{element:{kind:'title'},position:title}));
  for (const deck of [label,reopen(label)]) {
    const info=read(deck,{scope:'chart',page:2,shapeId:'6',pointIndex:1}).pptx.chart;
    assert.equal(info.series.selectedPoint.label.text,'独立标签');
    assert.equal(info.series.pointLabels.total,1);
    assert.equal(info.appearance.titleLayout.x,title.x);
    assert.equal(info.appearance.titleLayout.y,title.y);
    assert.equal(read(deck,{scope:'chart',page:2,shapeId:'6',pointIndex:0}).pptx.chart.series.selectedPoint.label,undefined);
  }
  for (const [number,shapeId,axisId] of [['33','6','-2113994440'],['79','5','901']]) {
    const d=doc(number), root=d.ast(), otherAxes=deck=>shape(deck,shapeId,1).axes.filter(a=>a.id!==axisId);
    const untouched=otherAxes(d), source=shape(d,shapeId,1);
    const bounds={minimum:1,maximum:101,majorUnit:25,minorUnit:5};
    const cmd=edit('setChartLogScale',{shapeId,axisId,base:10,bounds});
    withoutArchives(()=>{
      for(const invalid of [{minimum:0},{minimum:110},{majorUnit:-2},{minorUnit:26},{unknown:1}]) {
        assert.throws(()=>d.preflight({...cmd,bounds:{...bounds,...invalid}}));
        assert.throws(()=>d.apply({...cmd,bounds:{...bounds,...invalid}}));
      }
      assert.equal(root,d.ast());
      d.apply(cmd); d.undo(); assert.equal(root,d.ast()); d.redo();
    });
    for (const deck of [d,reopen(d)]) {
      assert.deepEqual(otherAxes(deck),untouched);
      const c=shape(deck,shapeId,1);
      assert.deepEqual(c.plots,source.plots);
      const current=read(deck,{scope:'chart',page:2,shapeId,...(number==='79'?{plotIndex:1,pointIndex:1}:{})}).pptx.chart;
      const axis=current.axes.find(x=>x.id===axisId);
      for (const [k,v] of Object.entries({...bounds,logBase:10})) assert.equal(axis[k],v);
      if(number==='79') {
        assert.deepEqual(current.plots[1].axisIds,['900','901']);
        assert.equal(current.series.index,9);
        assert.equal(current.series.selectedPoint.value,42);
        assert.throws(()=>deck.preflight(edit('setChartType',{shapeId,chartType:'line'})),/single/u);
      }
    }
  }
});
test('K161 31 injected child writer failure and damaged outer archive preserve the old on-disk file and retriable AST',()=>withCoreService(async({openCopy})=>{
  const {d,path,edit,call,status}=await openCopy('workbook-retry','31');
  const source=readFileSync(path);
  const series=shape(d,'6',1).series.map((s,i)=>({index:s.index,values:i?s.values:[42,47,52]}));
  await edit({kind:'presentation.setChartData',slideId:'257',shapeId:'6',series});
  const staged=d.ast(), before=await status();
  let writes=0;
  try {
    globalThis.__pptxWorkbookWrite=()=>{writes++;throw new Error('controlled child workbook failure')};
    await assert.rejects(()=>call('save'),/controlled child workbook failure/u);
    assert.equal(writes,1);
    assert.deepEqual(readFileSync(path),source);
    delete globalThis.__pptxWorkbookWrite;
    globalThis.__pptxDamageOutput=bytes=>bytes.subarray(0,10);
    await assert.rejects(()=>call('save'),/归档/u);
    assert.deepEqual(readFileSync(path),source);
    assert.equal(d.ast(),staged);
    assert.equal((await status()).cursor,before.cursor);
    assert.equal((await status()).dirty,true);
  } finally { delete globalThis.__pptxWorkbookWrite;delete globalThis.__pptxDamageOutput }
  await call('save');
  const cold=open('retry.pptx',readFileSync(path));
  const cell=deck=>read(deck,{scope:'chart',page:2,shapeId:'6',address:'Review Data!B3'}).pptx.chart.sourceCell;
  assert.equal(cell(cold).value,47);
  assert.equal(cell(cold).writable,true);
  cold.apply({kind:'presentation.setChartData',slideId:'257',shapeId:'6',series:[{index:0,values:[42,49,52]},series[1]]});
  assert.equal(cell(reopen(cold)).value,49);
}));
test('K164 67 known process palette and reset preserve structure, unrecognized native layouts stay read-only and byte stable',()=>{
  const d=doc('67'), source=shape(d,'31');
  const cmd=(kind,details={})=>({kind:'presentation.'+kind,slideId:'256',shapeId:'31',...details});
  const palette=cmd('setDiagramPalette',{palette:'accent3'});
  d.apply(palette);
  assert.equal(shape(d,'31').diagram.appearance.palette,'accent3');
  const reset=reopen(d);
  reset.apply(cmd('resetDiagramStyle'));
  for (const candidate of [d,reset,reopen(reset)]) {
    const shapeNow=shape(candidate,'31');
    assert.deepEqual(shapeNow.relationshipIds,source.relationshipIds);
    assert.deepEqual(shapeNow.diagram.connections,source.diagram.connections);
    assert.deepEqual(shapeNow.diagram.nodes.map(n=>n.text),source.diagram.nodes.map(n=>n.text));
  }
  const parts=unzipSync(bytes('67')), layout=source.diagram.parts.layout;
  parts[layout]=Buffer.from(Buffer.from(parts[layout]).toString().replace(source.diagram.layout.id,'urn:unsupported:custom'));
  const unknown=open('unknown.pptx',zipSync(parts));
  assert.equal(shape(unknown,'31').diagram.readOnlyReason,'unsupported-diagram-layout');
  assert.equal(shape(unknown,'31').diagram.nodes.some(n=>n.editable),false);
  for (const change of [palette,cmd('resetDiagramStyle'),cmd('setDiagramLayout',{layout:'vertical'})])assert.throws(()=>unknown.apply(change),/read-only/u);
  unknown.apply({kind:'presentation.setShapeName',slideId:'256',shapeId:'31',name:'Retained extension'});
  const saved=unzipSync(unknown.serialize());
  for(const path of Object.values(source.diagram.parts))assert.deepEqual(Buffer.from(saved[path]),Buffer.from(parts[path]));
});

test('K222 31 package budgets include child workbooks, XML depth, graph aliases and numeric length; cancelled opens cannot leak limits',()=>{
  const input=bytes('31'), before=Buffer.from(input), parts=unzipSync(input);
  const expanded=archive=>Object.values(archive).reduce((n,data)=>n+data.length,0);
  const children=Object.keys(parts).filter(k=>k.endsWith('.xlsx'));
  const exact=expanded(parts)+children.reduce((n,key)=>n+expanded(unzipSync(parts[key])),0);
  const source=doc('31').ast().source;
  const references=source.relationshipSets.reduce((n,set)=>n+set.relationships.length,0);
  const attempt=readLimits=>open('bounded.pptx',input,{readLimits});
  for (const [key,total] of Object.entries({maxChildArchives:children.length,maxExpandedBytes:exact,maxRelationships:references})) {
    for(const extra of [1,0])assert.equal(attempt({[key]:total+extra}).ast().presentation.slides.length,3);
    assert.throws(()=>attempt({[key]:total-1}),e=>!!e.diagnostic && e.message.includes(key));
  }
  for(const key of ['maxDepth','maxNumericCharacters','maxReferencesPerTarget','maxRelationshipDepth']){
    assert.throws(()=>attempt({[key]:1}),e=>!!e.diagnostic && e.message.includes(key));
  }
  let count=0;
  const abort=new AbortController();
  assert.throws(()=>open('interrupt.pptx',input,{signal:{throwIfAborted(){ if(++count===65)abort.abort();abort.signal.throwIfAborted() }}}),{name:'AbortError'});
  assert.deepEqual(input,before);
  assert.equal(shape(attempt({}),'6',1).series[0].values[1],39);
});
test('K197 K223 cached pages share only live dependencies, obey byte budgets and release mutable buffers on close',()=>{
  const input=bytes('17'), d=open('shared.pptx',input,{pageCacheBytes:30000}), other=open('shared.pptx',input);
  const first={page:1,width:540}, initial=renderPage(d,first), hash=initial.metadata.sha256;
  initial.bytes.fill(0); initial.metadata.fonts.length=0;
  assert.equal(renderPage(d,first).metadata.sha256,hash);
  assert.ok(renderPage(d,first).metadata.fonts.length>0);
  assert.ok(renderPage(d,first).bytes[0]);
  assert.equal(d.pageCacheStats().hits,3);
  d.apply({kind:'presentation.setShapeName',slideId:'257',shapeId:'2',name:'Edited later page'});
  assert.equal(renderPage(d,first).metadata.sha256,hash);
  assert.equal(d.pageCacheStats().hits,4);
  renderPage(d,{...first,output:'print'});
  assert.equal(d.pageCacheStats().misses,2);
  for (const width of [510,520,530,540]) {
    renderPage(d,{...first,width});
    assert.ok(d.pageCacheStats().bytes<=30000);
  }
  assert.ok(d.pageCacheStats().evictions>0);
  const words=shape(d,'2').text;
  d.apply(replace(words,'Changed page one'));
  const second=renderPage(d,first);
  assert.notEqual(second.metadata.sha256,hash);
  assert.equal(renderPage(other,first).metadata.sha256,hash);
  d.clearPageCache({fonts:true});
  assert.equal(d.pageCacheStats().bytes,0);
  assert.deepEqual(renderPage(d,first).bytes,second.bytes);
  assert.deepEqual(renderPage(d,{...first,noCache:true}).bytes,second.bytes);
  d.undo();assert.equal(renderPage(d,first).metadata.sha256,hash);
  d.close();assert.equal(d.pageCacheStats().count,0);
  const none=open('shared.pptx',input,{pageCacheBytes:0});
  assert.equal(renderPage(none,first).metadata.sha256,hash);
  assert.equal(none.pageCacheStats().count,0);
});
test('K130 77 material-only editing retains text camera, bevel, contour, depth and colors across undo and cold reload',()=>{
  const d=doc('77'), initial=shape(d,'774',3).textBody.properties;
  const base={depth:25,contour:1.5,material:'plastic',extrusionColor:'#A86C40',contourColor:'#221113',topBevel:{preset:'angle',width:2,height:3}};
  const command=textFormat3d=>({kind:'presentation.setTextBoxProperties',slideId:'259',shapeId:'774',properties:{textFormat3d}});
  d.apply(command(base));
  const before=shape(d,'774',3).textBody.properties;
  assert.equal(d.apply(command({material:'plastic'})).changed,false);
  d.apply(command({material:'metal'}));
  d.undo(); assert.deepEqual(shape(d,'774',3).textBody.properties,before); d.redo();
  for (const deck of [d,reopen(d)]) {
    const properties=shape(deck,'774',3).textBody.properties;
    assert.deepEqual(properties.textRotation3d,initial.textRotation3d);
    assert.deepEqual(properties.textFormat3d,{...before.textFormat3d,material:'metal'});
    assert.ok(renderPage(deck,{page:4,width:420}).metadata.limitations.includes('text-3d:774'));
  }
});

test('K092 54 direct slide and master-user scopes preserve all other parts and report exact typeface destinations',()=>{
  for(const scope of ['deck','master','page']){
    const d=doc('54'), before=d.ast(), master=before.presentation.slides[0].master;
    const cmd={kind:'presentation.replacePresentationFonts',from:'Arial',to:'Verdana',
      ...(scope==='page'?{slideId:'256'}:scope==='master'?{masterPartPath:master.partPath}:{})};
    const proposed=withoutArchives(()=>d.preflight(cmd));
    const receipt=withoutArchives(()=>d.apply(cmd));
    assert.deepEqual(proposed.changedParts,receipt.changedParts);
    const cold=reopen(d);
    assert.deepEqual(receipt.changedParts,d.lastCompilation().changedParts);
    if(scope==='deck')assert.ok(receipt.changedParts.some(p=>p.includes('/theme/')));
    else assert.deepEqual(receipt.changedParts,['ppt/slides/slide1.xml']);
    for(const deck of [d,cold]){
      assert.equal(shape(deck,'4').textBody.paragraphs[0].runs[0].fontFamily,'Verdana');
      assert.equal(shape(deck,'4',1).textBody.paragraphs[0].runs[0].fontFamily,'Aptos');
      if(scope!=='deck')assert.deepEqual(deck.ast().presentation.themes,before.presentation.themes);
    }
    d.undo();assert.equal(d.ast(),before);
    assert.throws(()=>d.apply({...cmd,slideIds:['missing']}),/幻灯片/u);
    assert.equal(d.ast(),before);
  }
});
test('K104 74/76/77 range outlines and theme changes keep the rest of a native text frame editable',()=>{
  for(const n of ['74','76','77']) {
    const d=doc(n), s=d.ast().presentation.slides[0], original=s.elements[0], id=original.id;
    const format={kind:'presentation.formatTextRange',slideId:s.id,shapeId:id,range:{start:0,end:2},
      style:{textOutline:{kind:'solid',color:'#811972',width:3}}};
    withoutArchives(()=>{
      d.apply(format);
      d.apply({kind:'presentation.setSlideMasterPalette',masterPartPath:s.master.partPath,colors:{accent1:'#779900'}});
    });
    for(const deck of [d,reopen(d)]){
      const current=shape(deck,id), runs=current.textBody.paragraphs[0].runs;
      assert.equal(current.type,'shape');
      assert.equal(current.text,original.text);
      assert.deepEqual(current.textBody.properties.textWarp,original.textBody.properties.textWarp);
      assert.equal(runs[0].text,original.text.slice(0,2));
      assert.equal(runs[0].textOutline.color,'#811972');
      assert.equal(runs[0].textOutline.width,3);
      assert.equal(runs[1].textOutline,undefined);
      assert.ok(deck.apply({...format,range:{start:2,end:4},style:{italic:true}}).changed);
    }
  }
});
test('K121 82 native adjustment endpoints and near-degenerate values stay finite across fresh compilation',()=>{
  const d=doc('82'),slideId=d.ast().presentation.slides[7].id;
  const change=(deck,adj1)=>deck.apply({kind:'presentation.setShapeAdjustment',slideId,shapeId:'1145',handle:0,values:{adj1}});
  for(const v of [0,1,99999,100000]){
    withoutArchives(()=>change(d,v));
    const geometry=shape(d,'1145',7).geometry;
    assert.ok(geometry.paths.length);
    assert.ok(geometry.paths.every(p=>!/(NaN|Infinity)/u.test(p.d)));
    assert.ok(Number.isFinite(geometry.handles[0].y));
  }
  const root=d.ast();
  assert.throws(()=>change(d,100001),/range/);
  assert.equal(root,d.ast());
  const cold=reopen(d);
  assert.deepEqual(shape(cold,'1145',7).geometry.paths,shape(d,'1145',7).geometry.paths);
  assert.equal(change(cold,45000).changed,true);
});
test('K126 64 tangency is empty, nested subtraction keeps a hole, linked and animated operands are protected',()=>{
  const d=doc('64'), first=shape(d,'4'), original=d.ast();
  const move=bounds=>({kind:'presentation.setShapeTransform',slideId:'256',shapeId:'5',bounds});
  const merge=operation=>({kind:'presentation.mergeShapes',slideId:'256',shapeIds:['4','5'],operation});
  assert.throws(()=>d.apply({kind:'document.batch',commands:[
    move({...first.bounds,x:first.bounds.x+first.bounds.width}),merge('intersect')
  ]}),/nonempty area/u);
  assert.equal(d.ast(),original);
  const inner={x:2600000,y:2700000,width:1250000,height:1180000};
  d.apply({kind:'document.batch',commands:[move(inner),merge('subtract')]});
  for(const deck of [d,reopen(d)]){
    const geom=shape(deck,'4').geometry;
    assert.equal(geom.kind,'custom');
    assert.equal(shape(deck,'5'),undefined);
    assert.equal((geom.paths[0].d.match(/M/gu)??[]).length,2);
  }
  d.undo();assert.equal(d.ast(),original);
  d.apply({kind:'presentation.addAnimation',slideId:'256',shapeId:'5',preset:'fade',trigger:'onClick',durationMs:500});
  const animated=d.ast();
  assert.throws(()=>d.apply(merge('union')),/move effects from the other selected shapes/u);
  assert.equal(d.ast(),animated);
});
test('K157 K265 chart capability matrix distinguishes horizontal bars, scatter and multi-plot data from supported native conversions',()=>{
  const sample=doc('07'), path=shape(sample,'5',1).partPath;
  for (const family of ['column','bar','line','pie','area','scatter','combination']){
    const d=family==='combination'?doc('79'):fromParts('07',parts=>{
      let xml=Buffer.from(parts[path]).toString();
      if(family==='bar')xml=xml.replace('<c:barDir val="col"/>','<c:barDir val="bar"/>');
      else if(family!=='column'){
        xml=xml.replaceAll('c:barChart','c:'+family+'Chart').replace('<c:barDir val="col"/>','');
        if(family==='scatter')xml=xml.replace(/<(\/?)c:cat>/gu,'<$1c:xVal>').replace(/<(\/?)c:val>/gu,'<$1c:yVal>');
      }
      parts[path]=Buffer.from(xml);
    });
    const request={page:2,shapeId:'5',scope:'capabilities'};
    const caps=withoutArchives(()=>read(d,request).pptx.capabilities);
    assert.equal(caps.chart.family,family);
    assert.deepEqual(caps.chart.formats.filter(f=>f.create).map(f=>f.type).sort(),
      ['area','bar','bubble','column','doughnut','line','pie','radar','scatter','stock','surface']);
    assert.equal(caps.chart.formats.length,12);
    const current=caps.chart.formats.find(f=>f.type===family);
    assert.equal(current.create,family!=='combination');
    assert.equal(read(d,{...request,scope:'chart',pointIndex:1}).pptx.chart.series.selectedPoint.value,38);
    const image=deck=>renderPage(deck,{page:2,width:920,noCache:true}).metadata.sha256;
    const before=image(d), prior=read(d,{...request,scope:'chart',pointIndex:1}).pptx.chart;
    if(family==='combination') assert.equal(current.nativeDataEdit,false);
    if(family==='scatter') assert.equal(current.nativeDataEdit,true);
    if(!current.nativeDataEdit) {
      const root=d.ast();
      const command={kind:'presentation.setChartData',slideId:'257',shapeId:'5',series:[{index:0,values:[1,2,3]},{index:1,values:[4,5,6]}]};
      assert.throws(()=>d.apply(command));
      assert.equal(d.ast(),root);
      assert.deepEqual(read(d,{...request,scope:'chart',pointIndex:1}).pptx.chart,prior);
      assert.equal(image(d),before);
    } else {
      const chart=shape(d,'5',1);
      const series=chart.series.map((s,i)=>({index:s.index,values:i?s.values:[42,81,50]}));
      d.apply({kind:'presentation.setChartData',slideId:'257',shapeId:'5',series});
      const after=image(d);
      assert.notEqual(after,before,family);
      for(const deck of [d,reopen(d)]){
        const c=read(deck,{...request,scope:'chart',pointIndex:1,address:'Chart Data!B3'}).pptx.chart;
        assert.equal(c.sourceCell.value,81);
        assert.equal(c.series.selectedPoint.value,81);
        assert.equal(c.series.sources[family==='scatter'?'yValues':'values'].cache.points.items[0].text,'81');
        assert.equal(c.series.valueFormula,prior.series.valueFormula);
        assert.equal(image(deck),after);
      }
      d.undo();
      assert.equal(image(d),before);
    }
  }
});

test('K195 K119 17 and 40 same EMU transcript for live inspection, two PNG sizes and the print projection', () => {
  for (const n of ['17','40']) {
    const d=doc(n), initial=d.ast(), slideId=initial.presentation.slides[0].id;
    const layout=width=>read(d,{scope:'layout',slideId,width,detail:true}).pptx;
    const base=layout(960), snapshot=read(d,{}).snapshot;
    assert.ok(base.lineCount>0);
    if(n==='40')assert.ok(base.drawings.items.some(x=>x.inherited));
    for (const width of [480,960,1920]){
      const info=layout(width), raster=renderPage(d,{slideId,width});
      assert.equal(info.layoutHash,base.layoutHash);
      assert.deepEqual(info.drawings,base.drawings);
      assert.deepEqual(info.backgroundHash,base.backgroundHash);
      assert.deepEqual(info.boxes.items.map(b=>[b.lines,b.overflow,b.clippedRanges]),base.boxes.items.map(b=>[b.lines,b.overflow,b.clippedRanges]));
      assert.equal(raster.metadata.layoutHash,base.layoutHash);
    }
    const print=()=>d.preview({view:'presentation-print-page',slideId,snapshot});
    const page=withoutArchives(print);
    assert.equal(page.layoutHash,base.layoutHash);
    assert.deepEqual(Buffer.from(page.base64,'base64'),Buffer.from(renderPage(d,{slideId,width:1920,noCache:true}).bytes));
    assert.equal(d.ast(),initial);
    d.apply({kind:'presentation.setShapeName',slideId,shapeId:initial.presentation.slides[0].elements[0].id,name:'Renamed'});
    assert.throws(print,/快照/u);
    d.close();
  }
});
test('K197 07 one-cell change invalidates one page only and matches forced redraw, selection and cold reopen',()=>{
  const d=doc('07'), old=d.ast().presentation.slides[1], request={page:1,width:860};
  const original=renderPage(d,request), unchanged=renderPage(d,{...request,page:2});
  const inspect=doc=>{
    const hit=read(doc,{scope:'region',page:1,snapshot:read(doc,{}).snapshot,detail:true,
      region:{x:850000,y:2800000,width:2000000,height:400000}}).pptx.hits.items.find(h=>h.cellId===tableTarget.cellId);
    assert.ok(hit);
    const box=read(doc,{scope:'layout',page:1,cellId:hit.cellId,shapeId:'5'}).pptx.boxes.items[0];
    const cell=read(doc,{scope:'table',...tableTarget}).pptx.cell;
    return JSON.parse(JSON.stringify({ranges:hit.textRanges,clip:box.clippedRanges,lines:box.lines,borders:cell.borders,text:cell.text}));
  };
  const before=inspect(d);
  d.apply({kind:'presentation.setTableCellText',...tableTarget,paragraphs:[{runs:[{text:'South Pier'}]}]});
  assert.equal(d.ast().presentation.slides[1],old);
  const updated=renderPage(d,request);
  assert.notEqual(updated.metadata.sha256,original.metadata.sha256);
  const hits=d.pageCacheStats().hits;
  assert.deepEqual(renderPage(d,{...request,page:2}).bytes,unchanged.bytes);
  assert.equal(d.pageCacheStats().hits,hits+1);
  const value=inspect(d);
  assert.equal(value.text,'South Pier');
  assert.deepEqual(value.borders,before.borders);
  assert.deepEqual(renderPage(d,{...request,noCache:true}).bytes,updated.bytes);
  for(const mode of ['incremental','full']){
    const fresh=reopen(d,mode);
    assert.deepEqual(inspect(fresh),value);
    assert.deepEqual(renderPage(fresh,{...request,noCache:true}).bytes,updated.bytes);
  }
});

test('K147 30 cell override and banded style stay distinct through palette changes, scoped reset and cold recompile',()=>{
  const d=doc('30'), table={slideId:'256',shapeId:'6'}, a='6:cell:3:1', b='6:cell:3:2';
  const cell=(session,cellId=a)=>read(session,{scope:'table',...table,cellId,detail:true}).pptx;
  const original=cell(d).effective;
  assert.equal(original.fill.scheme,'accent6');
  const paint=(cellId,fill)=>d.apply({kind:'presentation.setTableCellPaint',...table,cellId,fill});
  paint(a,{kind:'none'});
  paint(b,{color:'#476598'});
  const clear={kind:'presentation.clearTableDirectStyle',...table,cellId:a};
  const before=d.ast();
  assert.throws(()=>d.apply({...clear,cellId:'other'}));
  assert.equal(d.ast(),before);
  d.apply({kind:'presentation.setSlideMasterPalette',masterPartPath:d.ast().presentation.slides[0].master.partPath,
    colors:{accent1:'#994433',accent6:'#CCFF33'}});
  const bands=bandedRows=>d.apply({kind:'presentation.setTableStyle',...table,bandedRows});
  bands(false);
  assert.equal(cell(d).effective.fill.kind,'none');
  d.apply(clear);
  assert.equal(cell(d).cell.fill,undefined);
  assert.equal(cell(d).effective.fill.color,'#FFFFFF');
  bands(true);
  for(const current of [d,reopen(d),reopen(d,'incremental')]){
    assert.equal(cell(current).effective.fill.color,'#CCFF33');
    assert.equal(cell(current).effective.edges[0].line.color,'#994433');
    assert.equal(cell(current,b).cell.fill.color,'#476598');
    assert.equal(cell(current,'6:cell:4:4').cell.borders.bottom.color,'#BA633A');
  }
  d.undo();d.undo();
  assert.equal(cell(d).effective.fill.kind,'none');
});
test('K148 44 two conflicting declarations produce one segment and one intersection per grid edge',async()=>{
  const d=doc('44'), target={slideId:'256',shapeId:'6'}, segment='v:3:1';
  const cell=(session,col)=>read(session,{scope:'table',...target,cellId:'6:cell:3:'+col,detail:true}).pptx;
  const visible=(session,col)=>cell(session,col).effective.edges.filter(e=>e.segment===segment);
  const left=cell(d,0),right=cell(d,1),declared=left.cell.borders.right;
  assert.equal(declared.width,1);assert.equal(right.cell.borders.left.width,3);
  assert.equal(visible(d,0)[0].line.color,'#256A91');
  const original=renderPage(d,{page:1,width:1600});
  const set=width=>d.apply({kind:'presentation.setTableCellPaint',...target,cellId:'6:cell:3:1',borderSegment:true,
    border:{target:'left',line:{width,color:'#FF1744'}}});
  set(.5);
  assert.equal(visible(d,0)[0].line.color,declared.color);
  set(4);
  const updated=renderPage(d,{page:1,width:1600});
  assert.notEqual(updated.metadata.sha256,original.metadata.sha256);
  for (const current of [d,reopen(d),reopen(d,'incremental')]) {
    assert.deepEqual(cell(current,0).cell.borders.right,declared);
    const edges=visible(current,1);
    assert.deepEqual(visible(current,0),edges);
    assert.equal(edges.length,1);
    assert.equal(edges[0].line.color,'#FF1744');
    assert.deepEqual(edges[0].coordinates,[1238250,1790700,1238250,2409825]);
    assert.deepEqual(cell(current,0).effective.edges.filter(e=>e.segment!==segment),left.effective.edges.filter(e=>e.segment!==segment));
    assert.deepEqual(renderPage(current,{page:1,width:1600,noCache:true}).bytes,updated.bytes);
  }
});

test('K083 04 and 40 centered fit and cover transform page, layout and master frames once, not notes or group coordinates',()=>{
  const resize={kind:'presentation.setSlideSize',type:'screen16x9',width:12192000,height:6858000};
  const frames=d=>['masters','layouts','slides'].map(k=>d.ast().presentation[k].map(p=>[p.partPath,
    ...['elements','effectiveElements','inheritedElements'].map(key=>p[key]?.map(e=>[e.id,e.bounds,e.transformExplicit]))]));
  for (const n of ['04','40']) {
    const d=doc(n);
    const deck=d.ast().presentation, {width,height}=deck.slideSize;
    const drawing=deck.slides[0].elements[0];
    d.apply({kind:'presentation.setShapeTransform',slideId:'256',shapeId:drawing.id,bounds:{...drawing.bounds,x:-1555200}});
    const initial=frames(d), base=d.ast(), bytes=d.serialize();
    for (const mode of ['paper','fit','cover']) {
      withoutArchives(()=>d.apply({...resize,mode}));
      const live=d.ast().presentation;
      assert.deepEqual(live.notesSize,deck.notesSize);
      assert.equal(live.slides[0].notes,deck.slides[0].notes);
      const ratio=(mode==='fit'?Math.min:Math.max)(resize.width/width,resize.height/height);
      const prior=base.presentation.slides[0].elements[0].bounds;
      assert.deepEqual(live.slides[0].elements[0].bounds,mode==='paper'?prior:{
        x:Math.round(prior.x*ratio+(resize.width-width*ratio)/2),
        y:Math.round(prior.y*ratio+(resize.height-height*ratio)/2),
        width:Math.round(prior.width*ratio),height:Math.round(prior.height*ratio)});
      const cold=reopen(d,'incremental');
      assert.deepEqual(frames(cold),frames(d));
      assert.deepEqual(cold.ast().presentation.slideSize,live.slideSize);
      assert.deepEqual(cold.ast().presentation.notesSize,deck.notesSize);
      d.apply({...resize,width,height,type:'custom',mode});
      assert.deepEqual(frames(reopen(d)),frames(d));
      d.undo();d.undo();
      assert.deepEqual(frames(d),initial);
      assert.deepEqual(d.serialize(),bytes);
    }
    for (const extra of [{mode:'stretch'},{type:'bad'},{width:0},{height:Number.MAX_SAFE_INTEGER}]){
      assert.throws(()=>d.preflight({...resize,...extra}));
    }
    d.apply({kind:'presentation.setShapeLocks',slideId:'256',shapeId:drawing.id,locks:{noMove:true}});
    const locked=d.ast();
    assert.throws(()=>d.apply({...resize,mode:'cover'}),/locked/u);
    assert.equal(d.ast(),locked);
  }
});
test('K125 rotated visual bounds align to page or selection and distribute gaps; locked selection rolls back atomically',()=>{
  const d=doc('04'), ids=['3','4','5'], slideId='256';
  const frames=()=>ids.map(id=>shape(d,id));
  const order=deck=>deck.ast().presentation.slides[0].elements.map(x=>x.id);
  const initial=order(d);
  const visual=shape=>{
    const {x,y,width:w,height:h}=shape.bounds, r=shape.rotation*Math.PI/180;
    const width=Math.abs(w*Math.cos(r))+Math.abs(h*Math.sin(r)),height=Math.abs(h*Math.cos(r))+Math.abs(w*Math.sin(r));
    return {x:x+(w-width)/2,y:y+(h-height)/2,width,height};
  };
  const cmd=(k,v)=>({kind:'presentation.'+k,slideId,shapeIds:ids,...v});
  ids.forEach((id,i)=>d.apply({kind:'presentation.setShapeTransform',slideId,shapeId:id,
    rotation:[17,90,40][i],bounds:{x:[420000,1840000,5900000][i],y:800000+280000*i,width:900000+i*10000,height:400000}}));
  d.apply(cmd('alignShapes',{relativeTo:'selection',alignment:'middle'}));
  const centers=frames().map(visual).map(a=>a.y+a.height/2);
  assert.ok(Math.max(...centers)-Math.min(...centers)<=1);
  d.apply(cmd('alignShapes',{relativeTo:'slide',alignment:'top'}));
  assert.ok(frames().every(s=>Math.abs(visual(s).y)<=.51));
  d.apply(cmd('distributeShapes',{direction:'horizontal'}));
  const [a,b,c]=frames().map(visual);
  assert.ok(Math.abs((b.x-a.x-a.width)-(c.x-b.x-b.width))<=1);
  const old=frames().map(s=>s.bounds);
  const min=Math.min(...old.map(o=>o.y)),bottom=Math.max(...old.map(o=>o.y+o.height));
  d.apply(cmd('scaleShapes',{bounds:{x:840000,y:min*2,width:2*(old[2].x+old[2].width-old[0].x),height:(bottom-min)*2}}));
  frames().forEach((s,i)=>assert.deepEqual(s.bounds,Object.fromEntries(Object.entries(old[i]).map(([key,value])=>[key,value*2]))));
  const cold=reopen(d);
  assert.deepEqual(order(cold),initial);
  for (const s of frames()) {
    assert.deepEqual(shape(cold,s.id).bounds,s.bounds);
    assert.equal(shape(cold,s.id).rotation,s.rotation);
  }
  d.apply({kind:'presentation.setShapeLocks',slideId,shapeId:'4',locks:{noMove:true}});
  const root=d.ast();
  assert.throws(()=>d.apply({kind:'document.batch',commands:[
    {kind:'presentation.setShapeName',slideId,shapeId:'3',name:'should roll back'},
    cmd('alignShapes',{relativeTo:'slide',alignment:'bottom'})]}));
  assert.equal(d.ast(),root);
});

test('K122 43 and 160-page 70 retain native cubics, quadratic, closed contour and arc when moving one control',()=>{
  const part='ppt/slides/composite160.xml';
  const custom=Buffer.from(unzipSync(bytes('43'))['ppt/slides/slide1.xml']).toString().match(/<a:custGeom[\s\S]*?<\/a:custGeom>/u)[0];
  const large=fromParts('70',parts=>{
    parts[part]=Buffer.from(Buffer.from(parts[part]).toString().replace('<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>',custom));
  });
  for(const d of [doc('43'),large]){
    const i=d===large?159:0;
    const slide=d.ast().presentation.slides[i];
    const drawing=slide.elements.find(e=>e.geometry?.paths?.[0]?.commands?.[1]?.kind==='cubicBezTo');
    assert.ok(drawing);
    const command={kind:'presentation.setShapePathPoint',slideId:slide.id,shapeId:drawing.id,path:0,step:1,point:0,x:33000};
    const commands=deck=>shape(deck,drawing.id,i).geometry.paths.map(path=>path.commands);
    const expected=structuredClone(commands(d));
    expected[0][1].points[0].x='33000';
    withoutArchives(()=>d.apply(command));
    assert.deepEqual(commands(d),expected);
    const fresh=reopen(d,'incremental');
    assert.deepEqual(commands(fresh),expected);
    fresh.apply({...command,x:32000});
    expected[0][1].points[0].x='32000';
    assert.deepEqual(commands(fresh),expected);
    fresh.close();
    d.close();
  }
});
test('K127 43 one gradient stop only, native caps and transparency, distinct no-fill and transparent solid',()=>{
  const d=doc('43'), where={slideId:'256',shapeId:'5'};
  const get=(deck,id='5')=>read(deck,{...where,shapeId:id,scope:'shape',detail:true}).pptx.shape;
  const cmd=props=>({kind:'presentation.setShapeStyle',...where,...props});
  const before=get(d), line=get(d,'4').line;
  const image=deck=>renderPage(deck,{page:1,width:840}).metadata.sha256;
  const digest=image(d);
  assert.equal(line.cap,'rnd');
  const gradientStop={index:1,color:'#71aa34'};
  for (const patch of [{...gradientStop,index:-1},{...gradientStop,transparency:101},{index:2,position:1},{index:0,color:'#1234'}]){
    assert.throws(()=>d.apply(cmd({gradientStop:patch})));
  }
  withoutArchives(()=>d.apply(cmd({gradientStop})));
  const expected=structuredClone(before.fill);
  expected.stops[1].color='#71AA34';
  assert.notEqual(image(d),digest);
  for(const deck of [d,reopen(d)]){
    assert.deepEqual(get(deck).fill,expected);
    assert.equal(get(deck).fill.stops[1].transparency,35);
    assert.deepEqual(get(deck,'4').line,line);
    assert.equal(image(deck),image(d));
  }
  d.apply(cmd({fill:null}));
  const none=image(d);
  assert.equal(get(reopen(d)).fill.kind,'none');
  const transparent={kind:'solid',color:'#D300FF',transparency:100};
  d.apply(cmd({fill:transparent}));
  assert.deepEqual(get(reopen(d)).fill,transparent);
  assert.equal(image(d),none);
});

test('K153 K196 07 zoomed chart hits resolve native point IDs after series sorting, filtering and reload',()=>{
  const source=doc('07'), path=shape(source,'5',1).partPath;
  const ordered=fromParts('07',parts=>{
    parts[path]=Buffer.from(Buffer.from(parts[path]).toString().replace(/<c:order val="([01])"\/>/gu,(_,order)=>'<c:order val="'+(1-Number(order))+'"/>'));
  });
  const chartLayout=d=>read(d,{scope:'layout',page:2,shapeId:'5',detail:true}).pptx.charts[0].items;
  const point=(deck,s,i)=>chartLayout(deck).find(p=>p.kind==='point'&&p.seriesIndex===s&&p.pointIndex===i);
  assert.ok(point(source,0,0).polygon[0].x<point(source,1,0).polygon[0].x);
  assert.ok(point(ordered,0,0).polygon[0].x>point(ordered,1,0).polygon[0].x);
  const hit=(d,page,x,y,width,scroll)=>{
    const {width:w,height:h}=d.ast().presentation.slideSize;
    const height=Math.round(width*h/w);
    const left=x*width/w-scroll,top=y*height/h-scroll;
    return read(d,{scope:'region',detail:true,snapshot:read(d,{}).snapshot,page,
      region:{x:left+scroll-.5,y:top+scroll-.5,pixelWidth:width,pixelHeight:height,width:1,height:1}}).pptx.hits.items[0];
  };
  const check=(d,filtered)=>{
    const result=chartLayout(d);
    assert.ok(result.some(o=>o.kind==='plot')&&result.some(o=>o.kind==='series'&&o.seriesIndex===1));
    assert.equal(result.some(o=>o.kind==='point'&&o.seriesIndex===0),!filtered);
    for(const width of [480,960,1920]){
      const north=hit(d,1,1200000,2950000,width,77);
      assert.equal(north.cellId,tableTarget.cellId);
      assert.equal(read(d,{scope:'table',slideId:'256',shapeId:north.shapeId,cellId:north.cellId}).pptx.cell.text,'North Pier');
      for(const [i,category] of ['North Pier','Outer Bay'].entries()){
        const [a,,b]=point(d,1,i).polygon;
        const found=hit(d,2,(a.x+b.x)/2,(a.y+b.y)/2,width,112);
        assert.equal(found.shapeId,'5');
        assert.equal(found.chartElement.kind,'point');
        const target=found.chartElement.selector;
        const {series}=read(d,target).pptx.chart;
        assert.equal(series.name,'Prior period');
        assert.equal(series.selectedPoint.category,category);
        assert.equal(series.selectedPoint.index,i);
        if(filtered&&i===1)assert.equal(series.selectedPoint.color,'#9034CF');
      }
    }
  };
  check(ordered,false);
  const old=renderPage(ordered,{page:2,width:860});
  const stale=hit(ordered,2,point(ordered,1,0).polygon[0].x+30000,point(ordered,1,0).polygon[0].y+30000,960,0).chartElement.selector;
  ordered.apply({kind:'document.batch',commands:[
    {kind:'presentation.setChartElementFill',slideId:'257',shapeId:'5',seriesIndex:1,pointIndex:1,color:'#9034CF'},
    {kind:'presentation.setChartSeriesFilter',slideId:'257',shapeId:'5',hiddenSeries:[0]}]});
  assert.throws(()=>read(ordered,stale),/快照/u);
  assert.notEqual(renderPage(ordered,{page:2,width:860}).metadata.sha256,old.metadata.sha256);
  check(ordered,true);
  check(reopen(ordered),true);
});
test('K136 25 and 26 preserve vector source, recolor one shared instance and identify compatible fallback at high zoom',async()=>{
  const {loadImage,createCanvas}=await import('@napi-rs/canvas');
  const {createHash}=await import('node:crypto');
  const hash=data=>createHash('sha256').update(data).digest('hex');
  const d=doc('26'),icon=shape(d,'6'),resourceId=icon.pictureSources.vector.resourceId;
  for(const [deck,id] of [[doc('25'),'5'],[d,'6']]){
    const detail=read(deck,{scope:'shape',shapeId:id,page:1,detail:true}).pptx.shape;
    const svg=deck.readPreviewResource(detail.pictureSources.vector.resourceId).bytes;
    assert.ok((await loadImage(svg)).width>0);
    const high=renderPage(deck,{page:1,width:2400});
    assert.ok(high.metadata.limitations.includes('vector-compatible-preview:'+id));
    assert.ok(high.metadata.resources[detail.resourceId]);
  }
  const source=d.readPreviewResource(resourceId).bytes;
  const original=d.readPreviewResource(icon.resourceId).bytes;
  const change={slideId:'256',shapeId:'6',resourceId,sourceHash:hash(source),paint:{channel:'fill',color:'#224466'},targets:[17]};
  const prepared=d.preview({view:'svg-paint',...change});
  const svg=Buffer.from(prepared.svgBase64,'base64');
  const image=await loadImage(svg);
  const canvas=createCanvas(image.width*3,image.height*3);
  const ctx=canvas.getContext('2d');
  ctx.drawImage(image,0,0,canvas.width,canvas.height);
  const pixels=ctx.getImageData(0,0,canvas.width,canvas.height).data;
  let count=0;
  for(let i=0;i<pixels.length;i+=4)if(pixels[i]===34&&pixels[i+1]===68&&pixels[i+2]===102&&pixels[i+3]===255)count++;
  assert.ok(count>200000);
  const png=canvas.toBuffer('image/png');
  const before=renderPage(d,{page:1,width:1440});
  d.apply({kind:'presentation.setSvgPaint',...change,paintedHash:prepared.hash,mimeType:'image/png',dataBase64:png.toString('base64')});
  for(const live of [d,reopen(d)]){
    const edited=shape(live,'6');
    assert.equal(hash(live.readPreviewResource(edited.pictureSources.vector.resourceId).bytes),hash(svg));
    assert.equal(hash(live.readPreviewResource(edited.resourceId).bytes),hash(png));
    assert.equal(hash(live.readPreviewResource(resourceId).bytes),hash(source));
    assert.equal(hash(live.readPreviewResource(shape(live,'9').resourceId).bytes),hash(original));
    assert.notEqual(renderPage(live,{page:1,width:1440}).metadata.sha256,before.metadata.sha256);
  }
});

test('K265 31 formulas and protected child sheets reject partial cache-only edits before the next render',()=>{
  const chart=shape(doc('31'),'6',1),path=chart.sourceWorkbook.partPath;
  for(const condition of ['formula','protected']){
    const d=fromParts('31',parts=>{
      const child=unzipSync(parts[path]),worksheet='xl/worksheets/sheet1.xml',xml=Buffer.from(child[worksheet]).toString();
      const changed=condition==='formula'?xml.replace(/(<c\b[^>]*\br="B3"[^>]*>)(<v>39<\/v>)/u,'$1<f>B2-3</f>$2'):
        xml.replace('</sheetData>','</sheetData><sheetProtection sheet="1"/>');
      assert.notEqual(xml,changed);
      child[worksheet]=Buffer.from(changed);
      parts[path]=zipSync(child);
    });
    const target={slideId:'257',shapeId:'6'};
    const inspect=()=>read(d,{...target,scope:'chart',pointIndex:1,address:'Review Data!B3'}).pptx.chart;
    const image=()=>renderPage(d,{page:2,width:920,noCache:true}).metadata.sha256;
    const original=inspect(),raster=image(),root=d.ast();
    assert.equal(original.sourceCell.writable,false);
    const command={kind:'presentation.setChartData',...target,
      series:chart.series.map((s,i)=>({index:s.index,values:i?s.values:[42,81,52]}))};
    assert.throws(()=>d.preflight(command));
    assert.throws(()=>d.apply(command));
    assert.equal(d.ast(),root);
    assert.deepEqual(inspect(),original);
    assert.equal(image(),raster);
  }
});

function verifyCharacterLocations(d,target,expected) {
  const snapshot=read(d,{}).snapshot;
  const query={scope:'layout',...target,detail:true,snapshot,characterLimit:5};
  const row=read(d,query).pptx.boxes.items[0];
  const first=row.characters.items[0];
  assert.equal(first.start,0);
  if(row.characters.nextOffset) assert.throws(()=>read(d,{...query,snapshot:undefined,characterOffset:row.characters.nextOffset}),/快照/u);
  const last=read(d,{...query,characterOffset:row.characters.total-1}).pptx.boxes.items[0].characters.items[0];
  assert.equal(last.end,expected.length);
  for(const cell of [first,last]){
    const n=cell.visible.length;
    assert.ok(n>=3);
    const center=key=>cell.visible.reduce((s,p)=>s+p[key],0)/n;
    const result=read(d,{scope:'region',detail:true,snapshot,slideId:target.slideId,
      region:{x:center('x')-250,y:center('y')-250,width:500,height:500}}).pptx.hits.items;
    const hit=result.find(o=>o.shapeId===target.shapeId && o.cellId===target.cellId);
    assert.ok(hit?.textRanges?.some(r=>r.start===cell.start && r.end===cell.end),JSON.stringify([cell.start,cell.end,hit?.textRanges]));
  }
  return row;
}
test('K117 03 and 45 two-column horizontal and East Asian vertical text hit first and last logical characters under rotation',()=>{
  for(const n of ['03','45']){
    const d=doc(n),id=n==='03'?'5':'7', target={slideId:'256',shapeId:id};
    if(n==='03'){
      d.apply({kind:'presentation.setTextBoxProperties',...target,properties:{columns:2}});
      d.apply({kind:'presentation.setShapeText',...target,paragraphs:['北岸测量','南岸测量','海面风速','水深记录'].map(text=>({runs:[{text,fontSize:18}]}))});
    }
    const bounds=n==='03'?{x:2400000,y:2000000,width:5000000,height:650000}:shape(d,id).bounds;
    d.apply({kind:'presentation.setShapeTransform',...target,rotation:12,bounds});
    const value=shape(d,id).text;
    for(const deck of [d,reopen(d)]){
      const row=verifyCharacterLocations(deck,target,value);
      assert.deepEqual([...new Set(row.lines.map(l=>l.column))],[0,1]);
      assert.ok(row.lines.every((l,i)=>i===0||l.start>=row.lines[i-1].end));
      assert.deepEqual(row.clippedRanges,[]);
    }
  }
});
test('K149 29 narrowed column, merged grid, unchanged numeric alignment and cursor on grown row',()=>{
  const d=doc('29'),base=shape(d,'6'),where={slideId:'256',shapeId:'6'},target={...where,cellId:'6:cell:1:1'};
  const right=deck=>read(deck,{...where,scope:'layout',cellId:'6:cell:1:5'}).pptx.boxes.items[0].lines[0].bounds.x;
  const start=right(d),widths=base.columns.map(c=>c.width);
  widths[1]-=360000;widths[2]+=360000;
  const value='测量 208'.repeat(12);
  d.apply({kind:'presentation.setTableTrackSizes',...where,widths});
  d.apply({kind:'presentation.setTableCellText',...target,paragraphs:[{runs:[{text:value,fontSize:11}]}]});
  const info=read(d,{scope:'layout',...target,tablePolicy:'grow'}).pptx,plan=info.tables[0];
  assert.ok(info.boxes.items[0].overflow.y>0);
  assert.deepEqual(plan.proposedHeights.map((h,i)=>h>plan.heights[i]),[false,true,false,false,false]);
  d.apply(plan.command);
  for(const deck of [d,reopen(d)]){
    assert.equal(right(deck),start);
    assert.deepEqual(shape(deck,'6').rows.map(r=>r.height),plan.proposedHeights);
    assert.equal(verifyCharacterLocations(deck,target,value).overflow.y,0);
  }
});
test('K259 same theme name, two color maps and different role bindings retain the intended source or destination design',async()=>{
  const source=doc('40'), first=source.ast().presentation.slides[0];
  source.apply({kind:'presentation.setSlideMasterPalette',masterPartPath:first.master.partPath,colors:{accent1:'#B12922',accent2:'#266228'}});
  const dataBase64=source.serialize().toString('base64');
  const {pptxLayoutMatches}=await runtime('ast/layoutMatch.js');
  const layout=source.ast().presentation.layouts[0];
  const wrong={...layout,partPath:'other.xml',elements:layout.elements.map(e=>e.id==='2'?{...e,placeholder:{type:'pic'}}:e)};
  const mapping=layouts=>pptxLayoutMatches({layouts:[layout]},{layouts,slides:[]},0).get(layout.partPath);
  assert.equal(mapping([wrong,layout]).target.partPath,layout.partPath);
  assert.equal(mapping([wrong]).bindings.find(b=>b.id==='2').reason,'role-mismatch');
  for(const theme of ['source','destination']){
    const d=doc('40'),original=d.ast().presentation.slides;
    const view=d.preview({view:'presentation-import-source',dataBase64,position:1});
    assert.equal(view.layoutMatches[0].target.partPath,layout.partPath);
    assert.equal(view.layoutMatches[0].bindings.find(b=>b.id==='2').targetId,'2');
    d.apply({kind:'presentation.importSlides',slideNumbers:[1,2],position:1,theme,dataBase64});
    const colors=theme==='destination'?['#B23E35','#1A63A7']:['#266228','#B12922'];
    const imported=d.ast().presentation.slides[1];
    assert.equal(imported.theme.name,first.theme.name);
    for(const deck of [d,reopen(d)]){
      assert.deepEqual([1,2].map(i=>shape(deck,'3',i).fill.color),colors);
      assert.equal(shape(deck,'2',1).textBody.paragraphs[0].runs[0].fontSize,34);
      assert.deepEqual(original.map(s=>s.elements[0].text),deck.ast().presentation.slides.filter(p=>original.some(s=>s.id===p.id)).map(s=>s.elements[0].text));
      deck.apply({kind:'presentation.setShapeName',slideId:imported.id,shapeId:'2',name:'Imported title'});
      assert.equal(shape(reopen(deck),'2',1).name,'Imported title');
    }
    assert.equal(source.serialize().toString('base64'),dataBase64);
    d.close();
  }
});

test('K088 40 live theme mapping reaches text, shapes, cells and chart tints but identical fixed RGB stays fixed',()=>{
  const parts=unzipSync(bytes('07')),path=shape(doc('07'),'5',1).partPath;
  parts[path]=Buffer.from(Buffer.from(parts[path]).toString().replace('<a:srgbClr val="17685F"/>',
    '<a:schemeClr val="accent1"><a:tint val="50000"/><a:alpha val="65000"/></a:schemeClr>'));
  const d=fromParts('40',source=>{
    const part='ppt/slides/slide2.xml';
    source[part]=Buffer.from(Buffer.from(source[part]).toString().replace('<a:srgbClr val="15364E"/>','<a:schemeClr val="accent1"/>')
      .replaceAll('<a:srgbClr val="203C50"/>','<a:srgbClr val="1A63A7"/>'));
  });
  for(const [payload,slideNumbers] of [[bytes('30'),[1]],[Buffer.from(zipSync(parts)),[2]]]){
    d.apply({kind:'presentation.importSlides',theme:'destination',position:d.ast().presentation.slides.length,
      slideNumbers,dataBase64:payload.toString('base64')});
  }
  const cell={shapeId:'6',slideId:d.ast().presentation.slides[6].id,cellId:'6:cell:3:1'};
  d.apply({kind:'presentation.setTableCellPaint',...cell,fill:{scheme:'accent1'}});
  const values=deck=>[shape(deck,'2',1).textBody.paragraphs[0].runs[0].color,shape(deck,'3',1).fill.color,
    shape(deck,'4',1).textBody.paragraphs[0].runs[0].color,read(deck,{scope:'table',...cell,detail:true}).pptx.effective.fill.color];
  const point=deck=>read(deck,{scope:'chart',page:8,shapeId:'5',pointIndex:0}).pptx.chart.series.selectedPoint;
  const image=deck=>renderPage(deck,{page:8,width:800}).metadata.sha256;
  const old=image(d);
  assert.deepEqual(values(d),Array(4).fill('#1A63A7'));
  assert.equal(point(d).color,'#8DB1D3');
  const change={kind:'presentation.setSlideMasterPalette',masterPartPath:d.ast().presentation.slides[0].master.partPath,
    colors:{accent1:'#125588',accent2:'#B87618'}};
  withoutArchives(()=>d.apply(change));
  const updated=image(d);
  assert.notEqual(old,updated);
  for(const live of [d,reopen(d,'incremental')]){
    assert.deepEqual(values(live),['#125588','#125588','#1A63A7','#125588']);
    assert.equal(point(live).paint.scheme,'accent1');
    assert.equal(point(live).paint.transparency,35);
    assert.equal(point(live).color,'#89AAC4');
    assert.equal(image(live),updated);
    live.apply({kind:'presentation.setChartElementFill',slideId:live.ast().presentation.slides[7].id,
      shapeId:'5',seriesIndex:0,color:'#89AAC4'});
    live.apply({...change,colors:{accent1:'#114422'}});
    assert.equal(point(live).color,'#89AAC4');
    assert.equal(point(live).paint,undefined);
  }
});

test('K188 47/48 authored compatibility, deterministic matching and usable native transition are independently queryable', async()=>{
  const {pptxTransitionPlayback:playback}=await from('pptx-shared','pptx-transition.js');
  const d=doc('47');
  const plan=(deck,page=3)=>read(deck,{scope:'timing',detail:true,page}).pptx.transitionPlayback;
  for (const [option,mode,total] of [['byWord','word',48],['byChar','character',223]]) {
    if (option==='byChar') d.apply({kind:'presentation.setSlideTransition',slideId:'258',transition:{morphOption:option},patch:true});
    const before=plan(d);
    assert.deepEqual([before.mode,before.durationMs,before.matches.total],[mode,1250,total]);
    const incoming=d.ast().presentation.slides[2],previous=d.ast().presentation.slides[1];
    const pairs=[], {snapshot}=read(d,{scope:"timing",detail:true,page:3});
    for (let offset=0;offset<total;offset+=24) {
      const page=read(d,{scope:'timing',detail:true,page:3,snapshot,offset,limit:24}).pptx.transitionPlayback;
      pairs.push(...page.matches.items);
    }
    assert.equal(pairs.length,total);
    for (const {from,to,sourceStart,targetStart,length} of pairs) {
      const x=previous.elements.find(item=>item.id===from).text.slice(sourceStart,sourceStart+length);
      const y=incoming.elements.find(item=>item.id===to).text.slice(targetStart,targetStart+length);
      assert.ok(x.trim() && x.length===length && x===y);
    }
    assert.equal(new Set(pairs.map(p=>p.from+':'+p.sourceStart)).size,total);
    assert.equal(new Set(pairs.map(p=>p.to+':'+p.targetStart)).size,total);
    assert.deepEqual(plan(reopen(d)),before);
  }
  d.apply({kind:'presentation.setSlideTransition',slideId:'258',transition:{morphOption:'byObject'},patch:true});
  assert.equal(plan(d).matches.total,10);
  assert.deepEqual(plan(reopen(d)),plan(d));
  const a={type:'shape',name:'!!pin',id:'3',bounds:{x:10,y:0,width:50,height:20}};
  const b={...a,id:'7',bounds:{x:30,y:10,width:100,height:10}};
  const textPlan=(morphOption,source,target)=>playback({type:'morph',morphOption},{type:'push',durationMs:900},
    [{...b,text:target}],[{...a,text:source}]);
  assert.deepEqual(textPlan('byWord','red green red','red red red green').matches,[
    {from:'3',to:'7',sourceStart:0,targetStart:0,length:3},
    {from:'3',to:'7',sourceStart:10,targetStart:4,length:3},
    {from:'3',to:'7',sourceStart:4,targetStart:12,length:5},
  ]);
  assert.deepEqual(textPlan('byChar','A🧩e\u0301','e\u0301🧩').matches,[
    {from:'3',to:'7',sourceStart:3,targetStart:0,length:2},
    {from:'3',to:'7',sourceStart:1,targetStart:2,length:2},
  ]);
  for (const option of ['byChar','byWord']) {
    const missing=textPlan(option,'abc','XYZ');
    assert.deepEqual([missing.mode,missing.reason,missing.type,missing.transition.durationMs,missing.matches],
      ['authored-fallback','no-text-pair','push',900,[]]);
  }
  const morph={type:'morph',morphOption:'byObject'};
  assert.deepEqual(playback(morph,{},[b],[a]).matches,[{from:'3',to:'7',scale:'0.5 2',translate:'-45% -50%'}]);
  for (const previous of [[a,{...a,id:'4'}],[{...b,name:'unrelated'}],[{...b,hidden:true}],[]]) {
    assert.equal(playback(morph,{type:'push'},[b],previous).mode,'authored-fallback');
  }
  const matrix=doc('48');
  for (const [i,s] of matrix.ast().presentation.slides.entries()) {
    const p=plan(matrix,i+1);
    assert.ok(p.writable);
    if (['blinds','wheel','wipe','pull'].includes(s.transition.type)) assert.equal(p.mode,'direct');
    if (p.mode==='fade') assert.equal(p.type,'fade');
  }
});

test('K184 58 native auto-reverse, repeat, easing and cancellation round trip through one editor', async()=>{
  const d=doc('58');
  const command={kind:'presentation.addAnimation',slideId:'256',shapeId:'5',preset:'fly-in',trigger:'onClick',
    accelerate:25,decelerate:10,autoReverse:true,durationMs:600,repeatTimes:2};
  assert.throws(()=>d.apply({...command,autoReverse:'yes'}),/autoReverse/);
  const timing=deck=>read(deck,{scope:'timing',detail:true,page:1}).pptx;
  withoutArchives(()=>d.apply(command));
  const live=timing(d), effect=live.animations.items[0];
  assert.equal(effect.autoReverse,true);
  assert.equal(live.schedule.items[0].end,2400);
  assert.equal(live.playbackEffects.items[0].playback,'direct');
  const update={kind:'presentation.updateAnimation',slideId:'256',animationId:effect.id};
  withoutArchives(()=>d.apply({...update,autoReverse:false}));
  assert.equal(timing(d).schedule.items[0].end,1200);
  d.undo();
  const cold=reopen(d);
  assert.deepEqual(timing(cold).animations,live.animations);
  const {pptxEffectPlayback:mode}=await from('pptx-shared','pptx-timeline.js');
  for(const presetSubtype of [1,2,3,4,6,8,9,12]) {
    assert.equal(mode({...effect,presetSubtype}),'direct');
    withoutArchives(()=>d.apply({...update,presetSubtype}));
    const projection=timing(d).animations.items[0];
    assert.deepEqual(projection,{...effect,presetSubtype});
    assert.deepEqual(timing(reopen(d)).animations.items[0],projection);
  }
  assert.equal(mode({...effect,presetSubtype:5}),'vertical-fallback');
  assert.throws(()=>d.apply({...update,presetSubtype:5}),/presetSubtype/u);
  assert.equal(mode({...effect,preset:'unknown'}),'appear-fallback');
  assert.equal(mode({presetClass:'path'}),'unavailable');
});

test('K275 finite routes align pausing movie frames and the mixed sample stream across pages and over repeats',async()=>{
  const {pptxVideoRoute:route,pptxVideoTime:time,pptxInsertAudioPauses:insert}=await from('pptx-shared','pptx-timeline.js');
  const result=route('route 2 1 2;pause 1 1 2;pause 1 3 1;pause 2 0 2;end 3 2;1.5 1 2',[3,4],2);
  assert.equal(result.total,28);
  assert.deepEqual(result.pages.map(p=>[p.page,p.duration,p.output]),[[1,4,7],[0,3,5],[1,2,2]]);
  assert.equal(result.events,'1.5 1 2');
  const samples=Float32Array.from({length:14},(_,i)=>i+1);
  insert(samples,1,result.pages.map(p=>({duration:p.output,pauses:p.pauses})));
  assert.deepEqual([...samples],[1,0,0,2,3,0,4,0,0,5,6,7,8,9]);
  assert.deepEqual([0,1,2,3,4,5,6,7].map(n=>time(n,result.pages[0].pauses)),[0,1,1,1,2,3,3,4]);
  for(const source of ['route 3','route 0','route 1;route 2','end 2 1;end 2 2','pause 0 1 2','pause 1 3 1','pause 1 1 0',
    'pause 1 2 3;pause 1 1 2','pause 1 1 1800001','end 3 22']) assert.throws(()=>route(source,[3,4],1));
  for(const rounds of [0,undefined,Infinity,1.5,101]) assert.throws(()=>route('',[3000],rounds));
});

test('K225 pinned output, live edits, scoped reversal and foreground reads are isolated even under backpressure',async()=>{
  const d=doc('07'), width=360, {snapshot,revision}=read(d,{});
  const request={snapshot,width,slideIds:['256','257','256']};
  const png=page=>renderPage(d,{page,width,output:'print'}).metadata.sha256;
  const a=png(1),b=png(2);
  d.clearPageCache();
  const pages=[];
  const ready=Promise.withResolvers(),sink=Promise.withResolvers();
  const printing=d.exportPages(request,async page=>{
    pages.push([page.snapshot,page.revision,page.metadata.sha256]);
    ready.resolve();
    await sink.promise;
  });
  const ctrl=new AbortController(), stalled=Promise.withResolvers();
  const cancel=d.exportPages({...request,signal:ctrl.signal},async()=>{
    stalled.resolve();
    await new Promise(()=>{});
  });
  const closing=d.exportPages(request,()=>sink.promise);
  assert.equal(d.activeExports(),3);
  await assert.rejects(d.exportPages(request,()=>{}),/已满/);
  await Promise.all([ready.promise,stalled.promise]);
  ctrl.abort();
  await assert.rejects(cancel,/abort/iu);
  const stale=d.preview({view:'presentation-print-page',snapshot,slideId:'257',deferred:true});
  const heading=shape(d,'2',1);
  withoutArchives(()=>d.apply({kind:'presentation.setShapeTextCharacters',slideId:'257',shapeId:'2',
    replacements:[{paragraphIndex:0,runIndex:0,expected:heading.text,text:'Live export test'}]}));
  await assert.rejects(stale,/快照/);
  await assert.rejects(d.exportPages(request,()=>{}),/快照/);
  assert.equal(read(d,{scope:'shape',page:2,shapeId:'2'}).pptx.shape.text,'Live export test');
  const updated=png(2);
  assert.notEqual(updated,b);
  for(const page of [1,2,1,2,1,2]) assert.equal(png(page),page===1?a:updated);
  assert.equal(pages.length,1);
  sink.resolve();
  assert.deepEqual(await printing,{snapshot,revision,count:3});
  await closing;
  assert.deepEqual(pages,[a,b,a].map(sha=>[snapshot,revision,sha]));
  assert.equal(d.activeExports(),0);
  const live={...request,snapshot:read(d,{}).snapshot};
  const last=d.exportPages(live,()=>assert.fail('closed output'));
  d.close();
  await assert.rejects(last,/abort/iu);
  assert.equal(d.activeExports(),0);
});
test('K166 XM second adjacent equation, separate symbols, native bases, fraction bar and matrix survive inserting an intervening run',async()=>{
  const input=readFileSync(join(fixtures,'pptx-mokrew-113-adjacent-inline-equation.pptx'));
  const path='ppt/slides/slide1.xml';
  const fragments = xml => xml.match(/<a14:m\b[\s\S]*?<\/a14:m>/gu);
  const parts=unzipSync(input);
  const xml=Buffer.from(parts[path]).toString();
  const [box]=fragments(xml);
  const s='<m:r><m:t>3</m:t></m:r>';
  const f='<m:f><m:num><m:rad><m:deg/>'+box.match(/<m:e>[\s\S]*?<\/m:e>/u)[0]+'</m:rad></m:num><m:den><m:m><m:mr><m:e>'+s+'</m:e><m:e>'+s+'</m:e></m:mr></m:m></m:den></m:f>';
  const second=box.replace(/<m:sSup>[\s\S]*?<\/m:sSup>/u,f);
  parts[path]=Buffer.from(xml.replace(box,box+second));
  const deck=open('adjacent.pptx',zipSync(parts));
  const target={slideId:'256',shapeId:'2'};
  const math=deck=>read(deck,{scope:'math',...target}).pptx.equations.items;
  const [left,right]=math(deck).map(item=>item.text);
  const change={kind:'presentation.insertTextToken',...target,
    token:{kind:'betweenEquations',paragraph:0,equation:0,left,right,text:' 与 '}};
  const before=deck.ast();
  const inspect=deck=>read(deck,{scope:'layout',page:1,shapeId:'2'}).pptx.boxes.items[0];
  withoutArchives(()=>{
    assert.throws(()=>deck.apply({...change,token:{...change.token,right:'stale'}}),/changed/u);
    deck.apply(change);
    assert.throws(()=>deck.apply(change),/changed/u);
    assert.deepEqual(math(deck).map(item=>item.text),[left,right]);
    assert.deepEqual(shape(deck,'2').textBody.paragraphs[0].runs.map(r=>r.text),['Expression: ',left,' 与 ',right,' remains editable.']);
    deck.undo();
    assert.equal(deck.ast(),before);
    deck.redo();
  });
  const layout=inspect(deck);
  assert.equal(layout.lines.length,1);
  const [first,other]=layout.lines[0].equations;
  assert.notEqual(first.id,other.id);
  assert.equal(first.baseline[0].y,other.baseline[0].y);
  assert.deepEqual(other.rules.map(item=>item.kind),['radical','fraction']);
  const image=renderPage(deck,{page:1,width:1600});
  const {loadImage,createCanvas}=await import('@napi-rs/canvas');
  const png=await loadImage(image.bytes),ctx=createCanvas(png.width,png.height).getContext('2d');
  ctx.drawImage(png,0,0);
  const [l,,r]=other.rules[1].polygon, size=deck.ast().presentation.slideSize;
  const at=point=>[point.x*png.width/size.width,point.y*png.height/size.height];
  const [x,y]=at(l),[rightX,bottomY]=at(r);
  const length=Math.floor(rightX-x)-4;
  const strip=ctx.getImageData(Math.round(x)+2,Math.floor((bottomY+y)/2),length,1);
  assert.ok(length>10 && strip.data.filter((v,i)=>i%4===0 && v<155).length>length*.9);
  const bytes=deck.serialize();
  assert.deepEqual(fragments(Buffer.from(unzipSync(bytes)[path]).toString()),[box,second]);
  const cold=open('restored.pptx',bytes);
  assert.deepEqual(math(cold),math(deck));
  assert.deepEqual(inspect(cold).lines,layout.lines);
  assert.equal(renderPage(cold,{page:1,width:1600}).metadata.sha256,image.metadata.sha256);
});

test('K129 73 independent layer alpha, soft edge, shadow, glow, mirror and absence of ghost pixels after a move',async()=>{
  const d=doc('73'),s=shape(d,'4');const defs=[['outerShdw',{radius:8,color:'#19263b',opacity:85,direction:0,distance:22}],['softEdge',{radius:12}],['glow',{radius:10,color:'#e1184a',opacity:100}],['reflection',{radius:2,opacity:65,distance:4,extent:60}]];const preview=deck=>deck.preview({view:'pptx-agent-page',selector:{page:1,width:1200}});const {loadImage,createCanvas}=await import('@napi-rs/canvas');const inspect=async image=>{const png=await loadImage(image.bytes), ctx=createCanvas(png.width,png.height).getContext('2d');ctx.drawImage(png,0,0);const ratio=png.width/d.ast().presentation.slideSize.width;const {x,y,width:w,height:h}=s.bounds;return [[.5,.5],[1.10,.5],[-.03,.5],[.5,1.25],[.02,.5]].map(([a,b])=>[...ctx.getImageData(Math.round((x+a*w)*ratio),Math.round((y+b*h)*ratio),1,1).data].slice(0,3));};
  const original=preview(d), base=await inspect(original);
  const target={slideId:'256',shapeId:'4'};
  const stages=[];
  for (const [effect,settings] of defs) {
    withoutArchives(()=>d.apply({kind:'presentation.setShapeEffect',...target,effect,settings}));
    const img=preview(d);
    assert.equal(img.metadata.limitations.includes('effects:4'),false);
    assert.ok(img.metadata.visualExtents.some(e=>e.shapeId==='4'&&e.polygon[1].x>s.bounds.x+s.bounds.width));
    stages.push(await inspect(img));
  }
  const [shadow,soft,glow,mirror]=stages;
  assert.ok(shadow[1][2]<120 && shadow[1][2]>shadow[1][0]);
  assert.ok(soft[4][1]>base[4][1]+20);
  assert.ok(glow[2][0]>glow[2][1]+20);
  assert.ok(mirror[3][0]>mirror[3][1]+20);
  const bytes=preview(d).metadata.sha256;
  assert.equal(preview(reopen(d)).metadata.sha256,bytes);
  d.apply({kind:'presentation.setShapeTransform',...target,bounds:{...s.bounds,y:5000000}});
  const moved=await inspect(preview(d));
  assert.deepEqual(moved[1],base[1]);
  assert.deepEqual(moved[2],base[2]);
  d.undo();
  assert.equal(preview(d).metadata.sha256,bytes);
});

test('K266 51 | embedded workbook values and their shared poster are one reversible AST transaction', async () => {
  const {parseChartWorkbookAst} = await from('document','drawing/chartWorkbook.js');
  const d = doc('51'), initial = d.ast(), original = d.entries();
  const part = 'ppt/embeddings/valve-workbook.xlsx', poster = 'ppt/media/ole-workbook.png';
  const ref = {slideId:'256',shapeId:'4'};
  const selected = d => read(d,{scope:'shape',...ref,detail:true,limit:64}).pptx.shape.embeddedObject;
  const value = d => selected(d).workbook.cells.items.find(c => c.sheet === 'Review' && c.cell === 'C4').value;
  const change = {sheet:'Review',cell:'C4',expected:17,value:28};
  const cmd = {kind:'presentation.setEmbeddedWorkbookCells',...ref,changes:[change]};
  const readPoster = d => d.readPreviewResource(selected(d).fallback.resourceId).bytes;
  const untouched = d => {
    assert.equal(value(d),17);
    assert.deepEqual(readPoster(d), original.get(poster));
  };
  let picture, preview;
  withoutArchives(() => {
    untouched(d);
    for (const override of [{shapeId:'5'}, {slideId:'257'}, {changes:[change,change]},
      {changes:[change,{...change,cell:'B1'}]}, {changes:[{...change,value:'42'}]}]) {
      assert.throws(() => d.apply({...cmd,...override}));
      assert.equal(d.ast(),initial);
    }
    const plan = d.preflight(cmd);
    d.apply(cmd);
    assert.equal(value(d),28);
    preview = selected(d).fallback.resourceId;
    assert.notEqual(preview,poster);
    assert.deepEqual(plan.changedParts, ['[Content_Types].xml',part,preview,'ppt/slides/_rels/slide1.xml.rels']);
    picture = readPoster(d);
    assert.notDeepEqual(picture,original.get(poster));
    assert.deepEqual(d.readPreviewResource(poster).bytes,original.get(poster));
    const after = d.ast();
    assert.throws(() => d.apply(cmd),/Stale/u);
    assert.equal(d.ast(),after);
    d.undo();
    untouched(d);
    assert.throws(() => d.readPreviewResource(preview));
    d.redo();
    assert.deepEqual(readPoster(d),picture);
    d.apply({...cmd,changes:[{...change,expected:28,value:37},{sheet:'Review',cell:'A1',expected:'Reading review and validation',value:'新标题'}]});
    assert.equal(value(d),37);
    assert.notDeepEqual(readPoster(d),picture);
    assert.equal(selected(d).fallback.resourceId, preview);
  });
  const saved = d.preview({view:'presentation-attachment',...ref});
  const book = parseChartWorkbookAst(Buffer.from(saved.base64,'base64'));
  assert.equal(book.sheets[0].cells.C4.value,37);
  assert.equal(book.sheets[0].cells.A1.value,'新标题');
  for (const mode of ['full','incremental']) {
    const cold = reopen(d,mode), entries = cold.entries();
    assert.equal(value(cold),37);
    assert.deepEqual(readPoster(cold),readPoster(d));
    assert.deepEqual([...entries].filter(([path,bytes]) => !bytes.equals(original.get(path) ?? Buffer.alloc(0))).map(([path])=>path).sort(),
      ['[Content_Types].xml',part,preview,'ppt/slides/_rels/slide1.xml.rels']);
    assert.ok([...original.keys()].every(path => entries.has(path)));
    cold.apply({...cmd,changes:[{...change,expected:37,value:64}]});
    assert.equal(value(reopen(cold)),64);
    assert.equal(selected(cold).fallback.resourceId,preview);
  }
  d.undo();
  d.undo();
  untouched(d);
  assert.deepEqual(d.entries(),original);
});

test('K229 K230 controlled heading, table, point and shared image changes agree at both public entries', () =>
  withCoreService(async ({openCopy}) => {
    const {verifyEdits} = await import('./pptx-edit-fidelity.mjs');
    await verifyEdits(openCopy,process.argv[3]);
  }));

test('K154 K161 V13 changing only B3 updates the native source, agent point, cache, label and bar height atomically', async () => {
  const base=readFileSync(join(fixtures,'powerpoint-interop/V013-edited-chart-and-workbook.pptx'));const d=open('v13.pptx',base);const sel={slideId:'257',shapeId:'5'};const chart=d=>shape(d,'5',1);const change={kind:'presentation.setChartData',...sel,series:[{index:0,values:[137,83,50]}, {index:1,values:[40,35,46]}]};
  const {parseChartWorkbookAst} = await from('document','drawing/chartWorkbook.js');
  const check = (deck, value) => {
    const query=read(deck,{...sel,scope:'chart',pointIndex:1,address:'Chart Data!B3'}).pptx.chart;
    const implicit=read(deck,{...sel,scope:'chart',pointIndex:1}).pptx.chart;
    assert.deepEqual(implicit.sourceCell,query.sourceCell);
    assert.deepEqual(implicit.pointSource,{...query.sourceCell,matchesCache:true});
    const paired=read(deck,{...sel,scope:'chart',seriesIndex:1,pointIndex:1,address:'Chart Data!B3'}).pptx.chart;
    assert.equal(paired.pointSource.reference,'C3');
    assert.equal(paired.pointSource.value,35);
    assert.equal(paired.sourceCell.reference,'B3');
    assert.equal(query.series.selectedPoint.value,value);
    assert.equal(query.sourceCell.value,value);
    assert.equal(query.series.valueFormula,"'Chart Data'!$B$2:$B$4");
    assert.deepEqual(chart(deck).series.map(s=>s.values),[[137,value,50],[40,35,46]]);
    assert.equal(chart(deck).chartAppearance.labels.showValue,true);
    const p=read(deck,{...sel,scope:'layout',detail:true}).pptx.charts[0].items.find(p=>p.kind==='point'&&p.seriesIndex===0&&p.pointIndex===1).polygon;
    return p[2].y-p[0].y;
  };
  const prior = check(d,38), before=d.ast();
  withoutArchives(()=> {
    d.apply(change);
    assert.ok(Math.abs(check(d,83)/prior - 83/38)<0.001);
    d.undo();
    assert.equal(d.ast(),before);
    assert.equal(check(d,38),prior);
    d.redo();
  });
  try {
    globalThis.__pptxWorkbookWrite=()=>{ throw new Error('V13 failed workbook write') };
    assert.throws(()=>d.serialize({archiveMode:'full'}),/V13 failed workbook write/u);
  } finally { delete globalThis.__pptxWorkbookWrite }
  assert.ok(check(d,83)>prior);
  const saved=d.serialize({archiveMode:'full'});
  const parts=unzipSync(saved);
  assert.equal(parseChartWorkbookAst(parts[chart(d).sourceWorkbook.partPath]).sheets[0].cells.B3.value,83);
  const cache = Buffer.from(parts[chart(d).partPath]).toString();
  assert.match(cache,/<c:pt idx="1"><c:v>83<\/c:v>/u);
  const cold=open('V13-retry.pptx',saved);
  assert.equal(check(cold,83),check(d,83));
  if(process.argv[3])writeFileSync(join(process.argv[3],'V13-retry.pptx'),saved);
});
test('K111 K119 Chinese closing punctuation, word wrapping, NBSP, hanging and long identifier boundaries across scale', () => {
  const linesCases=[
 ['甲乙丙丁戊己庚）甲乙丙丁戊己庚，甲乙丙丁戊己庚辛',195],
 ['编号1234567890123456甲乙丙丁戊己庚辛',235],
 ['甲乙丙丁（温度）读数，ＡＢＣ。',125],
 ['甲乙丙丁A\u00a0B复核',130],
 ['甲乙丙丁ABCDEF验证',157,'latinLnBrk="1"'],
 ['甲乙丙丁戊己，校验',146,'hangingPunct="1"']
];
const initial=unzipSync(bytes('73'));
const slide='ppt/slides/slide1.xml', source=Buffer.from(initial[slide]).toString();
const template=source.match(/<p:sp>[\s\S]*?<\/p:sp>/u)[0];
const fragments=linesCases.map(([content,width,opts='hangingPunct="0"'],k)=>template.replace('id="2"','id="'+(k+2)+'"')
 .replace('x="640000" y="350000"','x="'+(k%3*307+16)*12700+'" y="'+(Math.floor(k/3)*245+28)*12700+'"')
 .replace('cx="10500000" cy="560000"','cx="'+width*12700+'" cy="2667000"')
 .replace('<a:bodyPr/>','<a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0"><a:noAutofit/></a:bodyPr>')
 .replace('<a:p>','<a:p><a:pPr '+opts+'/>')
 .replace('sz="3000" b="1"','sz="2400" lang="zh-CN"')
 .replace('</a:rPr>','<a:latin typeface="Arial"/><a:ea typeface="PingFang SC"/></a:rPr>')
 .replace('Inspection marker effects',content));
initial[slide]=Buffer.from(source.replace(/<p:sp>[\s\S]*?<\/p:spTree>/u,fragments.join('')+'</p:spTree>'));
const deck=open('critical.pptx',zipSync(initial)); const view=(deck,width)=>linesCases.map(([content],i)=>read(deck,{scope:'layout',page:1,shapeId:String(i+2),width}).pptx.boxes.items[0].lines.map(l=>content.slice(l.start,l.end)));
  const expected=[['甲乙丙丁戊己庚）','甲乙丙丁戊己庚，','甲乙丙丁戊己庚辛'],['编号','1234567890123456','甲乙丙丁戊己庚辛'],
    ['甲乙丙丁','（温度）读','数，ＡＢ','Ｃ。'],['甲乙丙丁','A\u00a0B复核'],['甲乙丙丁ABC','DEF验证'],['甲乙丙丁戊己，','校验']];
  for(const width of [480,960,1920]) {
    assert.deepEqual(view(deck,width),expected);
    assert.equal(textMetrics(deck,1,'7',width).overflow.x,0);
  }
  assert.deepEqual(view(reopen(deck),960),expected);
  if(process.argv[3])writeFileSync(join(process.argv[3],'Chinese.pptx'),zipSync(initial));
});

test('K237 missing, partial, stale, damaged, cross-version or AST-bypassing evidence never authorizes release',async () => {
  const {classifyRelease} = await import('./pptx-core-evidence.mjs');
  const rows=[{id:'001',state:'reviewed',freshExecution:true}];
  const verdict=(rows,issues=[],errors=[],missing=[])=>classifyRelease(rows,missing,errors,issues);
  assert.equal(verdict(rows).release,'requires-review');
  for (const kind of ['content-loss','incorrect-revision','source-damage','ast-bypass','local-display']) {
    const issue={kind,id:'001',detail:'controlled negative case'};
    const {release,risks}=verdict(rows,[issue]);
    assert.equal(release,'blocked');
    assert.deepEqual(risks[kind],[issue]);
  }
  assert.throws(()=>verdict(rows,[{kind:'source-damage',id:'999',detail:'unmapped'}]));
  for (const state of ['missing-evidence','partial','pending','not-testable'])
    assert.equal(verdict([{...rows[0],state}]).release,'blocked');
  assert.equal(verdict([{...rows[0],freshExecution:false}]).release,'blocked');
  assert.equal(verdict(rows,[],['transaction-violation']).release,'blocked');
  assert.equal(verdict(rows,[],[],['multimedia']).release,'blocked');
});

test('K237 K280 identify explicit cases after ranges without granting intermediate or failed checks', async () => {
  const { loggedPptxCases } = await import('./pptx-core-evidence.mjs');
  const results = loggedPptxCases(['✔ K004/007–009/013 one test', '✖ K008/010 failed',
    'K011 skipped', '✔ K017 K015–017 combined', '✔ K0001 malformed']);
  assert.deepEqual([...results.keys()].sort(), ['004','007','009','013','015','017']);
  assert.equal(results.get('013')[0].entry,'core-ast.log#L1');
});

test('K227/277 corpus permissions and digest must match before opening a real sample', async () => {
  const {authorizedPptxSample,collectPptxCorpus} = await import('./pptx-core-evidence.mjs');
  const { createHash } = await import('node:crypto');
  const area = mkdtempSync(join(tmpdir(),'pptx-corpus-'));
  try {
    const value = bytes('07');
    const entry = {path:join(area,'fixture.pptx'),permissionReference:'integration test only',
      allowLocalRead:true,allowCopy:false,tags:['charts'],sha256:createHash('sha256').update(value).digest('hex')};
    writeFileSync(entry.path,value);
    for(const invalid of [{allowLocalRead:false},{permissionReference:''},{sha256:'0'.repeat(64)},{tags:['invalid']}]){
      assert.throws(()=>authorizedPptxSample({...entry,...invalid}));
    }
    assert.deepEqual(authorizedPptxSample(entry).bytes,value);
    const manifest=join(area,'manifest.json');
    writeFileSync(manifest,JSON.stringify([entry]));
    await assert.rejects(collectPptxCorpus(tree,area,area,'test',manifest),/count an existing sample twice/u);
    const inventory=await collectPptxCorpus(tree,area,area,'test');
    assert.equal(inventory.coverage.charts.missingReal,true);
    assert.equal(inventory.samples[0].category,'synthetic');
    assert.ok(!JSON.stringify(inventory).includes(entry.path));
  } finally { rmSync(area,{recursive:true,force:true}) }
});

test('K234 | a media click targets the native player and survives save without a synthetic link',()=>{
  const d=doc('55');
  const set=(shapeId,event='click')=>({kind:'presentation.setShapeAction',slideId:'256',shapeId,event,action:{kind:'media'}});
  const initial=d.ast();
  const verify=deck=>{
    for(const id of ['90','91']){
      const e=shape(deck,id);
      assert.equal(e.clickAction.kind,'native');
      assert.equal(e.clickAction.actionSetting.kind,'media');
      assert.equal(e.clickAction.rawAction,'ppaction://media');
      assert.equal(e.clickAction.relationshipId,undefined);
      assert.equal(e.resourceId,initial.presentation.slides[0].elements.find(e=>e.id===id).resourceId);
      assert.equal(e.playback.autoplay,false);
    }
    assert.equal(shape(deck,'90').mediaCaptions.length,1);
  };
  withoutArchives(()=>{
    assert.throws(()=>d.apply(set('2')),/require an audio or video/u);
    assert.throws(()=>d.apply(set('90','hover')),/require an audio or video/u);
    assert.equal(initial,d.ast());
    d.apply({kind:'document.batch',commands:['90','91'].flatMap(shapeId=>[
      {kind:'presentation.setMediaPlayback',slideId:'256',shapeId,playback:{autoplay:false}},set(shapeId)])});
    verify(d);
    assert.equal(d.apply(set('90')).changed,false);
    d.undo();
    assert.equal(d.ast(),initial);
    d.redo();
  });
  const bytes=d.serialize({archiveMode:'full'});
  const cold=open('click.pptx',bytes);
  try {verify(cold)} finally {cold.close();d.close()}
});

test('K234 playback evidence rejects a shifted click, changed delay, absent media or mismatched file',async()=>{
  const {comparePlayback}=await import('./pptx-show-comparison.mjs');
  const local={version:'test',cases:[{key:'script',sha256:'input',media:[{kind:'audio',id:'7',resource:'track'}],
    events:[{action:'trigger',trigger:'4',target:'5',ms:670,slideId:'256',click:1,opacity:1,start:250,end:670}]}]};
  const candidate=()=>({...structuredClone(local),application:'External',version:'test-control',observer:'negative test'});
  for(const edit of [s=>s.events[0].click++,s=>s.events[0].start+=50,s=>s.media.splice(0),s=>s.events.pop()]){
    const other=candidate();
    edit(other.cases[0]);
    assert.equal((await comparePlayback(local,other,'External')).status,'different');
  }
  const other=candidate();
  other.cases[0].sha256='wrong';
  await assert.rejects(comparePlayback(local,other,'External'),/Wrong playback input/u);
  await assert.rejects(comparePlayback(local,local,'External'),/Missing independent/u);
  const sampled=candidate(), event=sampled.cases[0].events[0];
  sampled.cases[0].recording='screen recording';
  event.interval=[100,850];
  delete event.end;
  const result=await comparePlayback(local,sampled,'External');
  assert.equal(result.status,'inconclusive');
  assert.deepEqual(result.unmeasured.map(x=>x.field),['clock','end']);
  event.interval=[500,400];
  await assert.rejects(comparePlayback(local,sampled,'External'),/sampling interval/u);
});

test('K154 | resolve horizontal or sparse chart positions without following external references',async()=>{
  const {sheetRange,sheetSeriesCell}=await from('document','sheet-layout.js');
  const resolve=(s,i)=>sheetSeriesCell(sheetRange(s),i);
  assert.deepEqual(resolve("'Data''s'!$Z$2:$AB$2",2),{sheet:"Data's",reference:'AB2'});
  assert.deepEqual(resolve('Local!C14:C90',22),{sheet:'Local',reference:'C36'});
  for(const area of ['Local!A2:B3','[Other.xlsx]Tab!A2:A4','A1:B1','Tab!A1'])assert.equal(resolve(area,1),undefined);
});

const workbookEditor = hasWorkbookEditor(tree);
test('K154 | edited chart cells and ordered caches survive save, cold read and undo',async t=>{
  const d=open('V13.pptx',readFileSync(join(fixtures,'powerpoint-interop/V013-edited-chart-and-workbook.pptx')));
  try {
    const before=d.ast();
    withoutArchives(()=>d.apply({kind:'presentation.setChartData',slideId:'257',shapeId:'5',
      series:[{index:0,values:[137,83,50]},{index:1,values:[40,35,46]}]}));
    const edited=d.ast();
    const check=async value=>{
      const cold=reopen(d);
      try {
        const chart=shape(cold,'5',1);
        assert.equal(chart.series[1].valueFormula,"'Chart Data'!$C$2:$C$4");
        assert.deepEqual(chart.series.map(s=>s.values),[[137,value,50],[40,35,46]]);
        assert.deepEqual(chart.series[0].categories,['QA pier','Outer Bay','Tide Beacon']);
        await checkEmbeddedCells(cold.readPart(chart.sourceWorkbook.partPath),'Chart Data',
          {A2:'QA pier',B2:137,B3:value,B4:50,C2:40,C3:35,C4:46});
      } finally {cold.close()}
    };
    await check(83);
    const bridge=workbookEditor?await import('./pptx-chart-workbook.mjs'):undefined;
    const data=bridge?.exportPlottedWorkbook(d,'257','5');
    assert.equal(d.ast(),edited);
    d.undo();
    assert.equal(d.ast(),before);
    await check(38);
    await t.test('XLSX plot export preserves local references and rejects a stale cache',{skip:!workbookEditor},()=>{
      const {exportPlottedWorkbook,readPlottedWorkbook}=bridge;
      assert.throws(()=>exportPlottedWorkbook(d,'256','5'),/native embedded chart/u);
      const plot=readPlottedWorkbook(data);
      assert.deepEqual(plot.series.map(s=>s.values),[[137,83,50],[40,35,46]]);
      assert.equal(plot.series[1].valueFormula,"'Chart Data'!$C$2:$C$4");
      assert.deepEqual(plot.series[0].categories,['QA pier','Outer Bay','Tide Beacon']);
      const parts=unzipSync(data);
      const xml='xl/charts/chart1.xml';
      const cached=Buffer.from(parts[xml]).toString();
      assert.ok(cached.includes('>83<'));
      parts[xml]=Buffer.from(cached.replace('>83<','>91<'));
      assert.throws(()=>readPlottedWorkbook(zipSync(parts)),/Plot mismatch at B3/u);
      assert.equal(readPlottedWorkbook(exportPlottedWorkbook(d,'257','5')).series[0].values[1],38);
    });
  } finally {d.close()}
});

test('K154/231/278 | distinguish an external OLE chart from a missing local workbook and reject direct edits',async t=>{
  const bridge=workbookEditor?await import('./pptx-chart-workbook.mjs'):undefined;
  const d=open('V13.pptx',readFileSync(join(fixtures,'powerpoint-interop/V013-edited-chart-and-workbook.pptx')));
  const slideId='257',shapeId='5';
  const change=n=>({kind:'presentation.setChartData',slideId,shapeId,series:[
    {index:0,values:[137,83,50]},{index:1,values:[40,n,46]}]});
  d.apply(change(35));
  const stale=bridge?.exportPlottedWorkbook(d,slideId,shapeId);
  d.apply(change(67));
  const current=bridge?.exportPlottedWorkbook(d,slideId,shapeId);
  const plot=unzipSync(d.serialize({archiveMode:'full'}))[shape(d,shapeId,1).partPath];
  d.undo();
  d.apply({kind:'presentation.duplicateShape',slideId,shapeId});
  const compiled=d.serialize({archiveMode:'full'});
  const duplicated=open('duplicate.pptx',compiled);
  const copy=duplicated.ast().presentation.slides[1].elements.find(e=>e.type==='chart'&&e.id!==shapeId);
  const parts=unzipSync(compiled);
  duplicated.close();
  d.close();
  // Synthetic vendor input for the parser. Only actual External files are used
  // by the separate interoperability report.
  const rels=copy.partPath.replace('/charts/','/charts/_rels/')+'.rels';
  const target='/absent/plot.xlsx';
  const internal=Buffer.from(parts[rels]).toString().replace('/package" Target=', '/oleObject" Target=');
  const ole=internal.replace(/Target="[^"]+"/u,'Target="'+target+'" TargetMode="External"');
  parts[rels]=Buffer.from(ole);
  parts[copy.partPath]=Buffer.from(Buffer.from(plot).toString().replaceAll("'Chart Data'!", "'[plot.xlsx]Chart Data'!"));
  const linked=open('linked.pptx',zipSync(parts));
  const state=linked.ast();
  withoutArchives(()=>{
    const source=read(linked,{scope:'chart',slideId,shapeId:copy.id}).pptx.chart.source;
    assert.equal(source.kind,'external');
    assert.equal(source.target,target);
    assert.equal(shape(linked,copy.id,1).editableData,false);
    assert.throws(()=>linked.apply({...change(90),shapeId:copy.id}));
  });
  assert.equal(linked.ast(),state);
  await t.test('XLSX plot import requires a matching workbook and restores the original in one transaction',{skip:!workbookEditor},()=>{
    const reconcile=(name,data)=>bridge.reconcilePlottedWorkbook(linked,slideId,shapeId,copy.id,name,data);
    assert.throws(()=>reconcile('other.xlsx',current),/Unexpected external/u);
    assert.throws(()=>reconcile('plot.xlsx',stale),/disagree/u);
    assert.equal(linked.ast(),state);
    reconcile('plot.xlsx',current);
    assert.equal(shape(linked,copy.id,1),undefined);
    assert.equal(shape(linked,shapeId,1).workbookAst.sheets[0].cells.C3.value,67);
    linked.undo();
    assert.equal(linked.ast(),state);
    linked.redo();
    const saved=linked.serialize({archiveMode:'full'});
    const cold=open('embedded.pptx',saved);
    assert.equal(shape(cold,shapeId,1).series[1].values[1],67);
    assert.equal(shape(cold,copy.id,1),undefined);
    assert.ok(!Object.values(unzipSync(saved)).some(data=>Buffer.from(data).includes(target)));
    cold.close();
  });
  linked.close();
  parts[rels]=Buffer.from(internal);
  const binary=open('ole.pptx',zipSync(parts));
  assert.equal(shape(binary,copy.id,1).sourceWorkbook.kind,'missing');
  binary.close();
});

test('K231/278 | require native External edits and keep deferred applications separate',async()=>{
  const {vendorCoverage,requiredObjects}=await import('./pptx-vendor-rounds.mjs');
  const rows=requiredObjects.map(kind=>({kind,vendor:'External',status:'edited-and-reopened',generations:[]}));
  assert.deepEqual(vendorCoverage(rows).pending,[['External','chart']]);
  rows.find(r=>r.kind==='chart').editedInChartDataWindow=true;
  assert.deepEqual(vendorCoverage(rows).pending,[]);
  assert.deepEqual(vendorCoverage(rows,true).pending,requiredObjects.map(k=>['PowerPoint',k]));
  rows.find(r=>r.kind==='animation').status='preserved-only';
  assert.deepEqual(vendorCoverage(rows).pending,[['External','animation']]);
});

test('K231/278 | identical files and standalone spreadsheet edits are insufficient for an external chart round trip',async()=>{
  const {verifyVendorRounds}=await import('./pptx-vendor-rounds.mjs');
  const {createHash}=await import('node:crypto');
  const area=mkdtempSync(join(tmpdir(),'pptx-external-check-'));
  try{
    const deck=doc('07');
    deck.apply({kind:'presentation.setChartData',slideId:'257',shapeId:'5',series:[
      {index:0,values:[42,83,50]},{index:1,values:[40,35,46]}]});
    const content=deck.serialize({archiveMode:'full'});
    deck.close();
    const before={file:'slide.pptx',sha256:createHash('sha256').update(content).digest('hex')};
    writeFileSync(join(area,before.file),content);
    const file=join(area,'list.json');
    const row={kind:'chart',vendor:'External',version:'test 0',observer:'negative test',expected:67,
      before,saved:before,editedInChartDataWindow:true};
    const run=changes=>{
      writeFileSync(file,JSON.stringify([{...row,...changes}]));
      return verifyVendorRounds(file,area,open);
    };
    assert.throws(()=>run({}),/re-save without an external/u);
    assert.throws(()=>run({editedInChartDataWindow:false}));
    assert.throws(()=>run({saved:{...before,sha256:'0'.repeat(64)}}),/Unexpected chart generation/u);
  }finally{rmSync(area,{recursive:true,force:true})}
});

// Supply S1 from WM-P046 (External changed the first North Pier reading to 43).
// Replay the *actual saved file* at both sides of the writer's staging step.
// Only the disposable session file changes. This test never launches External.
if (process.env.MOKREW_PPTX_EXTERNAL_EDIT) test('AB-06 | External S1 wins before staging and immediately before atomic rename', async () => {
  const { createHash } = await import('node:crypto');
  const sha = bytes => createHash('sha256').update(bytes).digest('hex');
  const peer = readFileSync(process.env.MOKREW_PPTX_EXTERNAL_EDIT);
  const output = resolve(process.argv[3]);
  const input = bytes('01');
  const record = { build: readFileSync(join(tree, 'tree-lock.sha256'), 'utf8').trim(), source: sha(input), external: sha(peer), trials: [] };
  const inspect = d => ({
    value: read(d, { scope:'table', page:3, shapeId:'5', cellId:'5:cell:1:1' }).pptx.cell.text,
    title: read(d, { scope:'shape', page:1, shapeId:'2', detail:true }).pptx.shape.name,
    series: read(d, { scope:'chart', page:4, shapeId:'5' }).pptx.chart.series.points.items.map(p => p.value),
  });
  const cold = data => {
    const d = open('independent-copy.pptx', data);
    try { return inspect(d); } finally { d.close(); }
  };
  const current = record.peer = cold(peer);
  const initial = record.initial = cold(input);
  assert.equal(current.value, '43');
  assert.equal(initial.value, '42');
  assert.deepEqual(initial.series, current.series);
  await withCoreService(async ({ openCopy, files, area }) => {
    for (const stage of ['before-save','before-rename']) {
      const { id, d, path, call, edit, status } = await openCopy('AB06-' + stage, '01');
      const title = 'Mokrew retained ' + stage;
      const name = value => ({kind:'presentation.setShapeName',slideId:'256',shapeId:'2',name:value});
      await edit(name(title));
      const prior = await status();
      const ast = d.ast();
      assert.equal(prior.dirty, true);
      assert.deepEqual(inspect(d), { ...initial, title });
      assert.deepEqual(readFileSync(path), input);
      const io = files.files;
      let writes = 0;
      const competingWrite = () => {
        assert.deepEqual(readFileSync(path), input);
        io.atomicWrite(path, peer, 0o600);
        writes++;
      };
      if (stage === 'before-save') competingWrite();
      else files.files = { ...io, atomicWrite(target, payload, mode, check) {
        if (target !== path) return io.atomicWrite(target, payload, mode, check);
        io.atomicWrite(target, payload, mode, (...args) => {
          assert.equal(typeof check, 'function');
          competingWrite();
          check(...args);
        });
      } };
      try { await assert.rejects(() => call('save'), { code:'pptx-save-conflict' }); }
      finally { files.files = io; }
      assert.equal(writes, 1);
      assert.deepEqual(readFileSync(path), peer);
      assert.deepEqual(cold(readFileSync(path)), current);
      const pending = await status();
      assert.strictEqual(d.ast(), ast);
      for (const key of ['path','version','cursor','cleanCursor','dirty','canUndo','astRevision']) assert.equal(pending[key], prior[key], key);
      assert.deepEqual(readdirSync(area).filter(f => f.endsWith('.tmp')), []);
      const occupied = join(area, 'existing-' + stage + '.pptx');
      writeFileSync(occupied, peer);
      await assert.rejects(() => call('save',{path:occupied}), /已存在/u);
      assert.deepEqual(readFileSync(occupied), peer);
      assert.ok((await status()).dirty);
      const draft = join(area, 'draft-' + stage + '.pptx');
      await edit(name(title + ' retry'));
      await call('save', {path:draft});
      assert.equal((await status()).dirty, false);
      const saved = readFileSync(draft);
      assert.deepEqual(cold(saved), { ...initial, title:title + ' retry' });
      assert.deepEqual(readFileSync(path), peer);
      assert.deepEqual(readFileSync(occupied), peer);
      assert.deepEqual(readFileSync(process.env.MOKREW_PPTX_EXTERNAL_EDIT), peer);
      assert.deepEqual(bytes('01'), input);
      writeFileSync(join(output, 'AB06-' + stage + '.pptx'), saved);
      record.trials.push({ stage, conflict:'pptx-save-conflict', retained:pending.dirty, disk:sha(readFileSync(path)),
        occupied:sha(readFileSync(occupied)), draft:sha(saved), reopened:cold(saved) });
    }
  });
  writeFileSync(join(output, 'AB06.json'), JSON.stringify(record,null,2)+'\n');
});

function expandedDeck(count) {
  const seed = doc('07');
  try {
    const {slides} = seed.ast().presentation;
    const commands = Array.from({length:count-slides.length},(_,i) => ({
      kind:'presentation.duplicateSlide', slideId:slides[0].id, position:slides.length+i,
    }));
    assert.ok(seed.apply({kind:'document.batch',commands}).changed);
    return seed.serialize({archiveMode:'incremental'});
  } finally { seed.close() }
}

const sizes = process.env.MOKREW_PPTX_EXPANDED_DECKS === '1' ? [30,100,300] : [30];
const staged = sizes.map(count => ({label:'07 | '+count+' slides',count,load:() => expandedDeck(count)}));
for (const {label,load,count} of [...staged,...largeInputs()]) test(label+' | staged reads, edit and history', () => {
  const d = open('expanded.pptx',load());
  const pictures = [], archives = [];
  globalThis.__pptxRenderProbe = name => pictures.push(name);
  globalThis.__pptxZipProbe = name => archives.push(name);
  try {
    const initial = d.ast(), {slides} = initial.presentation;
    if (count) assert.equal(slides.length,count);
    else assert.ok(slides.length >= 100);
    const last = slides.at(-1), tail = last.elements.find(shape => shape.textBody?.paragraphs.length);
    if (count) assert.ok(tail);
    const selector = tail ? {scope:'text',slideId:last.id,shapeId:tail.id} : {scope:'slide',slideId:last.id};
    astOnly(() => {
      const roster = read(d,{scope:'slides',limit:10});
      assert.equal(roster.pptx.slides.total,slides.length);
      assert.throws(() => d.preview({view:'pptx-agent-ast',selector,signal:AbortSignal.abort()}),{name:'AbortError'});
      const current = read(d,selector);
      assert.equal(current.snapshot,roster.snapshot);
      if (tail) assert.equal(current.pptx.paragraphs.total,tail.textBody.paragraphs.length);
      else assert.equal(current.pptx.slide.slideId,last.id);
      assert.deepEqual(pictures,[]);
      assert.equal(d.ast(),initial);
    });
    const first = slides[0], target = first.elements.find(shape => shape.type==='shape' && shape.text && !shape.locks?.noTextEdit);
    if (count) assert.ok(target);
    let operation = {kind:'presentation.setSlideHidden',slideId:first.id,hidden:!first.hidden};
    if (target) {
      const segmenter = new Intl.Segmenter('en',{granularity:'grapheme'});
      const end = segmenter.segment(target.text).containing(target.text.length-1);
      const replacement = target.text.slice(0,end.index)+(end.segment==='!' ? '?' : '!');
      operation = {kind:'presentation.replaceText',slideId:first.id,search:target.text,replacement};
    }
    const edited = astOnly(() => d.apply(operation));
    assert.ok(edited.changed);
    assert.deepEqual(pictures,[]);
    assert.deepEqual(archives,[]);
    const changed = d.ast();
    assert.notEqual(initial,changed);
    assert.notEqual(changed.presentation.slides[0],first);
    for (let n=1; n<slides.length; n++) assert.equal(slides[n],changed.presentation.slides[n]);
    astOnly(() => {
      const {layoutHash} = read(d,{scope:'layout',page:1}).pptx;
      for (const width of [240,1280]) {
        const {bytes,metadata} = d.preview({view:'pptx-agent-page',selector:{page:1,width}});
        assert.ok(bytes.length && metadata.width===width);
        assert.equal(metadata.layoutHash,layoutHash);
      }
    });
    assert.ok(pictures.includes('renderPage'));
    if (target) assert.ok(pictures.includes('paintText'));
    assert.deepEqual(archives,[]);
    assert.equal(d.lastCompilation(),undefined);
    const saved = d.serialize({archiveMode:'incremental'});
    assert.equal(calls.filter(name => name==='compilePptxArchive').length,1);
    assert.deepEqual(d.lastCompilation().changedParts,[first.partPath]);
    const checkpoint = [calls.length,pictures.length,archives.length];
    for (let i=0; i<10; i++) {
      assert.ok(d.undo());
      assert.equal(d.ast(),initial);
      assert.ok(d.redo());
      assert.equal(d.ast(),changed);
    }
    assert.deepEqual([calls.length,pictures.length,archives.length],checkpoint);
    const cold = open('reopened.pptx',saved);
    try {
      assert.equal(cold.ast().presentation.slides.length,slides.length);
      if (target) assert.equal(shape(cold,target.id).text,operation.replacement);
      else assert.equal(cold.ast().presentation.slides[0].hidden,operation.hidden);
      assert.equal(cold.ast().presentation.slides.at(-1).id,last.id);
    } finally { cold.close() }
  } finally {
    delete globalThis.__pptxRenderProbe;
    delete globalThis.__pptxZipProbe;
    d.close();
  }
});

test('K096/111 | literal edits retain unchanged colored runs, no-op history and repeated grapheme boundaries', () => {
  const d = open('mixed.pptx',readFileSync(join(fixtures,'arch07-P417-8c10f25f.pptx')));
  const runs = doc => shape(doc, '2').textBody.paragraphs[0].runs;
  const parts = doc => runs(doc).map(r => [r.text, r.color]);
  try {
    const [a,b] = parts(d).map(r => r[1]);
    assert.ok(a && b && a !== b);
    const first = d.state();
    withoutArchives(() => {
      assert.equal(d.apply(replace('ALPHA 417','ALPHA 417')).changed,false);
      assert.deepEqual(d.state(), first);
      for (const [next,l,r] of [
        ['ALPHA 4172','ALPHA ','4172'],['ALPHA 418','ALPHA ','418'],
        ['ALPHA 41','ALPHA ','41'],['NEW ALPHA 417','NEW ALPHA ','417'],
        ['Alpha 417','Alpha ','417'],['ALPHA 4中17','ALPHA ','4中17'],
      ]) {
        d.apply(replace('ALPHA 417',next));
        assert.deepEqual(parts(d),[[l,a],[r,b]]);
        d.undo();
        assert.deepEqual(parts(d),[['ALPHA ',a],['417',b]]);
      }
      d.apply(replace('ALPHA 417','ALPHA 4172'));
      d.apply(replace('ALPHA 4172','ALPHA 4173'));
      d.undo();
      d.redo();
      assert.deepEqual(parts(d),[['ALPHA ',a],['4173',b]]);
      assert.equal(text(d),'ALPHA 4173');
    });
    for(const mode of ['full','incremental']) {
      const cold = reopen(d,mode);
      try { assert.deepEqual(parts(cold),parts(d)); } finally { cold.close(); }
    }
    withoutArchives(() => {
      d.apply({ kind:'presentation.setShapeText',slideId:'256',shapeId:'2',
        paragraphs:[{runs:[{text:'x👩🏽‍🔬',bold:true},{text:'e\u0301-x',italic:true},{text:'👩🏽‍🔬e\u0301'}]}] });
      d.apply(replace('x👩🏽‍🔬e\u0301','x👩🏽‍🔬e\u0308'));
      assert.deepEqual(runs(d).map(r=>r.text),['x👩🏽‍🔬','e\u0308-x','👩🏽‍🔬e\u0308']);
    });
  } finally { d.close(); }
});

test('K019/096 | replacing a complete phrase retains the link on unchanged text and the field boundary', () => {
  const d = doc('13');
  const runs = session => shape(session,'3').textBody.paragraphs[0].runs;
  const keep = runs(d).map(r=>[r.text,r.hyperlink?.target,r.fieldType]);
  const expected = structuredClone(keep);
  expected[0][0]='After ';
  try {
    const before='Before Calibration', after='After Calibration';
    withoutArchives(() => {
      d.apply({kind:'presentation.replaceTextMatch',slideId:'256',shapeId:'3',paragraph:0,offset:0,
        search:before,replacement:after,length:before.length});
      assert.deepEqual(runs(d).map(r=>[r.text,r.hyperlink?.target,r.fieldType]),expected);
    });
    for(const mode of ['full','incremental']){
      const cold = reopen(d,mode);
      try { assert.deepEqual(runs(cold).map(r=>[r.text,r.hyperlink?.target,r.fieldType]),expected); }
      finally {cold.close();}
    }
  } finally { d.close(); }
});
