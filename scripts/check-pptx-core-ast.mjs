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
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const fixtures = join(resolve(process.argv[2] ?? '../../test_echo_code/test1'), '__echoink_document_fixtures__', 'pptx');
const probes = new Set(['materializePptxPresentationAst', 'compilePptxArchive',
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
    if (!url.includes('/pptxRuntime/') || !result.source) return result;
    const source = Buffer.from(result.source).toString().replace(/export function (\w+)\([^\n]*\) \{/gu, (match, name) => {
      if (!probes.has(name)) return match;
      seen.add(name);
      return match + 'globalThis.__pptxCoreProbe("' + name + '");';
    });
    return { ...result, source };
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
    assert.equal(d.state().legacyFallbackCount, 0);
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

test('Committed retries, pre-commit cancellation, derived history and stale callbacks', () => {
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

test('13 | Whole text releases stale relationships and preserves valid links after undo and reload', () => {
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

test('07 | New cell hyperlink and picture bullet are visible before compilation', () => {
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
  test('07 | Refine ordinary table cell ' + rows + ' × ' + columns + ' without resizing neighbors', () => {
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

test('31 | Linked chart and child workbook publish together, with protected-sheet rollback', () => {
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

test('07 | One editor history for GUI and Agent, saved-path isolation and failed state publication', async () => {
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

test('Agent | every PPTX query scope reads both live and saved snapshots, including image access', async () => {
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
      const render = fields => invoke('document_render', { ...fields, resource });
      guard = true;
      const image = await render({ id, snapshot: live.content.snapshot });
      guard = false;
      assert.deepEqual(engine.resources.bytes(image.resources[0]), doc('23').readPreviewResource(resource).bytes);
      await render({ path, snapshot: saved.content.snapshot });
      await assert.rejects(() => render({ id, snapshot: saved.content.snapshot }), /快照/u);
      await assert.rejects(() => invoke('document_render', { id, resource: 'ppt/presentation.xml' }), /图像/u);
      await invoke('document_edit', { id, enterEdit: true, revision: live.document.revision, command: {
        kind: 'presentation.setShapeName', slideId: '256', shapeId: '5', name: 'Updated image',
      } });
      await assert.rejects(() => render({ id, snapshot: live.content.snapshot }), /快照/u);
      await assert.rejects(() => query({ id }, { ...selector, snapshot: live.content.snapshot }), /快照/u);
    }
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

test('K238–239, K242, K245 | GUI and tool share mode, version, structural receipt and real incremental save', async () => {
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
