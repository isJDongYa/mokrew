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
      await invoke('document_edit', { id, revision: live.document.revision, command: {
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
