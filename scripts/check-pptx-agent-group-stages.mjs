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
// P047. Replay independent group edits on static incoming files. The
// workspace holds only private copies and is removed after the last stage.
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { after, test } from 'node:test';
import { gunzipSync } from 'node:zlib';
import { withAgentWorkspace, readToolResult } from './document-agent-fixture.mjs';
import { changedParts, sha256 as sha } from './pptx-external-agent-roundtrip.mjs';
import { nativeHandoffFixtures } from './pptx-handoff-fixtures.mjs';
import { decks } from './pptx-checks/support/deck.mjs';

assert(process.argv[2], 'Pass a compressed JSON archive keyed by document SHA-256');
const { output: area, build, read: sample } = decks('agent-group-stages');
const archive = resolve(process.argv[2]);
const raw = readFileSync(archive), archiveHash = sha(raw);
const { pptxBySHA256 } = JSON.parse(gunzipSync(raw));
const source = sample(nativeHandoffFixtures.P047);
const files = new Map(Object.entries(pptxBySHA256).map(([digest, item]) => {
  const bytes = Buffer.from(item.file, 'base64');
  assert.equal(sha(bytes), digest);
  return [digest, bytes];
}));
assert.deepEqual(source, files.get(sha(source)));
const inputs = {
  overlap: 'a9030201fa17faa4d6f79aa57e7700dcb5f5fe22616aa46ca9cf51b719870e2b',
  saveRotation: '6e48d4d3dafaad6e58fc3a527124e1cc887292bcd4f3386fd1980e9d8ca608d7',
  copyRotation: '6a6ca94394b9918aad739ff8ae8b7e0ae3c41ec201fabb6145b5e9b8f939dcb9',
  saveOrder: '9edca4214bc624c4637955c4b0d05aa42146b9e0b336009ff28764b22441bc9d',
  copyOrder: 'c6b2714844f7670b53115d0bf0056df8e564ca381b652fe5146df31ea637cff6',
  saveMove: '91fe02e1b806b38976789f9f393b4b93bea39b21655b4aa132ad6488985dbc3a',
  copyMove: 'aa81dc1e2568f65727faf34a27e5554e3a0fe4c9cf8e82c7996fd301aaadc4d1',
};
after(() => assert.equal(sha(readFileSync(archive)), archiveHash));

async function stage({ engine, workspace, dir }, label, action, mode, original, options) {
  const { overlap = false, outer = false, newX = 152400 } = options;
  const output = join(dir, label + '.pptx');
  let path = mode === 'copy' ? join(dir, label + '-input.pptx') : output;
  writeFileSync(path, original, { flag: 'wx' });
  const record = { build, archiveHash, mode, action, input: sha(original), stages: [], operations: [], calls: [] };
  const open = async () => (await engine.dispatch('document.open', { workspace, path })).id;
  let id = await open();
  const tool = async (name, input) => {
    const result = await readToolResult(engine, workspace, name, { id, ...input });
    record.calls.push({ name, scope: input.pptx?.scope, shapeId: input.pptx?.shapeId, revision: result.document?.revision, dryRun: input.dryRun });
    return result;
  };
  const read = async phase => {
    const first = await tool('document_read', { pptx: { scope: 'slide', page: 3 } });
    const { content: { pptx, snapshot }, document: { revision } } = first;
    const slideId = pptx.slide.slideId;
    assert.equal(slideId, '258');
    const shapes = [];
    assert.equal(pptx.shapes.items.length, pptx.shapes.total);
    for (const item of pptx.shapes.items) {
      const { shapeId, groupPath } = item;
      const reply = await tool('document_read', { pptx: { scope: 'shape', slideId, shapeId, groupPath, snapshot, detail: true } });
      assert.equal(reply.content.snapshot, snapshot);
      assert.equal(reply.document.revision, revision);
      const s = reply.content.pptx.shape;
      shapes.push({
        id: s.shapeId, type: s.type, name: s.name, drawingCreationId: s.drawingCreationId,
        hidden: s.hidden, fill: s.fill, line: s.line, groupPath: s.groupPath, position: s.position, text: s.text,
        bounds: s.bounds, rotation: s.rotation ?? 0, flipH: !!s.flipHorizontal, flipV: !!s.flipVertical
      });
    }
    const hitReply = await tool('document_read', {
      pptx: {
        scope: 'region', slideId, snapshot, limit: 100,
        region: { x: 0, y: 0, width: 1, height: 1, pixelWidth: 1, pixelHeight: 1 }
      }
    });
    assert.equal(hitReply.content.snapshot, snapshot);
    assert.equal(hitReply.document.revision, revision);
    const hits = hitReply.content.pptx.hits;
    assert.equal(hits.total, hits.items.length);
    const leaves = hits.items.map(s => ({ id: s.shapeId, groupPath: s.groupPath, layer: s.layer, polygon: s.polygon }));
    assert.deepEqual(leaves.map(s => s.id), shapes.filter(s => s.type !== 'group').map(s => s.id).reverse());
    const state = { slideId, revision, snapshot, shapes, leaves };
    if (overlap) {
      // Both rectangles in this derived control cover the midpoint between
      // their page-space centers. Requery that area independently of page order.
      const pair = leaves.filter(item => item.id === '5' || item.id === '6');
      assert.equal(pair.length, 2);
      const corners = pair.flatMap(s => s.polygon);
      const middle = key => Math.round(corners.reduce((sum, v) => sum + v[key], 0) / corners.length);
      const region = { x: middle('x') - 50, y: middle('y') - 50, width: 100, height: 100 };
      const hit = await tool('document_read', { pptx: { scope: 'region', slideId, snapshot, region } });
      assert.equal(hit.content.snapshot, snapshot);
      assert.equal(hit.document.revision, revision);
      const top = hit.content.pptx.hits.items;
      assert.deepEqual(top.map(item => item.shapeId), pair.map(item => item.id));
      assert.equal(top[0].framesAbove.length, 0);
      assert.deepEqual(top[1].framesAbove.map(s => s.shapeId), [top[0].shapeId]);
      for (const item of top) {
        assert.equal(item.intersection.length, 4);
        assert(!item.truncated);
      }
      state.overlap = {
        region, checked: hit.content.pptx.basis, unchecked: hit.content.pptx.unchecked,
        order: top.map(item => item.shapeId), above: top[1].framesAbove
      };
    }
    if (outer) {
      // A fixed point inside the title stays under the rotated first child
      // through the measured C offsets. The original group does not reach it.
      const region = { x: 2599950, y: 1199950, width: 100, height: 100 };
      const hit = await tool('document_read', { pptx: { scope: 'region', slideId, snapshot, region } });
      assert.equal(hit.content.snapshot, snapshot);
      assert.equal(hit.document.revision, revision);
      const items = hit.content.pptx.hits.items;
      const rotated = shapes.some(s => (s.id === '8' || s.id === '5') && s.rotation === 27);
      const titleFirst = action === 'front' && ['live', 'redo', 'cold'].includes(phase);
      const expected = titleFirst ? ['2', '5'] : rotated ? ['5', '2'] : ['2'];
      assert.deepEqual(items.map(o => o.shapeId), expected);
      for (let i = 0; i < items.length; i++) {
        assert.equal(items[i].intersection.length, 4);
        assert(!items[i].truncated);
        assert.deepEqual(items[i].framesAbove.map(f => f.shapeId), expected.slice(0, i));
      }
      state.outer = {
        region, order: expected, checked: hit.content.pptx.basis, unchecked: hit.content.pptx.unchecked,
        lower: items.at(-1).framesAbove
      };
    }
    record.stages.push({ phase, ...state });
    return state;
  };
  const shape = (state, id) => state.shapes.find(item => item.id === id);
  const children = state => state.shapes.filter(n => n.groupPath.join('/') === '8').map(n => n.id);
  const sameView = (a, b) => {
    assert.deepEqual(a.shapes, b.shapes);
    assert.deepEqual(a.leaves, b.leaves);
  };
  // The region endpoint projects all native parent frames to page EMUs.
  const checkCorners = (before, after, map, tolerance = 1e-5) => {
    let worst = 0;
    for (const leaf of before.leaves) {
      const next = after.leaves.find(o => o.id === leaf.id);
      assert.equal(next.polygon.length, 4);
      for (const [i, point] of leaf.polygon.entries()) {
        const wanted = map(leaf.id, point), actual = next.polygon[i];
        worst = Math.max(worst, Math.abs(wanted.x - actual.x), Math.abs(wanted.y - actual.y));
      }
    }
    assert(worst <= tolerance, 'unexpected page-frame drift: ' + worst + ' EMU');
    record.cornerChecks ??= [];
    record.cornerChecks.push({ from: before.revision, to: after.revision, worst, tolerance });
  };
  const step = async (before, command) => {
    const input = { revision: before.revision, command, enterEdit: true };
    const dry = await tool('document_edit', { ...input, dryRun: true });
    assert.equal(dry.preflight.valid, true);
    assert.equal(dry.preflight.wouldChange, true);
    const still = await read('after-preflight');
    assert.deepEqual(still, before);
    assert.deepEqual(readFileSync(path), original);
    const committed = await tool('document_edit', input);
    assert.equal(committed.receipt.changed, true);
    assert.equal(committed.receipt.baseRevision, before.revision);
    for (const key of ['affectedSlideIds', 'changedNodeIds', 'changes', 'resourceChanges'])
      assert.deepEqual(committed.receipt[key], dry.preflight[key]);
    assert.deepEqual(committed.receipt.affectedSlideIds, ['258']);
    assert.deepEqual(committed.receipt.resourceChanges, { added: [], removed: [] });
    const live = await read('live');
    assert.equal(live.revision, before.revision + 1);
    assert.notEqual(live.snapshot, before.snapshot);
    record.operations.push({ command, preflight: dry.preflight, receipt: committed.receipt });
    assert.deepEqual(readFileSync(path), original);
    await engine.dispatch('document.command', { id, direction: 'undo', revision: live.revision });
    const undo = await read('undo');
    sameView(undo, before);
    assert.equal(undo.revision, live.revision + 1);
    await engine.dispatch('document.command', { id, direction: 'redo', revision: undo.revision });
    const redo = await read('redo');
    sameView(redo, live);
    assert.equal(redo.revision, undo.revision + 1);
    assert.deepEqual(readFileSync(path), original);
    return redo;
  };
  const surroundings = async state => {
    const get = async selector => {
      const reply = await tool('document_read', { pptx: { ...selector, limit: 100, snapshot: state.snapshot } });
      assert.equal(reply.document.revision, state.revision);
      assert.equal(reply.content.snapshot, state.snapshot);
      return reply.content.pptx;
    };
    const roster = await get({ scope: 'slides' });
    assert.equal(roster.slides.total, 3);
    const pages = [];
    for (const [page, slideId] of [[1, '256'], [2, '257'], [3, '258']]) {
      const { notes } = await get({ scope: 'notes', page });
      assert.equal(notes.lines.items.length, notes.lines.total);
      const items = [];
      if (page < 3) {
        const slide = await get({ scope: 'slide', page });
        assert.equal(slide.slide.slideId, slideId);
        assert.equal(slide.shapes.total, slide.shapes.items.length);
        for (const { shapeId, groupPath } of slide.shapes.items) {
          const { shape } = await get({ scope: 'shape', slideId, shapeId, groupPath, detail: true });
          const { sourceAnchor, ...fields } = shape;
          items.push(fields);
        }
      }
      pages.push({ page, slideId, items, notes: notes.lines.items });
    }
    return { size: roster.slideSize, pages };
  };
  const before = await read('before');
  record.bystanders = await surroundings(before);
  const group = shape(before, '8');
  assert.equal(group.type, 'group');
  assert.deepEqual(children(before), action === 'A' || action === 'B' ? ['5', '6'] : ['6', '5']);
  assert.equal(group.rotation, action === 'A' ? 0 : 27);
  assert.equal(shape(before, '5').text, 'Channel A');
  assert.equal(shape(before, '6').text, 'Channel B');
  const target = { slideId: before.slideId, shapeId: '8' };
  const dx = newX - group.bounds.x;
  if (action === 'read') assert.equal(group.bounds.x, 151200);
  let live = before;
  if (action === 'A' || action === 'C') {
    const op = {
      kind: 'presentation.setShapeTransform', ...target, ...(action === 'A'
        ? { transformProperty: 'rotation', value: 27 }
        : { bounds: { ...group.bounds, x: newX } })
    };
    live = await step(before, op);
    const expected = structuredClone(before);
    if (action === 'A') shape(expected, '8').rotation = 27;
    else shape(expected, '8').bounds.x = newX;
    const { x, y, width, height } = group.bounds, cx = x + width / 2, cy = y + height / 2;
    checkCorners(before, live, (id, p) => {
      if (!['5', '6'].includes(id)) return p;
      if (action === 'C') return { x: p.x + dx, y: p.y };
      const rad = 27 * Math.PI / 180, c = Math.cos(rad), s = Math.sin(rad);
      return { x: cx + (p.x - cx) * c - (p.y - cy) * s, y: cy + (p.x - cx) * s + (p.y - cy) * c };
    });
    assert.deepEqual(live.shapes, expected.shapes);
  }
  if (action === 'B') {
    live = await step(before, { kind: 'presentation.reorderShape', slideId: before.slideId, shapeId: '5', position: 1 });
    const expected = structuredClone(before);
    shape(expected, '5').position = 1;
    shape(expected, '6').position = 0;
    const [a, b] = ['5', '6'].map(id => expected.shapes.findIndex(o => o.id === id));
    [expected.shapes[a], expected.shapes[b]] = [expected.shapes[b], expected.shapes[a]];
    assert.deepEqual(live.shapes, expected.shapes);
    checkCorners(before, live, (_, point) => point);
  }
  if (action === 'front') {
    // Independent outer occlusion control. Only the title changes position.
    live = await step(before, { kind: 'presentation.reorderShape', slideId: before.slideId, shapeId: '2', position: 4 });
    const expected = structuredClone(before);
    assert.deepEqual(expected.shapes.map(s => s.id), ['7', '2', '3', '4', '8', '6', '5']);
    const title = shape(expected, '2');
    expected.shapes.splice(expected.shapes.indexOf(title), 1);
    expected.shapes.push(title);
    expected.shapes.filter(s => s.groupPath.length === 0).forEach((s, i) => { s.position = i; });
    assert.deepEqual(live.shapes, expected.shapes);
    checkCorners(before, live, (_, point) => point);
  }
  if (action === 'split') {
    const split = await step(before, { kind: 'presentation.ungroupShape', ...target });
    assert(!shape(split, '8'));
    assert.deepEqual(split.shapes.map(o => o.id), before.shapes.filter(o => o.id !== '8').map(o => o.id));
    for (const item of split.shapes) {
      if (!['6', '5'].includes(item.id)) assert.deepEqual(item, shape(before, item.id));
      else {
        assert.deepEqual(item.groupPath, []);
        assert.equal(item.position, group.position + shape(before, item.id).position);
        for (const key of ['text', 'name', 'drawingCreationId', 'fill', 'line']) assert.deepEqual(item[key], shape(before, item.id)[key]);
      }
    }
    checkCorners(before, split, (_, point) => point, 1);
    live = split;
    const history = [before, split];
    for (const [shapeId, axis, delta] of [['5', 'x', 12700], ['6', 'y', 25400]]) {
      const expected = structuredClone(live);
      shape(expected, shapeId).bounds[axis] += delta;
      const current = live;
      live = await step(current, {
        kind: 'presentation.setShapeTransform', slideId: before.slideId,
        shapeId, bounds: shape(expected, shapeId).bounds
      });
      assert.deepEqual(live.shapes, expected.shapes);
      checkCorners(current, live, (id, p) => id === shapeId ? { ...p, [axis]: p[axis] + delta } : p);
      history.push(live);
    }
    for (const [direction, states] of [['undo', history.slice(0, -1).reverse()], ['redo', history.slice(1)]]) {
      for (const expected of states) {
        await engine.dispatch('document.command', { id, direction, revision: live.revision });
        live = await read('chain-' + direction);
        sameView(live, expected);
        assert.deepEqual(readFileSync(path), original);
      }
    }
  }
  if (action !== 'read') {
    await tool('document_save', { revision: live.revision, ...(mode === 'copy' ? { path: output } : {}) });
    if (mode === 'copy') assert.deepEqual(readFileSync(path), original);
    path = output;
  }
  await engine.dispatch('document.discard', { id });
  id = await open();
  const fresh = await read('cold');
  assert.notEqual(fresh.snapshot, live.snapshot);
  sameView(fresh, live);
  assert.deepEqual(await surroundings(fresh), record.bystanders);
  record.checkedBystandersOnReopen = true;
  await engine.dispatch('document.discard', { id });
  const saved = readFileSync(path);
  if (action === 'read') assert.deepEqual(saved, original);

  record.changed = changedParts(original, saved);
  assert.deepEqual(record.changed, action === 'read' ? [] : ['ppt/slides/slide3.xml']);
  record.output = sha(saved);
  assert(files.has(record.output), 'Unrecognized document after ' + label);
  record.matchesArchive = true;
  writeFileSync(join(area, label + '.json'), JSON.stringify(record, null, 2) + '\n', { flag: 'wx' });
  if (action !== 'read') writeFileSync(join(area, label + '.pptx'), saved, { flag: 'wx' });
  return saved;
}

await withAgentWorkspace(area, async (dir, engine) => {
  const { id: workspace } = await engine.dispatch('workspace.add', { path: dir });
  const completed = new Map();
  async function run(label, action, from, mode = 'copy', options = {}) {
    await test('P047 ' + label, async () => {
      const bytes = from === 'source' ? source : completed.get(from) ?? files.get(inputs[from]);
      assert(bytes, from);
      const result = await stage({ dir, workspace, engine }, label, action, mode, bytes, options);
      completed.set(label, result);
    });
  }
  // Alternating input files are actual previous saves. A, B and C are
  // rotation, child order and translation in the parent coordinate system.
  for (const mode of ['save', 'copy']) {
    const outer = { outer: true };
    await run(mode + '-rotate', 'A', 'source', mode, outer);
    await run(mode + '-order', 'B', mode + 'Rotation', mode, outer);
    await run(mode + '-translate', 'C', mode + 'Order', mode, outer);
    await run(mode + '-split', 'split', mode + '-translate', mode, outer);
    await run(mode + '-review', 'read', mode + 'Move', mode, outer);
    await run(mode + '-split-return', 'split', mode + 'Move', mode, outer);
  }
  // Compare a native 12 pt offset with the 0.42 cm offset observed on return.
  await run('native-order', 'B', 'copy-rotate');
  for (const [unit, newX] of [['pt', 152400], ['cm', 151200]]) {
    await run(unit + '-translate', 'C', 'native-order', 'copy', { newX });
    await run(unit + '-split', 'split', unit + '-translate');
  }
  await run('overlap-rotate', 'A', 'overlap', 'copy', { overlap: true });
  await run('overlap-order', 'B', 'overlap-rotate', 'copy', { overlap: true });
  await run('overlap-split', 'split', 'overlap-order', 'copy', { overlap: true });
  await run('title-front', 'front', 'overlap-order', 'copy', { outer: true });
  assert.deepEqual(completed.get('save-rotate'), completed.get('copy-rotate'));
  const digests = new Set([sha(source), ...Object.values(inputs), ...[...completed.values()].map(sha)]);
  assert.equal(digests.size, 26);
  assert.deepEqual(digests, new Set(files.keys()));
});
