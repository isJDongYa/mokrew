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
import assert from 'node:assert/strict';
import { sha256 as sha } from '../../pptx-external-agent-roundtrip.mjs';

export async function compareGroups({ log: state, keys, open, close, read, edit, view, readOnly, paginate }) {
  const wanted = state.pins;
  Object.assign(state, { observed: {}, groups: {}, reject: [] });
  const sessions = {};
  for (const k of keys) {
    const { id, path } = await open(k);
    const { document, content } = await read({ id, pptx: { scope: 'slides' } });
    assert.deepEqual(view(document), readOnly);
    assert.equal(content.pptx.slides.total, 3);
    const snapshot = content.snapshot;
    sessions[k] = { id, path, snapshot };
    const pages = [];
    for (const page of [1, 2, 3]) {
      const now = await read({ id, pptx: { scope: 'slide', page, snapshot, limit: 100 } });
      assert.equal(now.content.snapshot, snapshot);
      const { slide, shapes } = now.content.pptx;
      assert.equal(slide.slideId, String(page + 255));
      assert.equal(shapes.total, shapes.items.length);
      const items = [];
      for (const { shapeId, groupPath } of shapes.items) {
        const shape = await read({ id, pptx: { scope: 'shape', slideId: slide.slideId, shapeId, groupPath, detail: true, snapshot } });
        assert.equal(shape.content.snapshot, snapshot);
        const s = shape.content.pptx.shape;
        items.push({
          id: shapeId, name: s.name, parent: s.groupPath, type: s.type, text: s.text, bounds: s.bounds, rotation: s.rotation,
          position: s.position, creation: s.drawingCreationId, preset: s.geometry?.preset
        });
      }
      pages.push({ id: slide.slideId, items });
    }
    state.observed[k] = { snapshot, original: view(document), pages };
  }
  const pairs = [
    ['source047', 'rotated'], ['source047', 'rotatedCopy'], ['source047', 'control'],
    ['source047', 'nativeRotation'], ['nativeRotation', 'rotated'], ['rotated', 'rotatedCopy'],
    ['source047', 'source047'], ['overlap', 'reordered'],
  ];
  for (const [base, current] of pairs) {
    for (const [from, to] of base === current ? [[base, current]] : [[base, current], [current, base]]) {
      const key = from + '->' + to;
      const a = sessions[from], b = sessions[to];
      const out = state.groups[key] = { from, to, views: {} };
      const compare = async opts => {
        const req = { scope: 'comparison', against: { id: a.id }, baselineSnapshot: a.snapshot, snapshot: b.snapshot, limit: 100, ...opts };
        const { document, baseline, content } = await read({ id: b.id, pptx: req });
        assert.deepEqual(view(document), state.observed[to].original);
        assert.deepEqual(view(baseline), state.observed[from].original);
        assert.equal(content.pptx.current.snapshot, b.snapshot);
        assert.equal(content.pptx.baseline.snapshot, a.snapshot);
        assert.equal(content.pptx.scope, 'comparison');
        return content.pptx;
      };
      const all = await compare({});
      out.all = all;
      console.log(key, all.differences.total, JSON.stringify(all.counts));
      const slices = [['slide1', { slideId: '256' }], ['slide2', { slideId: '257' }], ['slide3', { slideId: '258' }],
      ['rectangle', { slideId: '256', shapeId: '5' }], ['rectangle6', { slideId: '256', shapeId: '6' }], ['parent', { slideId: '258', shapeId: '8' }],
      ['child', { slideId: '258', shapeId: '5' }], ['child6', { slideId: '258', shapeId: '6' }], ['unstyled', { ignoreStyles: true }]];
      for (const [name, slice] of slices) {
        out.views[name] = await compare(slice);
      }
      out.byPage = await compare({ page: 3 });
      out.windows = await paginate(compare, all, 4);
    }
  }
  // Compare live and saved selectors and reject stale or incomplete snapshots.
  state.entrypoints = {};
  const routes = ['rotated', 'control', 'nativeRotation'].flatMap(key => [['source047', key], [key, 'source047']]);
  for (const [from, to] of routes) {
    const ref = state.groups[from + '->' + to].all;
    const select = (key, route) => ({ [route]: sessions[key][route] });
    const token = (key, route) => route === 'id' ? sessions[key].snapshot : 'source@' + wanted[key];
    for (const [left, right] of [['id', 'path'], ['path', 'id'], ['path', 'path']]) {
      const snapshot = token(to, right), baselineSnapshot = token(from, left);
      const req = { scope: 'comparison', snapshot, baselineSnapshot, against: select(from, left), limit: 100 };
      const { document, baseline, content } = await read({ ...select(to, right), pptx: req });
      assert.equal(document.readSource, right === 'id' ? 'live' : 'saved');
      assert.equal(baseline.readSource, left === 'id' ? 'live' : 'saved');
      const r = content.pptx;
      assert.deepEqual(r.baseline, { snapshot: baselineSnapshot, origin: left });
      assert.deepEqual(r.current, { snapshot, origin: right });
      assert.deepEqual(r.counts, ref.counts);
      assert.deepEqual(r.differences, ref.differences);
      state.entrypoints[from + '-' + left + '->' + to + '-' + right] = {
        document: view(document), baseline: view(baseline),
        current: r.current, against: r.baseline, counts: r.counts, digest: sha(JSON.stringify(r.differences))
      };
    }
  }
  const original = sessions.source047, current = sessions.rotated;
  const pinned = { scope: 'comparison', against: { id: original.id }, snapshot: current.snapshot, baselineSnapshot: original.snapshot, limit: 4 };
  for (const [label, options, re] of [
    ['no-current', { offset: 4, snapshot: undefined }, /快照/],
    ['no-baseline', { offset: 4, baselineSnapshot: undefined }, /快照/],
    ['wrong-current', { snapshot: original.snapshot }, /快照/],
    ['wrong-baseline', { baselineSnapshot: current.snapshot }, /快照/],
    ['negative-offset', { offset: -1 }, /分页|offset/],
    ['zero-limit', { limit: 0 }, /分页|limit/],
    ['excess-limit', { limit: 101 }, /分页|limit/],
    ['missing-document', { against: { id: 'missing-p047-peer' } }, /文档|未找到|不存在/],
  ]) {
    let error;
    try { await read({ id: current.id, pptx: { ...pinned, ...options } }); } catch (e) { error = String(e.message); }
    assert(error, label);
    assert.match(error, re, label);
    state.reject.push({ label, error });
  }
  const total = state.groups['source047->rotated'].all.differences.total;
  const end = (await read({ id: current.id, pptx: { ...pinned, offset: total } })).content.pptx;
  assert.equal(end.differences.total, total);
  assert.equal(end.differences.nextOffset, undefined);
  assert.deepEqual(end.differences.items, []);
  state.end = end.differences;
  // Additional temporary copies only. Both live inputs in the first
  // control have identical empty rectangle boxes, while swapped objects
  // retain their own native identifiers and names in the second control.
  state.ambiguous = {};
  const editDuplicate = async (k, label, swap = false, rename = false) => {
    const { id, path } = await open(k, label);
    const shape = async shapeId => (await read({ id, pptx: { scope: 'shape', slideId: '256', shapeId, detail: true } })).content.pptx.shape;
    const left = await shape('5'), right = await shape('6');
    assert.notDeepEqual(left.bounds, right.bounds);
    const set = (shapeId, bounds) => ({ kind: 'presentation.setShapeTransform', slideId: '256', shapeId, bounds });
    const first = set('5', right.bounds);
    const command = rename ? { kind: 'presentation.setShapeName', slideId: '256', shapeId: '5', name: 'P047 independent lower rectangle' } :
      swap ? { kind: 'document.batch', commands: [first, set('6', left.bounds)] } : first;
    const apply = dryRun => edit({ id, revision: 0, enterEdit: true, dryRun, command });
    const { preflight } = await apply(true);
    assert(preflight.valid && preflight.wouldChange);
    const { receipt } = await apply(false);
    assert(receipt.changed && receipt.revision === 1);
    assert.deepEqual(preflight.changedNodeIds, receipt.changedNodeIds);
    const after5 = await shape('5'), after6 = await shape('6');
    assert.deepEqual(after5.bounds, rename ? left.bounds : right.bounds);
    assert.deepEqual(after6.bounds, swap ? left.bounds : right.bounds);
    assert.equal(after5.name, rename ? command.name : left.name); assert.equal(after6.name, right.name);
    const { content, document } = await read({ id, pptx: { scope: 'slides' } });
    assert.equal(document.dirty, true);
    assert.equal(document.revision, 1);
    return { k, id, path, snapshot: content.snapshot, check: { command, preflight, receipt, live: view(document), rectangles: [after5, after6] } };
  };
  const compareFirstPage = (a, b) => read({
    id: b.id, pptx: {
      scope: 'comparison', against: { id: a.id }, snapshot: b.snapshot,
      baselineSnapshot: a.snapshot, slideId: '256', limit: 100,
    },
  });
  const tied1 = await editDuplicate('source047', 'overlap1');
  const tied2 = await editDuplicate('nativeRotation', 'overlap2');
  const swapped = await editDuplicate('nativeRotation', 'exchanged', true);
  for (const [label, one, two] of [['coincident', tied1, tied2], ['swapped', sessions.source047, swapped]]) {
    const report = state.ambiguous[label] = { one: one.check, two: two.check, sides: [] };
    for (const [a, b] of [[one, two], [two, one]]) {
      const out = await compareFirstPage(a, b);
      const result = out.content.pptx;
      assert.deepEqual(result.counts, { 'shape-ambiguous': 1 });
      const [diff] = result.differences.items;
      assert.equal(diff.requiresConfirmation, true);
      assert.deepEqual(diff.before, ['5', '6']);
      assert.deepEqual(diff.after, ['5', '6']);
      assert(!diff.restore);
      report.sides.push(result);
    }
  }
  // Conversely, a name change alone does not make the two rectangles
  // indeterminate when both positions are still unique and unchanged.
  const renamed = await editDuplicate('nativeRotation', 'renamed', false, true);
  state.renamed = { check: renamed.check, sides: [] };
  for (const [a, b] of [[sessions.source047, renamed], [renamed, sessions.source047]]) {
    const out = await compareFirstPage(a, b);
    state.renamed.sides.push(out.content.pptx);
  }
  for (const { k, id, path, check, snapshot } of [tied1, tied2, swapped, renamed]) {
    const final = await read({ id, pptx: { scope: 'slides', snapshot } });
    assert.deepEqual(view(final.document), check.live);
    assert.equal(final.content.snapshot, snapshot);
    await close(k, { id, path });
  }
  for (const [k, { id, path, snapshot }] of Object.entries(sessions)) {
    const { document, content } = await read({ id, pptx: { scope: 'slides', snapshot } });
    assert.equal(content.snapshot, snapshot);
    assert.deepEqual(view(document), state.observed[k].original);
    state.observed[k].final = view(document);
    await close(k, { id, path });
    state.observed[k].unchanged = true;
  }
  validate(state);
}

function validate(log) {
  assert.deepEqual(Object.keys(log.groups).length, 15);
  assert.equal(log.reject.length, 8);
  assert.equal(Object.keys(log.entrypoints).length, 18);
  const shape = (key, page, id) => log.observed[key].pages[page - 1].items.find(s => s.id === id);
  for (const [k, doc] of Object.entries(log.observed)) {
    assert.deepEqual(doc.original, { mode: 'read', dirty: false, revision: 0, readSource: 'live' });
    assert.deepEqual(doc.final, doc.original);
    assert.equal(doc.unchanged, true);
    const rects = ['5', '6'].map(id => shape(k, 1, id));
    assert(rects.every(v => v.preset === 'rect' && v.text === ''));
    assert.notDeepEqual(rects[0].bounds, rects[1].bounds);
    for (const r of rects) assert.deepEqual(r.bounds, shape('source047', 1, r.id).bounds);
  }
  for (const [i, r] of log.renamed.sides.entries()) {
    const [change] = r.differences.items;
    assert.equal(r.differences.total, 1);
    assert(!change.restore);
    assert.equal(change.kind, 'object');
    assert.equal(change.field, 'name');
    assert.equal(change.basis, 'content-and-position');
    assert.equal(change.shapeId, '5');
    assert.equal(change.previousShapeId, '5');
    const names = [shape('source047', 1, '5').name, log.renamed.check.command.name];
    assert.deepEqual([change.before, change.after], i ? names.reverse() : names);
  }
  const hasExternal = new Set(['rotated', 'rotatedCopy', 'control', 'reordered']);
  const count = rows => rows.reduce((s, r) => { s[r.kind] = (s[r.kind] ?? 0) + 1; return s; }, {});
  // Parent IDs are an explicit match hint when slideId is supplied. For a
  // child permutation this differs from an inferred slide matched by frame.
  const norm = ({ slideBasis, ...fields }) => fields;
  // Subtracting the no-edit control must reproduce the authored part of
  // both independent saves, including its direction, position and numeric units.
  for (const reverse of [false, true]) {
    const differences = (l, r) => log.groups[reverse ? r + '->' + l : l + '->' + r].all.differences.items;
    const control = differences('source047', 'control');
    const authored = differences('source047', 'nativeRotation').filter(v => v.kind === 'transform');
    assert.deepEqual(differences('nativeRotation', 'rotated'), control);
    for (const other of ['rotated', 'rotatedCopy']) {
      const observed = differences('source047', other);
      assert.deepEqual(observed.filter(v => v.kind !== 'transform'), control);
      assert.deepEqual(observed.filter(v => v.kind === 'transform'), authored);
    }
  }
  const reports = {};
  const checkRange = (scope, rows, name) => {
    assert.equal(scope.differences.total, rows.length, name);
    assert.deepEqual(scope.counts, count(rows), name);
    assert.deepEqual(scope.differences.items.map(norm), rows.map(norm), name);
    assert(!scope.differences.items.some(i => i.restore), name);
  };
  for (const [label, { from, to, all, views, byPage }] of Object.entries(log.groups)) {
    const rows = all.differences.items;
    const external = hasExternal.has(from) !== hasExternal.has(to);
    const flip = hasExternal.has(from);
    const externalValues = (a, b) => flip ? [b, a] : [a, b];
    const rotations = [from, to].map(k => shape(k, 3, '8').rotation);
    const switched = shape(from, 3, '5').position !== shape(to, 3, '5').position;
    const expected = {};
    if (external) Object.assign(expected, { inheritance: 3, extension: 35, presentation: 2 });
    if (rotations[0] !== rotations[1]) expected.transform = 1;
    if (switched) expected['shape-moved'] = 1;
    assert.deepEqual(all.counts, expected, label);
    assert(!rows.some(i => i.restore), label);
    assert.deepEqual(all.counts, count(rows));
    for (const i of rows) {
      if (i.kind === 'transform') {
        assert.equal(i.slideId, '258'); assert.equal(i.shapeId, '8');
        assert.equal(i.previousShapeId, '8');
        assert.deepEqual(i.before.bounds, i.after.bounds);
        assert.deepEqual(i.before.bounds, shape(from, 3, '8').bounds);
        assert.deepEqual([i.before.rotation, i.after.rotation], rotations);
        assert.deepEqual({ ...i.before, rotation: i.after.rotation }, i.after);
      }
      if (i.kind === 'shape-moved') {
        assert.equal(i.slideId, '258');
        assert.deepEqual(i.groupPath, ['8']);
        assert.equal(i.shapeId, i.previousShapeId);
        assert.equal(i.before, shape(from, 3, i.shapeId).position);
        assert.equal(i.after, shape(to, 3, i.shapeId).position);
        const sequence = k => log.observed[k].pages[2].items.filter(x => x.parent[0] === '8').map(x => x.id);
        const order = sequence(from);
        const [moved] = order.splice(i.before, 1);
        assert.equal(moved, i.shapeId);
        order.splice(i.after, 0, moved);
        assert.deepEqual(order, sequence(to));
      }
      if (i.kind === 'inheritance') {
        assert.deepEqual([i.before.theme, i.after.theme], externalValues('ppt/slideMasters/theme/theme2.xml', 'ppt/theme/theme1.xml'));
        assert.equal(i.before.master, i.after.master);
        assert.equal(i.before.layout, i.after.layout);
      }
    }
    const extensions = rows.filter(i => i.kind === 'extension');
    if (external) {
      const fields = rows.filter(i => i.kind === 'presentation');
      assert.deepEqual(fields.map(f => f.field).sort(), ['chartTrackingRefBased', 'defaultImageDpi']);
      for (const i of fields) {
        assert.equal(i.partPath, 'ppt/presProps.xml');
        assert.equal(i.hostKind, 'presentationProperties');
        assert.deepEqual([i.before, i.after], i.field === 'chartTrackingRefBased' ? externalValues(true, null) : externalValues(32767, 220));
      }
      const pieces = (host, name) => extensions.filter(v => v.hostKind === host && v.name === name);
      const native = pieces('slide', 'a16:creationId'), master = pieces('layout', 'a16:creationId');
      const pages = pieces('slide', 'p14:creationId'), family = pieces('theme', 'thm15:themeFamily');
      assert.deepEqual([native.length, master.length, pages.length, family.length], [20, 10, 3, 2]);
      assert.equal(extensions.filter(v => typeof v.partPath === 'string').length, 35);
      assert.equal(new Set(native.map(x => x.slideId + '/' + x.shapeId)).size, 20);
      assert.equal(new Set(pages.map(x => x.slideId)).size, 3);
      for (const i of [...native, ...pages]) {
        assert(['256', '257', '258'].includes(i.slideId));
        assert.equal(i.partPath, 'ppt/slides/slide' + (Number(i.slideId) - 255) + '.xml');
      }
      for (const i of native) assert(shape(flip ? to : from, Number(i.slideId) - 255, i.shapeId).creation);
      for (const i of pages) assert.equal(i.field, 'creationId');
      assert(master.every(i => i.partPath.startsWith('ppt/slideLayouts/') && !i.slideId && i.hostShapeId && !i.shapeId));
      assert.equal(new Set(master.map(i => i.partPath + '/' + i.hostShapeId)).size, 10);
      assert(family.every(i => i.field === 'family' && !i.slideId && !i.shapeId));
      assert.equal(new Set(family.map(i => i.partPath)).size, 2);
      for (const i of [...native, ...master, ...family]) {
        const digest = (i.before ?? i.after);
        assert.match(digest, /^[a-f0-9]{64}$/u);
      }
      for (const i of [...native, ...master, ...pages]) {
        assert.equal(flip ? i.before : i.after, null);
        assert.notEqual(flip ? i.after : i.before, null);
      }
      for (const i of family) {
        assert.equal(flip ? i.after : i.before, null);
        assert.notEqual(flip ? i.before : i.after, null);
      }
      assert.equal([...fields, ...extensions].filter(x => (flip ? x.before : x.after) === null).length, 34);
    }
    for (const idx of [1, 2, 3]) {
      const sid = String(idx + 255);
      const items = rows.filter(r => r.slideId === sid);
      checkRange(views['slide' + idx], items, label + ' slide ' + idx);
      if (idx === 3) checkRange(byPage, items, label + ' page');
    }
    for (const [name, sid, id] of [['rectangle', '256', '5'], ['rectangle6', '256', '6'], ['parent', '258', '8'],
    ['child', '258', '5'], ['child6', '258', '6']]) {
      const items = rows.filter(r => r.slideId === sid && r.shapeId === id);
      checkRange(views[name], items, label + ' ' + name);
    }
    checkRange(views.unstyled, rows.filter(r => r.kind !== 'inheritance'), label + ' ignoreStyles');
    // Every non-order difference reverses its exact value and location.
    // Either child alone is a minimal witness for a reversed two-item list.
    const reverse = log.groups[to + '->' + from].all.differences.items;
    const sorted = items => items.map(i => JSON.stringify(i)).sort();
    assert.deepEqual(sorted(rows.filter(r => r.kind !== 'shape-moved').map(i => ({ ...i, before: i.after, after: i.before }))),
      sorted(reverse.filter(r => r.kind !== 'shape-moved')), label + ' symmetric');
    reports[label] = {
      total: rows.length, counts: all.counts, pages: [1, 2, 3].map(n => views['slide' + n].differences.total),
      pageWindows: log.groups[label].windows.length, scoped5: views.child.counts, scoped6: views.child6.counts
    };
  }
  log.report = { status: 'verified', directions: reports };
}
