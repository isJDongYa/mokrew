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
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-grouping');
const load = module => import(pathToFileURL(join(tree, 'node_modules/@mokrew', module)));
const runtime = 'growth.document.pptx/dist/engine/pptxRuntime';
const { createPptxDocumentSession } = await load(runtime + '/session.js');
const { parsePptxDocument } = await load(runtime + '/parser/document.js');
const { applyPptxTransaction } = await load(runtime + '/editor/transaction.js');
const { compilePptxArchive } = await load(runtime + '/compiler/package.js');
const base = join(fixtures, 'pptx-18-canvas-geometry-and-groups.pptx');
const shearPath = join(fixtures, 'regressions/group-transforms/pptx-18-non-uniform-group-shear.pptx');
const tableShearPath = join(fixtures, 'regressions/group-transforms/pptx-07-table-group-shear.pptx');
const source = readFileSync(base);
const open = bytes => createPptxDocumentSession(base, bytes);
const find = (slide, id) => slide.elements.find(item => item.id === id);
const command = (slide, shapeId) => ({ kind: 'presentation.ungroupShape', slideId: slide.id, shapeId });
const saveSample = (name, bytes) => {
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, name), bytes);
};

function corners(shape) {
  const { x, y, width, height } = shape.bounds;
  const radians = (shape.rotation ?? 0) * Math.PI / 180;
  return [[0, 0], [1, 0], [0, 1], [1, 1]].map(([horizontal, vertical]) => {
    const dx = (horizontal - .5) * width * (shape.flipHorizontal ? -1 : 1);
    const dy = (vertical - .5) * height * (shape.flipVertical ? -1 : 1);
    return [x + width / 2 + Math.cos(radians) * dx - Math.sin(radians) * dy,
      y + height / 2 + Math.sin(radians) * dx + Math.cos(radians) * dy];
  });
}

function groupCorners(group, shape) {
  return inGroup(group, corners(shape));
}

function inGroup(group, points) {
  const { x, y, width, height } = group.bounds;
  const { rotation, flipHorizontal, flipVertical, childBounds: original } = group;
  const radians = (rotation ?? 0) * Math.PI / 180;
  return points.map(([u, v]) => {
    const dx = ((u - original.x) / original.width - .5) * width * (flipHorizontal ? -1 : 1);
    const dy = ((v - original.y) / original.height - .5) * height * (flipVertical ? -1 : 1);
    return [x + width / 2 + Math.cos(radians) * dx - Math.sin(radians) * dy,
      y + height / 2 + Math.sin(radians) * dx + Math.cos(radians) * dy];
  });
}

function assertCorners(expected, received) {
  assert.equal(received.length, 4);
  received.forEach(([x, y], index) => assert.ok(Math.hypot(x - expected[index][0], y - expected[index][1]) <= 1,
    'corner ' + index + ' did not preserve its authored page position'));
}

test('PPTX-E108 reparents exact AST identities and preserves drawing order and geometry after native compile and reopen', async () => {
  const { ast, entries } = parsePptxDocument(source);
  const archived = structuredClone(entries);
  const [first, unaffected] = ast.presentation.slides;
  const chosen = ['4', '6'];
  const selected = chosen.map(id => find(first, id));
  const originalOrder = first.elements.map(item => item.id);
  const cursor = applyPptxTransaction({ ast, sourceEntries: entries }, {
    kind: 'presentation.groupShapes', slideId: first.id, shapeIds: [...chosen].reverse(), name: 'Evidence group',
  });
  assert.equal(cursor.sourceEntries, entries);
  assert.deepEqual(entries, archived);
  assert.equal(cursor.ast.presentation.slides[1], unaffected);
  const next = cursor.ast.presentation.slides[0];
  const group = next.elements.find(item => item.name === 'Evidence group');
  assert.deepEqual(group.children, selected);
  assert.deepEqual(group.bounds, group.childBounds);
  assert.deepEqual(next.elements.map(item => item.id),
    originalOrder.flatMap(id => id === chosen[1] ? [group.id] : chosen.includes(id) ? [] : [id]));
  assert.equal(find(next, '5'), find(first, '5'));
  assert.deepEqual(next.directElements.find(item => item.id === group.id).children.map(item => item.id), chosen);
  const compiled = compilePptxArchive(cursor.ast, cursor.sourceEntries);
  assert.deepEqual(compiled.changedParts, [first.partPath]);
  const reopened = open(compiled.bytes);
  try {
    const page = reopened.ast().presentation.slides[0];
    const originalGroup = find(page, group.id);
    assert.deepEqual(originalGroup.children.map(item => item.id), chosen);
    for (const [index, item] of originalGroup.children.entries()) assertCorners(corners(selected[index]), groupCorners(originalGroup, item));
    assert.deepEqual(page.elements.map(item => item.id), next.elements.map(item => item.id));
    assert.equal((await reopened.validateSchema({})).invalidParts, 0);
  } finally { reopened.close(); }
  saveSample('pptx-18-grouped-native-cold.pptx', compiled.bytes);
});

test('PPTX-E109 and PPTX-V133 preserve all four authored child corners on the rotated mirrored source and cold rebuild', async () => {
  const { ast, entries } = parsePptxDocument(source);
  const archived = structuredClone(entries);
  const [unaffected, second] = ast.presentation.slides;
  const original = find(second, '7');
  assert.equal(original.rotation, 20);
  assert.equal(original.flipHorizontal, true);
  const before = new Map(original.children.map(child => [child.id, groupCorners(original, child)]));
  const cursor = applyPptxTransaction({ ast, sourceEntries: entries }, command(second, original.id));
  assert.equal(cursor.sourceEntries, entries);
  assert.deepEqual(entries, archived);
  assert.equal(cursor.ast.presentation.slides[0], unaffected);
  const edit = cursor.ast.presentation.slides[1];
  assert.equal(find(edit, original.id), undefined);
  for (const [id, points] of before) assertCorners(points, corners(find(edit, id)));
  const compiled = compilePptxArchive(cursor.ast, cursor.sourceEntries);
  assert.deepEqual(compiled.changedParts, [second.partPath]);
  const reopened = open(compiled.bytes);
  try {
    const restored = reopened.ast().presentation.slides[1];
    assert.equal(find(restored, original.id), undefined);
    for (const [id, points] of before) assertCorners(points, corners(find(restored, id)));
    assert.deepEqual(restored.elements.map(item => item.id), edit.elements.map(item => item.id));
    assert.equal((await reopened.validateSchema({})).invalidParts, 0);
  } finally { reopened.close(); }
  saveSample('pptx-18-ungrouped-native-cold.pptx', compiled.bytes);
});

test('PPTX group events follow prior and later AST edits and can repeatedly reparent a nested group', () => {
  const session = open(source);
  try {
    const first = () => session.ast().presentation.slides[0];
    const id = first().id;
    const edit = payload => session.apply({ ...payload, slideId: id });
    const group = (name, shapeIds) => {
      assert.equal(edit({ kind: 'presentation.groupShapes', name, shapeIds }).changed, true);
      return first().elements.find(item => item.name === name);
    };
    assert.equal(edit({ kind: 'presentation.setShapeTransform', shapeId: '4', bounds: { ...find(first(), '4').bounds, x: 1200000 } }).changed, true);
    const inner = group('Nested inner', ['4', '5']);
    const outer = group('Nested outer', [inner.id, '6']);
    assert.equal(edit(command(first(), inner.id)).changed, true);
    assert.deepEqual(find(first(), outer.id).children.map(item => item.id), ['4', '5', '6']);
    assert.equal(edit({ kind: 'presentation.setShapeName', shapeId: '6', name: 'Settled member' }).changed, true);
    assert.equal(edit(command(first(), outer.id)).changed, true);
    const last = group('Regrouped', ['4', '6']);
    assert.notEqual(last.id, inner.id);
    assert.notEqual(last.id, outer.id);
    const reopened = open(session.serialize());
    try {
      const page = reopened.ast().presentation.slides[0];
      assert.deepEqual(find(page, last.id).children.map(item => [item.id, item.name, item.bounds.x]),
        last.children.map(item => [item.id, item.name, item.bounds.x]));
      assert.notEqual(find(page, '5'), undefined);
    } finally { reopened.close(); }
  } finally { session.close(); }
});

test('PPTX-E109 preserves native text, both composed frames and exact corners of differently scaled editable members', async () => {
  const original = readFileSync(shearPath);
  const mk = bytes => createPptxDocumentSession(shearPath, bytes);
  const session = mk(original);
  try {
    const ast = session.ast();
    const page = ast.presentation.slides[1];
    const group = find(page, '7');
    assert.equal(group.bounds.width / group.childBounds.width, 1.2);
    assert.equal(group.children.find(item => item.id === '4').rotation, 25);
    assert.equal((await session.validateSchema({})).invalidParts, 0);
    const parsed = parsePptxDocument(original);
    const archived = structuredClone(parsed.entries);
    const applied = applyPptxTransaction({ ast: parsed.ast, sourceEntries: parsed.entries }, command(page, group.id));
    assert.equal(applied.sourceEntries, parsed.entries);
    assert.deepEqual(parsed.entries, archived);
    const live = applied.ast.presentation.slides[1];
    const frames = live.elements.filter(item => item.type === 'group');
    assert.deepEqual(frames.map(frame => frame.children.map(item => item.id)), [['4'], ['5']]);
    assert.equal(find(live, group.id), undefined);
    for (const [index, frame] of frames.entries()) {
      assert.deepEqual(groupCorners(frame, frame.children[0]), groupCorners(group, group.children[index]));
      assert.equal(frame.children[0].text, group.children[index].text);
    }
    const compiled = compilePptxArchive(applied.ast, applied.sourceEntries);
    assert.deepEqual(compiled.changedParts, [page.partPath]);
    const reopened = mk(compiled.bytes);
    try {
      const second = reopened.ast().presentation.slides[1];
      for (const [index, frame] of frames.entries()) {
        const saved = find(second, frame.id);
        assert.deepEqual(groupCorners(saved, saved.children[0]), groupCorners(group, group.children[index]));
        assert.deepEqual(saved.children[0].textBody, group.children[index].textBody);
      }
      assert.equal((await reopened.validateSchema({})).invalidParts, 0);
      const revision = reopened.state().revision;
      assert.throws(() => reopened.apply(command(second, frames[0].id)), /needs its current group frame/u);
      assert.equal(reopened.state().revision, revision);
      assert.equal(reopened.apply({ kind: 'presentation.setShapeText', slideId: page.id, shapeId: '4',
        paragraphs: [{ runs: [{ text: 'Updated interlock' }] }] }).changed, true);
      const edited = mk(reopened.serialize());
      try { assert.equal(find(edited.ast().presentation.slides[1], frames[0].id).children[0].text, 'Updated interlock'); }
      finally { edited.close(); }
    } finally { reopened.close(); }
    assert.equal(session.apply(command(page, group.id)).changed, true);
    const serialized = session.serialize();
    assert.ok(session.undo());
    assert.deepEqual(session.serialize(), original);
    assert.ok(session.redo());
    assert.deepEqual(session.serialize(), serialized);
    saveSample('pptx-18-affine-text-native-cold.pptx', compiled.bytes);
  } finally { session.close(); }
});

test('PPTX-E109 promotes an exact solid marker and keeps the sheared table native in its own frame after a pending group move', async () => {
  const source = readFileSync(tableShearPath);
  const { ast, entries } = parsePptxDocument(source);
  const page = ast.presentation.slides[0];
  const previous = find(page, '7');
  const bounds = { ...previous.bounds, x: previous.bounds.x + 157000, y: previous.bounds.y - 112000 };
  const intended = { ...previous, bounds, rotation: 5 };
  const applied = applyPptxTransaction({ ast, sourceEntries: entries }, { kind: 'document.batch', commands: [
    { kind: 'presentation.setShapeTransform', slideId: page.id, shapeId: '7', bounds, rotation: intended.rotation },
    command(page, '7'),
  ] });
  assert.equal(applied.sourceEntries, entries);
  const next = applied.ast.presentation.slides[0];
  const marker = find(next, '8');
  const frame = next.elements.find(item => item.children?.[0].type === 'table');
  assert.deepEqual(frame.bounds, intended.bounds);
  assert.equal(frame.rotation, intended.rotation);
  assert.deepEqual(frame.children[0].rows, previous.children[0].rows);
  assert.equal(next.elements.indexOf(marker), next.elements.indexOf(frame) + 1);
  assert.deepEqual(groupCorners(frame, frame.children[0]), groupCorners(intended, previous.children[0]));
  assertCorners(groupCorners(intended, previous.children[1]), corners(marker));
  const compiled = compilePptxArchive(applied.ast, applied.sourceEntries);
  assert.deepEqual(compiled.changedParts, [page.partPath]);
  const reopened = createPptxDocumentSession(tableShearPath, compiled.bytes);
  try {
    const cold = reopened.ast().presentation.slides[0];
    const coldFrame = find(cold, frame.id);
    assert.deepEqual(coldFrame.children[0].rows, previous.children[0].rows);
    assert.deepEqual(groupCorners(coldFrame, coldFrame.children[0]), groupCorners(intended, previous.children[0]));
    assertCorners(groupCorners(intended, previous.children[1]), corners(find(cold, '8')));
    assert.equal((await reopened.validateSchema({})).invalidParts, 0);
  } finally { reopened.close(); }
  saveSample('pptx-07-affine-table-native-cold.pptx', compiled.bytes);
});

test('PPTX-E109 retains every ancestor transform, external connector target and leaf timing, and rejects collective timing atomically', async () => {
  const original = readFileSync(shearPath);
  const session = createPptxDocumentSession(shearPath, original);
  const page = () => session.ast().presentation.slides[1];
  const edit = data => session.apply({ ...data, slideId: page().id });
  try {
    edit({ kind: 'presentation.addShape', shapeId: '50', name: 'Ancestor sibling', preset: 'rect',
      bounds: { x: 700000, y: 4100000, width: 650000, height: 320000 } });
    edit({ kind: 'presentation.groupShapes', shapeIds: ['7', '50'], name: 'Authored ancestor' });
    const parentId = page().elements.find(item => item.name === 'Authored ancestor').id;
    const initial = find(page(), parentId);
    edit({ kind: 'presentation.setShapeTransform', shapeId: parentId, rotation: -11, flipVertical: true,
      bounds: { ...initial.bounds, width: Math.round(initial.bounds.width * .87) } });
    edit({ kind: 'presentation.addConnector', shapeId: '100', preset: 'straightConnector1',
      bounds: { x: 500000, y: 500000, width: 700000, height: 900000 }, startConnection: { shapeId: '4', index: 0 } });
    edit({ kind: 'presentation.addAnimation', shapeId: '4', preset: 'appear', trigger: 'onClick' });
    const parent = find(page(), parentId);
    const inner = parent.children.find(item => item.id === '7');
    const connector = find(page(), '100');
    const timing = page().timing;
    assert.ok(timing);
    edit(command(page(), inner.id));
    const live = find(page(), parentId);
    const frames = live.children.filter(item => item.type === 'group');
    assert.deepEqual(frames.map(item => item.children[0].id), ['4', '5']);
    assert.deepEqual(live.children.map(item => item.id), [...frames.map(item => item.id), '50']);
    assert.equal(find(page(), '100'), connector);
    assert.equal(page().timing, timing);
    const world = inner.children.map(child => inGroup(parent, groupCorners(inner, child)));
    frames.forEach((frame, index) => assert.deepEqual(inGroup(live, groupCorners(frame, frame.children[0])), world[index]));
    const bytes = session.serialize();
    const cold = createPptxDocumentSession(shearPath, bytes);
    try {
      const second = cold.ast().presentation.slides[1];
      const restored = find(second, parentId);
      restored.children.filter(item => item.type === 'group').forEach((frame, index) => {
        assert.deepEqual(inGroup(restored, groupCorners(frame, frame.children[0])), world[index]);
      });
      assert.deepEqual(find(second, '100').startConnection, connector.startConnection);
      assert.ok(second.animations.some(item => item.targetShapeId === '4'));
      assert.equal((await cold.validateSchema({})).invalidParts, 0);
    } finally { cold.close(); }
    saveSample('pptx-18-affine-nested-anchors-native-cold.pptx', bytes);
    edit({ kind: 'presentation.addAnimation', shapeId: frames[0].id, preset: 'appear', trigger: 'onClick' });
    const before = session.ast();
    const revision = session.state().revision;
    assert.throws(() => edit(command(page(), frames[0].id)), /timing targets the group/u);
    assert.equal(session.ast(), before);
    assert.equal(session.state().revision, revision);
  } finally { session.close(); }
});
