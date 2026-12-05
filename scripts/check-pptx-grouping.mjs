import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-grouping');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const load = module => import(pathToFileURL(join(tree, 'node_modules/@mokrew', module)));
const runtime = 'growth.document.pptx/dist/engine/pptxRuntime';
const { createPptxDocumentSession } = await load(runtime + '/session.js');
const { parsePptxDocument } = await load(runtime + '/parser/document.js');
const { applyPptxTransaction } = await load(runtime + '/editor/transaction.js');
const { compilePptxArchive } = await load(runtime + '/compiler/package.js');
const base = join(fixtures, 'pptx-18-canvas-geometry-and-groups.pptx');
const shearPath = join(fixtures, 'regressions/group-transforms/pptx-18-non-uniform-group-shear.pptx');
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
  const { x, y, width, height } = group.bounds;
  const { rotation, flipHorizontal, flipVertical, childBounds: original } = group;
  const radians = (rotation ?? 0) * Math.PI / 180;
  return corners(shape).map(([u, v]) => {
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
    assert.equal(session.state().legacyFallbackCount, 0);
    const reopened = open(session.serialize());
    try {
      const page = reopened.ast().presentation.slides[0];
      assert.deepEqual(find(page, last.id).children.map(item => [item.id, item.name, item.bounds.x]),
        last.children.map(item => [item.id, item.name, item.bounds.x]));
      assert.notEqual(find(page, '5'), undefined);
    } finally { reopened.close(); }
  } finally { session.close(); }
});

test('An anisotropically scaled group with a rotated member rejects shear without changing AST, history or native bytes', async () => {
  const original = readFileSync(shearPath);
  const session = createPptxDocumentSession(shearPath, original);
  try {
    const ast = session.ast();
    const page = ast.presentation.slides[1];
    const group = find(page, '7');
    assert.equal(group.bounds.width / group.childBounds.width, 1.2);
    assert.equal(group.children.find(item => item.id === '4').rotation, 25);
    assert.equal((await session.validateSchema({})).invalidParts, 0);
    const revision = session.state().revision;
    assert.throws(() => session.apply(command(page, group.id)), /would skew shape 4/u);
    assert.equal(session.state().revision, revision);
    assert.equal(session.ast(), ast);
    assert.deepEqual(session.serialize(), original);
  } finally { session.close(); }
});
