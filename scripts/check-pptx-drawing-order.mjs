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
const artifacts = resolve(process.argv[3] ?? 'dist/test-results/pptx-drawing-order');
const load = (pkg, member) => import(pathToFileURL(join(tree, 'node_modules/@mokrew', pkg, 'dist', member)));
const { createPptxDocumentSession } = await load('growth.document.pptx', 'engine/pptxRuntime/session.js');
const { compilePptxArchive } = await load('growth.document.pptx', 'engine/pptxRuntime/compiler/package.js');
const { readOoxmlArchive } = await load('document', 'opc/opc/package.js');
const read = name => readFileSync(join(fixtures, name));
const open = (name, bytes = read(name)) => createPptxDocumentSession(name.split('/').at(-1), bytes);
const slide = (session, id) => session.ast().presentation.slides.find(item => item.id === id);
const ids = items => items.map(item => item.id);
const byId = (shapes, id) => shapes.find(item => item.id === id);
const reorder = (session, slideId, shapeId, position) =>
  session.apply({ kind: 'presentation.reorderShape', slideId, shapeId, position });
const compatibility = xml => xml.match(/<[\w-]+:AlternateContent\b[^>]*>[\s\S]*?<\/[\w-]+:AlternateContent>/gu) ?? [];
const unselected = xml => xml.match(/<[\w-]+:Fallback\b[^>]*>[\s\S]*?<\/[\w-]+:Fallback>/gu) ?? [];

function output(name, bytes) {
  mkdirSync(artifacts, { recursive: true });
  writeFileSync(join(artifacts, name), bytes);
}

const cases = [
  {
    file: 'pptx-27-decorative-reading-order-and-group-layers.pptx', slideId: '256', shapeId: '22', position: 3,
    before: ['66', '29', '99', '43', '22', '23', '59'], after: ['66', '29', '99', '22', '43', '23', '59'], label: 'group',
  },
  {
    file: 'pptx-36-dispatch-package.pptx', slideId: '257', shapeId: '7', position: 5,
    before: ['7', '2', '3', '4', '5', '6'], after: ['2', '3', '4', '5', '6', '7'], label: 'compatibility',
  },
  {
    file: 'pptx-43-native-contours-and-fills.pptx', slideId: '257', shapeId: 'rIdGeometryInk', position: 0,
    before: ['2', '3', '5', '6', '7', '8', '9', 'rIdGeometryInk'], after: ['rIdGeometryInk', '2', '3', '5', '6', '7', '8', '9'],
    label: 'ink-relationship',
  },
  {
    file: 'pptx-68-editable-ink-and-show-annotations.pptx', slideId: '256', shapeId: '70', position: 0,
    before: ['8', '2', '3', '4', '5', '6', '7', '70'], after: ['70', '8', '2', '3', '4', '5', '6', '7'], label: 'ink-wrapper',
  },
];
for (const { file, slideId, shapeId, position, before, after, label } of cases) {
  test('PPTX-E515 writes the current drawing order with ' + label, async () => {
    const doc = open(file);
    try {
      const authored = readOoxmlArchive(read(file));
      const previous = slide(doc, slideId);
      const original = doc.ast();
      const next = reorder(doc, slideId, shapeId, position);
      assert.deepEqual(ids(previous.elements), before);
      assert.deepEqual(ids(previous.directElements), before);
      assert.deepEqual(ids(slide(doc, slideId).directElements), after);
      assert.deepEqual(ids(slide(doc, slideId).elements), after);
      assert.deepEqual(doc.ast().shapeStructureEdits.at(-1).siblingOrder, after);
      assert.equal(doc.ast().source, original.source);
      for (const child of previous.elements) assert.equal(byId(slide(doc, slideId).elements, child.id), child);
      assert.equal(next.structuralChanges[0].after, position);
      const agent = doc.preview({ view: 'pptx-agent-ast', selector: { scope: 'shape', slideId, shapeId } });
      assert.equal(agent.pptx.shape.position, position);
      const compiled = compilePptxArchive(doc.ast(), authored).bytes;
      assert.deepEqual(compiled, doc.serialize());
      const native = readOoxmlArchive(compiled);
      assert.deepEqual([...authored.keys()].filter(path => !Buffer.from(authored.get(path)).equals(native.get(path))), [previous.partPath]);
      const sourceBranches = compatibility(Buffer.from(authored.get(previous.partPath)).toString());
      const savedBranches = compatibility(Buffer.from(native.get(previous.partPath)).toString());
      assert.deepEqual(savedBranches.slice().sort(), sourceBranches.slice().sort());
      if (label === 'compatibility' || label === 'ink-wrapper') assert.ok(sourceBranches.length);
      const reopened = open(file, compiled);
      try {
        assert.deepEqual(ids(slide(reopened, slideId).directElements), after);
        assert.deepEqual(ids(slide(reopened, slideId).elements), after);
        const report = await reopened.validateSchema({});
        const uri = label === 'compatibility' ? [
          ['invalid-target-uri', 'package/hall/inspection.xml', 'invalidExampleUri', 'https://example.com/a%Q0', 'inherited'],
        ] : [];
        assert.equal(report.invalidParts, uri.length);
        assert.deepEqual(report.issues.map(i => [i.code, i.sourcePart, i.relationshipId, i.target, i.origin]), uri);
      } finally { reopened.close(); }
      output('pptx-drawing-order-' + label + '-reopened.pptx', compiled);
    } finally { doc.close(); }
  });
}

test('PPTX-E515 reorders nested groups without changing neighboring groups or authored shape properties', async () => {
  const file = cases[0].file;
  const doc = open(file);
  try {
    const root = slide(doc, '256');
    const route = byId(root.directElements, '43');
    const ownGroup = byId(route.children, '54');
    reorder(doc, '256', '17', 0);
    const draft = slide(doc, '256');
    assert.deepEqual(ids(draft.elements), ids(root.elements));
    const subgroup = byId(byId(draft.directElements, '43').children, '54');
    assert.deepEqual(ids(subgroup.children), ['17', '77']);
    assert.equal(subgroup.children[0], ownGroup.children[1]);
    assert.equal(byId(draft.directElements, '22'), byId(root.directElements, '22'));
    const bytes = doc.save();
    const reopened = open(file, bytes);
    try {
      const group = byId(byId(slide(reopened, '256').elements, '43').children, '54');
      assert.deepEqual(ids(group.children), ['17', '77']);
      assert.equal((await reopened.validateSchema({})).invalidParts, 0);
    } finally { reopened.close(); }
    output('pptx-27-nested-drawing-order-reopened.pptx', bytes);
  } finally { doc.close(); }
});

test('PPTX drawing order can reorder the active compatibility branch without changing its fallback or interleaving it', async () => {
  const file = 'regressions/drawing-order/pptx-02-multi-shape-compatibility-order.pptx';
  const doc = open(file);
  try {
    const sourcePart = slide(doc, '256').partPath;
    const original = doc.ast();
    const oldFallback = unselected(Buffer.from(doc.readPart(sourcePart)).toString());
    assert.ok(oldFallback[0]?.includes('Fallback lower rectangle'));
    assert.equal((await doc.validateSchema({})).invalidParts, 0);
    assert.throws(() => reorder(doc, '256', '7', 5), /cannot split/u);
    assert.equal(doc.ast(), original);
    assert.deepEqual(doc.serialize(), read(file));
    assert.equal(reorder(doc, '256', '6', 4).changed, true);
    assert.equal(reorder(doc, '256', '7', 0).changed, true);
    const current = ['7', '9', '2', '3', '4', '6', '5', '8'];
    assert.deepEqual(ids(slide(doc, '256').directElements), current);
    const bytes = doc.save();
    const reopened = open(file, bytes);
    try {
      assert.deepEqual(ids(slide(reopened, '256').elements), current);
      assert.deepEqual(unselected(Buffer.from(reopened.readPart(sourcePart)).toString()), oldFallback);
      assert.equal((await reopened.validateSchema({})).invalidParts, 0);
    } finally { reopened.close(); }
    output('pptx-02-compatibility-multi-child-reopened.pptx', bytes);
  } finally { doc.close(); }
});
