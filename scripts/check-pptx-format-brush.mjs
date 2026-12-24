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

const root = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-format-brush');
const load = module => import(pathToFileURL(join(tree, 'node_modules/@mokrew', module)));
const runtime = 'growth.document.pptx/dist/engine/pptxRuntime';
const { createPptxDocumentSession } = await load(runtime + '/session.js');
const { parsePptxDocument } = await load(runtime + '/parser/document.js');
const { applyPptxTransaction } = await load(runtime + '/editor/transaction.js');
const { compilePptxArchive } = await load(runtime + '/compiler/package.js');
const { readOoxmlArchive } = await load('document/dist/opc/opc/package.js');
const { parseOoxmlPackageModel } = await load('document/dist/opc/ooxml/packageModel.js');

const painter = 'pptx-20-object-painters-and-drawing.pptx';
const contour = 'pptx-43-native-contours-and-fills.pptx';
const theme = 'regressions/format-brush/pptx-20-theme-reference-brush.pptx';
const bytes = name => readFileSync(join(root, name));
const open = (name, input = bytes(name)) => createPptxDocumentSession(join(root, name), input);
const object = (slide, id) => slide.elements.find(drawing => drawing.id === id);
const source = session => session.ast().presentation.slides[0];
const target = session => session.ast().presentation.slides[1];
const style = shape => ({ fill: shape.fill, line: shape.line, effects: shape.effects, appearance3d: shape.appearance3d });
const capture = (session, shapeId = '4') => session.preview({ view: 'shape-clipboard', slideId: source(session).id,
  shapeIds: [shapeId], includeTiming: false }).dataBase64;
const brush = (slideId, dataBase64, shapeId = '4', sameDocument = true) => ({
  kind: 'presentation.paintShapeFormat', slideId, shapeId, dataBase64, sameDocument,
});
const evidence = (name, input) => {
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, name), input);
};

test('E121 mutates just the current target style AST and compiles the original native geometry and text unchanged', async () => {
  const session = open(painter);
  try {
    const data = capture(session);
    const { ast, entries } = parsePptxDocument(bytes(painter));
    const before = structuredClone(entries);
    const [first, second] = ast.presentation.slides;
    const authored = object(first, '4'), receiving = object(second, '4');
    const draft = applyPptxTransaction({ ast, sourceEntries: entries }, brush(second.id, data));
    assert.equal(draft.sourceEntries, entries);
    assert.deepEqual(entries, before);
    assert.equal(draft.ast.presentation.slides[0], first);
    const painted = object(draft.ast.presentation.slides[1], receiving.id);
    assert.deepEqual(style(painted), style(authored));
    assert.equal(painted.geometry, receiving.geometry);
    assert.equal(painted.bounds, receiving.bounds);
    assert.equal(painted.textBody, receiving.textBody);
    const compiled = compilePptxArchive(draft.ast, draft.sourceEntries);
    assert.deepEqual(compiled.changedParts, [second.partPath]);
    const cold = open(painter, compiled.bytes);
    try {
      const reopened = object(target(cold), receiving.id);
      assert.deepEqual(style(reopened), style(authored));
      assert.deepEqual(reopened.geometry, receiving.geometry);
      assert.deepEqual(reopened.textBody, receiving.textBody);
      assert.equal((await cold.validateSchema({})).invalidParts, 0);
    } finally { cold.close(); }
    evidence('pptx-20-format-brush-native-cold.pptx', compiled.bytes);
  } finally { session.close(); }
});

test('A format brush supersedes earlier style writes and preserves later writes within the same AST transaction', () => {
  const session = open(painter);
  try {
    const data = capture(session);
    const slideId = target(session).id, shapeId = '4';
    const outline = { kind: 'presentation.setShapeStyle', slideId, shapeId };
    const shadow = { kind: 'presentation.setShapeEffect', slideId, shapeId, effect: 'outerShdw' };
    const painted = brush(slideId, data);
    session.apply({ kind: 'document.batch', commands: [
      { ...outline, fill: { kind: 'solid', color: '#982720' }, line: { color: '#1A89F3' } },
      { ...shadow, settings: { radius: 2, distance: 10, direction: 120, opacity: 80, color: '#BA2828' } },
      painted,
      { ...outline, line: { color: '#56138B' } },
    ] });
    const before = object(source(session), '4');
    const current = object(target(session), shapeId);
    assert.deepEqual(current.fill, before.fill);
    assert.deepEqual(current.effects, before.effects);
    assert.equal(current.line.color, '#56138B');
    const cold = open(painter, session.serialize());
    try { assert.deepEqual(style(object(target(cold), shapeId)), style(current)); }
    finally { cold.close(); }
  } finally { session.close(); }
});

test('A picture fill brush carries its actual PNG and preserves a shared native relationship until all owners release it', async () => {
  const first = open(contour), second = open(painter);
  try {
    const sourceFill = object(source(first), '14').fill;
    const originalAsset = first.readPreviewResource(sourceFill.resourceId).bytes;
    const image = capture(first, '14');
    const regular = capture(second);
    first.apply(brush(source(first).id, regular, '14', false));
    assert.deepEqual(object(source(first), '15').fill.resourceId, sourceFill.resourceId);
    assert.deepEqual(first.readPreviewResource(sourceFill.resourceId).bytes, originalAsset);
    const retained = readOoxmlArchive(first.serialize());
    const originalGraph = parseOoxmlPackageModel(retained);
    assert.ok(originalGraph.relationshipSets.find(item => item.sourcePart === source(first).partPath)?.relationships
      .some(item => item.id === sourceFill.relationshipId && item.resolvedTarget === sourceFill.partPath));

    second.apply(brush(target(second).id, image, '4', false));
    const added = object(target(second), '4').fill;
    assert.equal(added.kind, 'image');
    assert.notEqual(added.resourceId, sourceFill.resourceId);
    assert.deepEqual(second.readPreviewResource(added.resourceId).bytes, originalAsset);
    const compiled = second.serialize();
    const reopened = open(painter, compiled);
    try {
      assert.deepEqual(reopened.readPreviewResource(object(target(reopened), '4').fill.resourceId).bytes, originalAsset);
      assert.equal((await reopened.validateSchema({})).invalidParts, 0);
    } finally { reopened.close(); }
    second.apply(brush(target(second).id, regular));
    assert.throws(() => second.readPreviewResource(added.resourceId), /was not found/u);
    assert.ok(!readOoxmlArchive(second.serialize()).has(added.partPath));
    evidence('pptx-20-format-brush-image-native-cold.pptx', compiled);
  } finally { first.close(); second.close(); }
});

test('The captured p:style references remain native and resolve against the destination theme after cold opening', async () => {
  const session = open(theme);
  try {
    const original = object(source(session), '4');
    assert.equal(original.fill.kind, 'gradient');
    assert.equal(original.effects[0].type, 'outerShdw');
    session.apply(brush(target(session).id, capture(session)));
    const painted = object(target(session), '4');
    assert.deepEqual(style(painted), style(original));
    const saved = session.serialize();
    const rawSlide = Buffer.from(readOoxmlArchive(saved).get(target(session).partPath)).toString();
    assert.match(rawSlide, /<a:fillRef idx="2">/u);
    assert.match(rawSlide, /<a:effectRef idx="3">/u);
    const cold = open(theme, saved);
    try {
      assert.equal((await cold.validateSchema({})).invalidParts, 0);
      assert.deepEqual(style(object(target(cold), '4')), style(painted));
    } finally { cold.close(); }
    evidence('pptx-20-format-brush-theme-references-native-cold.pptx', saved);
  } finally { session.close(); }
});
