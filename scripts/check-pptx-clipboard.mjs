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
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-clipboard');
const load = module => import(pathToFileURL(join(tree, 'node_modules/@mokrew', module)));
const runtime = 'growth.document.pptx/dist/engine/pptxRuntime';
const { createPptxDocumentSession } = await load(runtime + '/session.js');
const { parsePptxDocument } = await load(runtime + '/parser/document.js');
const { applyPptxTransaction } = await load(runtime + '/editor/transaction.js');
const { compilePptxArchive } = await load(runtime + '/compiler/package.js');
const { readOoxmlArchive } = await load('document/dist/opc/opc/package.js');
const sourceFile = 'pptx-19-object-clipboard-and-trigger.pptx';
const destFile = 'pptx-18-canvas-geometry-and-groups.pptx';
const chartFile = 'pptx-07-tables-and-charts.pptx';
const painterFile = 'pptx-20-object-painters-and-drawing.pptx';
const bytes = name => readFileSync(join(fixtures, name));
const open = (name, input = bytes(name)) => createPptxDocumentSession(join(fixtures, name), input);
const named = (page, name) => page.elements.find(item => item.name === name);
const wanted = ['Transfer trigger', 'Transfer destination', 'Transfer path', 'Transfer diagram'];
const accept = page => wanted.map(name => named(page, name));
const save = (name, input) => {
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, name), input);
};
const paste = (dataBase64, slideId, sameDocument = false) => ({
  kind: 'presentation.pasteShapes', slideId, sameDocument, dataBase64,
});
const copy = (session, names = wanted) => {
  const page = session.ast().presentation.slides[0];
  return session.preview({ view: 'shape-clipboard', slideId: page.id, shapeIds: names.map(name => named(page, name).id) }).dataBase64;
};
function checkRelationships(slide, copied) {
  const [trigger, target, connector, picture] = copied;
  assert.deepEqual(connector.startConnection, { shapeId: trigger.id, index: 1 });
  assert.deepEqual(connector.endConnection, { shapeId: target.id, index: 3 });
  const animation = slide.animations.find(item => item.targetShapeId === target.id);
  assert.ok(animation);
  assert.equal(animation.triggerShapeId, trigger.id);
  assert.equal(animation.durationMs, 725);
  assert.equal(animation.delayMs, 150);
  assert.equal(picture.clickAction.target, 'https://example.org/dispatch');
  assert.equal(picture.clickAction.tooltip, 'Read the dispatcher guide');
}

test('Copies a committed AST subtree across pages and preserves source map, timing targets and stable identities before compile', async () => {
  const session = open(sourceFile);
  try {
    const data = copy(session);
    const { ast, entries } = parsePptxDocument(bytes(sourceFile));
    const prior = structuredClone(entries);
    const [origin, dest] = ast.presentation.slides;
    const edited = applyPptxTransaction({ ast, sourceEntries: entries }, paste(data, dest.id, true));
    assert.equal(edited.sourceEntries, entries);
    assert.deepEqual(entries, prior);
    assert.equal(edited.ast.presentation.slides[0], origin);
    const pasted = edited.ast.presentation.slides[1];
    const items = accept(pasted);
    assert.deepEqual(items.map(shape => [shape.name, shape.bounds]), accept(origin).map(shape => [shape.name, shape.bounds]));
    assert.ok(items.every(item => !dest.elements.some(previous => previous.id === item.id)));
    assert.equal(pasted.elements.some(shape => shape.name === 'Unselected tracking label'), false);
    assert.ok(edited.ast.textBodiesBySlide[pasted.id].boxes[items[0].id].syntax);
    checkRelationships(pasted, items);
    const archive = compilePptxArchive(edited.ast, edited.sourceEntries);
    assert.ok(archive.changedParts.includes(dest.partPath));
    assert.ok(!archive.changedParts.includes(origin.partPath));
    const reopened = open(sourceFile, archive.bytes);
    try {
      const slide = reopened.ast().presentation.slides[1];
      const restored = accept(slide);
      assert.deepEqual(restored.map(item => item.id), items.map(item => item.id));
      checkRelationships(slide, restored);
      assert.equal((await reopened.validateSchema({})).invalidParts, 0);
    } finally { reopened.close(); }
    save('pptx-19-paste-next-page-native-cold.pptx', archive.bytes);
  } finally { session.close(); }
});

test('Repeated cross-file paste stages distinct dependency graphs, references and real preview bytes in the same compound edit', async () => {
  const src = open(sourceFile), dest = open(destFile);
  try {
    const data = copy(src);
    const before = dest.ast().presentation.slides[1];
    const command = paste(data, before.id);
    const originalPicture = accept(src.ast().presentation.slides[0]).at(-1);
    const originalAsset = src.readPreviewResource(originalPicture.resourceId).bytes;
    assert.equal(dest.apply({ kind: 'document.batch', commands: [command, command] }).changed, true);
    const current = dest.ast().presentation.slides[1];
    const inserted = current.elements.slice(before.elements.length);
    assert.equal(inserted.length, 8);
    assert.equal(new Set(inserted.map(item => item.id)).size, 8);
    assert.notEqual(inserted[3].resourceId, inserted[7].resourceId);
    assert.deepEqual(dest.readPreviewResource(inserted[3].resourceId).bytes, originalAsset);
    assert.deepEqual(dest.readPreviewResource(inserted[7].resourceId).bytes, originalAsset);
    checkRelationships(current, inserted.slice(0, 4));
    checkRelationships(current, inserted.slice(4));
    const native = dest.serialize();
    const prior = readOoxmlArchive(bytes(destFile)), saved = readOoxmlArchive(native);
    assert.deepEqual(saved.get(dest.ast().presentation.slides[0].partPath), prior.get(dest.ast().presentation.slides[0].partPath));
    assert.equal(dest.undo(), true);
    assert.equal(dest.ast().presentation.slides[1].elements.length, before.elements.length);
    assert.throws(() => dest.readPreviewResource(inserted[3].resourceId), /was not found/u);
    assert.equal(dest.redo(), true);
    assert.deepEqual(dest.readPreviewResource(inserted[3].resourceId).bytes, originalAsset);
    const reopened = open(destFile, native);
    try {
      const cold = reopened.ast().presentation.slides[1];
      assert.deepEqual(cold.elements.slice(-8).map(item => item.id), inserted.map(item => item.id));
      for (const offset of [0, 4]) checkRelationships(cold, cold.elements.slice(-8 + offset).slice(0, 4));
      assert.equal((await reopened.validateSchema({})).invalidParts, 0);
    } finally { reopened.close(); }
    save('pptx-19-cross-file-paste-native-cold.pptx', native);
  } finally { src.close(); dest.close(); }
});

test('Reports detached endpoints and omitted click triggers while keeping the surviving native attachment', async () => {
  const source = open(sourceFile), target = open(destFile);
  try {
    const origin = source.ast().presentation.slides[0];
    const selection = source.preview({ view: 'shape-clipboard', slideId: origin.id,
      shapeIds: [named(origin, 'Transfer destination').id, named(origin, 'Transfer path').id] });
    assert.deepEqual(selection.loss, { detachedEndpoints: 1, omittedTriggers: 1 });
    assert.equal(selection.hasTiming, false);
    const before = target.ast().presentation.slides[0];
    assert.equal(target.apply(paste(selection.dataBase64, before.id)).changed, true);
    const saved = target.serialize();
    const reopened = open(destFile, saved);
    try {
      const page = reopened.ast().presentation.slides[0];
      const [destination, connector] = page.elements.slice(before.elements.length);
      assert.equal(connector.startConnection, undefined);
      assert.deepEqual(connector.endConnection, { shapeId: destination.id, index: 3 });
      assert.equal(page.animations.some(effect => effect.targetShapeId === destination.id), false);
      assert.equal((await reopened.validateSchema({})).issueCount, 0);
    } finally { reopened.close(); }
    save('pptx-115-omitted-targets-reopened.pptx', saved);
  } finally { source.close(); target.close(); }
});

test('A transplanted native editable chart keeps its complete workbook graph in a newly staged slide', async () => {
  const src = open(chartFile), dest = open(destFile);
  try {
    const chartSlide = src.ast().presentation.slides.find(page => page.elements.some(item => item.type === 'chart'));
    const chart = chartSlide.elements.find(item => item.type === 'chart');
    const data = src.preview({ view: 'shape-clipboard', slideId: chartSlide.id, shapeIds: [chart.id] }).dataBase64;
    const source = parsePptxDocument(bytes(destFile));
    const snapshot = { ast: source.ast, sourceEntries: source.entries };
    const add = { kind: 'presentation.addSlide', name: 'Staged chart target' };
    const targetId = applyPptxTransaction(snapshot, add).ast.presentation.slides.at(-1).id;
    const proposal = { kind: 'document.batch', commands: [add, paste(data, targetId)] };
    const draft = applyPptxTransaction(snapshot, proposal);
    assert.equal(draft.sourceEntries, source.entries);
    assert.equal(source.ast.presentation.slides.some(item => item.id === targetId), false);
    const page = draft.ast.presentation.slides.find(item => item.id === targetId);
    assert.ok(page);
    const imported = page.elements.find(item => item.type === 'chart');
    assert.equal(imported.editableData, true);
    assert.notEqual(imported.partPath, chart.partPath);
    assert.deepEqual(imported.series, chart.series);
    assert.ok(draft.ast.clipboardAssets[imported.sourceWorkbook.partPath]);
    const coldBytes = compilePptxArchive(draft.ast, draft.sourceEntries).bytes;
    const cold = open(destFile, coldBytes);
    try {
      const recovered = cold.ast().presentation.slides.find(item => item.id === targetId).elements.find(item => item.type === 'chart');
      assert.deepEqual(recovered.series, chart.series);
      assert.deepEqual(cold.readPart(recovered.sourceWorkbook.partPath), src.readPart(chart.sourceWorkbook.partPath));
      assert.equal((await cold.validateSchema({})).invalidParts, 0);
    } finally { cold.close(); }
    save('pptx-07-chart-and-workbook-paste-native-cold.pptx', coldBytes);
  } finally { src.close(); dest.close(); }
});

test('Animation painter edits the current timing AST while retaining the target drawing and surrounding effects before native compile', async () => {
  const session = open(painterFile);
  try {
    const { ast, entries } = parsePptxDocument(bytes(painterFile));
    const prior = structuredClone(entries);
    const [first, second] = ast.presentation.slides;
    const from = named(first, 'Release design'), to = named(second, 'Receiving target');
    const source = first.animations.find(item => item.targetShapeId === from.id);
    const dataBase64 = session.preview({ view: 'shape-clipboard', slideId: first.id, shapeIds: [from.id] }).dataBase64;
    const draft = applyPptxTransaction({ ast, sourceEntries: entries }, {
      kind: 'presentation.paintShapeAnimation', slideId: second.id, shapeId: to.id, dataBase64, sameDocument: true,
    });
    assert.equal(draft.sourceEntries, entries);
    assert.deepEqual(entries, prior);
    assert.equal(draft.ast.presentation.slides[0], first);
    const draftSlide = draft.ast.presentation.slides[1];
    assert.equal(draftSlide.elements, second.elements);
    assert.notEqual(draftSlide.timing, second.timing);
    const [painted, existing] = draftSlide.animations;
    assert.equal(painted.targetShapeId, to.id);
    for (const key of ['preset', 'presetClass', 'durationMs', 'delayMs', 'trigger']) assert.equal(painted[key], source[key], key);
    assert.deepEqual(existing, second.animations[1]);
    const saveRoundTrip = compilePptxArchive(draft.ast, draft.sourceEntries);
    assert.deepEqual(saveRoundTrip.changedParts, [second.partPath]);
    const cold = open(painterFile, saveRoundTrip.bytes);
    try {
      assert.deepEqual(cold.ast().presentation.slides[1].animations, draftSlide.animations);
      assert.equal((await cold.validateSchema({})).invalidParts, 0);
    } finally { cold.close(); }
    save('pptx-20-animation-painter-native-cold.pptx', saveRoundTrip.bytes);
  } finally { session.close(); }
});
