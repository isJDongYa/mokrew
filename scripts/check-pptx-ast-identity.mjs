import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';

const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-ast-identity');
const moduleUrl = path => pathToFileURL(join(tree, 'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime', path));
const { createPptxDocumentSession } = await import(moduleUrl('session.js'));
const { readPptxAgentView } = await import(moduleUrl('ast/agentView.js'));
const { allocatePptxNativeId } = await import(moduleUrl('ast/nodeIdentity.js'));
const sample = 'pptx-02-shapes-groups-and-layering.pptx';
const open = (name = sample, bytes = readFileSync(join(fixtures, name))) => createPptxDocumentSession(name, bytes);
const save = (name, bytes) => {
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, name), bytes);
};
const sha = bytes => createHash('sha256').update(bytes).digest('hex');
const readShape = (doc, slideId, shapeId) => readPptxAgentView(doc.ast(), { scope: 'shape', slideId, shapeId }).pptx.shape;
const readSlide = (doc, slideId) => readPptxAgentView(doc.ast(), { scope: 'slide', slideId }).pptx.slide;
const addShape = (slideId, text, shapeId) => ({ kind: 'presentation.addTextShape', slideId, text,
  ...(shapeId ? { shapeId } : {}), bounds: { x: 2_600_000, y: 2_000_000, width: 3_100_000, height: 600_000 } });
const deleteShape = (slideId, shapeId) => ({ kind: 'presentation.deleteShape', slideId, shapeId });

const sourceSlideId = '256', retiredShapeId = '9';
const shapeGone = /PPTX 形状已失效或不存在/u;
const slideGone = /PPTX 幻灯片已失效或不存在/u;

test('PPTX-A008 rejects an old shape after same-batch replacement, and after the saved package is reopened', () => {
  const doc = open();
  const original = readShape(doc, sourceSlideId, retiredShapeId);
  assert.equal(original.nodeId, 'pptx:shape:256:9');
  const replacement = 'Replacement drawing has a fresh identity';
  const result = doc.apply({ kind: 'document.batch', commands: [
    deleteShape(sourceSlideId, retiredShapeId), addShape(sourceSlideId, replacement),
  ] });
  const inserted = result.structuralChanges.find(change => change.kind === 'insert').nodeId;
  const newShapeId = inserted.split(':').at(-1);
  assert.notEqual(inserted, original.nodeId);
  assert.throws(() => readShape(doc, sourceSlideId, original.shapeId), shapeGone);
  assert.equal(readShape(doc, sourceSlideId, newShapeId).text, replacement);
  assert.throws(() => doc.apply({ kind: 'presentation.setShapeName', slideId: sourceSlideId,
    shapeId: original.shapeId, name: 'Accidentally renamed target' }), /shape was not found/u);
  const bytes = doc.save();
  doc.close();

  const written = open(sample, bytes);
  assert.throws(() => readShape(written, sourceSlideId, original.shapeId), shapeGone);
  assert.equal(readShape(written, sourceSlideId, newShapeId).nodeId, inserted);
  assert.equal(readShape(written, sourceSlideId, newShapeId).text, replacement);
  assert.equal(written.preview().presentation.slides[0].elements.find(shape => shape.id === newShapeId).text, replacement);
  assert.deepEqual(written.serialize(), bytes);
  written.close();
  save('pptx-02-retired-shape-reference-reopened.pptx', bytes);
  save('shape-identity.json', JSON.stringify({ fixture: sample, original, inserted, newShapeId, outputSha256: sha(bytes) }, null, 2) + '\n');
});

test('PPTX-A008 remembers a deleted shape and page across reopening before either replacement is created', () => {
  const doc = open();
  const finalSlide = doc.ast().presentation.slides.at(-1);
  const retiredSlide = readSlide(doc, finalSlide.id);
  const retiredShape = readShape(doc, sourceSlideId, retiredShapeId);
  doc.apply({ kind: 'document.batch', commands: [deleteShape(sourceSlideId, retiredShapeId),
    { kind: 'presentation.deleteSlide', slideId: finalSlide.id }] });
  const deleted = doc.save();
  doc.close();

  const opened = open(sample, deleted);
  assert.throws(() => readShape(opened, sourceSlideId, retiredShape.shapeId), shapeGone);
  assert.throws(() => readSlide(opened, retiredSlide.slideId), slideGone);
  assert.throws(() => opened.apply(addShape(sourceSlideId, 'A caller cannot resurrect a retired shape', retiredShapeId)), /was retired/u);
  opened.apply(addShape(sourceSlideId, 'Added after reopening a deleted shape'));
  const newSlide = opened.apply({ kind: 'presentation.addSlide', name: 'Page added after reopening' });
  const newId = newSlide.structuralChanges.find(change => change.kind === 'insert').nodeId.split(':').at(-1);
  assert.notEqual(newId, retiredSlide.slideId);
  assert.equal(readSlide(opened, newId).name, 'Page added after reopening');
  const bytes = opened.save();
  opened.close();
  const reopened = open(sample, bytes);
  assert.throws(() => readSlide(reopened, retiredSlide.slideId), slideGone);
  assert.throws(() => readShape(reopened, sourceSlideId, retiredShape.shapeId), shapeGone);
  assert.equal(readSlide(reopened, newId).name, 'Page added after reopening');
  assert.equal(reopened.ast().presentation.conformance, 'transitional');
  reopened.close();
  save('pptx-02-retired-slide-and-shape-reopened.pptx', bytes);
});

test('PPTX-A008 retires identities discarded by undo, preserving surviving objects', () => {
  const doc = open();
  const originalBytes = doc.serialize();
  const originalAst = doc.ast();
  const active = readShape(doc, sourceSlideId, retiredShapeId);
  const branch = doc.apply(addShape(sourceSlideId, 'Discarded branch')).structuralChanges[0].nodeId;
  assert.equal(doc.undo(), true);
  assert.equal(doc.state().dirty, false);
  assert.equal(doc.ast(), originalAst);
  assert.deepEqual(doc.serialize(), originalBytes);
  assert.equal(doc.redo(), true);
  assert.equal(readShape(doc, sourceSlideId, branch.split(':').at(-1)).text, 'Discarded branch');
  assert.equal(doc.undo(), true);
  const replacement = doc.apply(addShape(sourceSlideId, 'Current branch')).structuralChanges[0].nodeId;
  assert.notEqual(branch, replacement);
  assert.throws(() => readShape(doc, sourceSlideId, branch.split(':').at(-1)), shapeGone);
  assert.deepEqual(readShape(doc, sourceSlideId, retiredShapeId), active);
  doc.close();

  // At the native type's upper bound, allocation uses a free value and excludes retired values.
  assert.equal(allocatePptxNativeId(['4294967295', '1', '2'], 1, 4_294_967_295), '3');
  assert.throws(() => allocatePptxNativeId(['256', '257'], 256, 257), /exhausted/u);
});

test('PPTX-A008 retains identities in the Strict presentation and slide extension slots', async () => {
  const name = 'pptx-37-strict-channel-survey.pptx';
  const doc = open(name);
  const retiredSlide = doc.ast().presentation.slides.at(-1).id;
  const retiredShape = '7';
  assert.equal(readShape(doc, sourceSlideId, retiredShape).name, 'section-label');
  doc.apply({ kind: 'document.batch', commands: [deleteShape(sourceSlideId, retiredShape),
    { kind: 'presentation.deleteSlide', slideId: retiredSlide }] });
  const deleted = doc.save();
  doc.close();
  const reopened = open(name, deleted);
  assert.equal(reopened.ast().presentation.conformance, 'strict');
  assert.deepEqual(reopened.ast().retiredIdentities.slides, [retiredSlide]);
  assert.deepEqual(reopened.ast().retiredIdentities.shapes[sourceSlideId], [retiredShape]);
  assert.throws(() => readSlide(reopened, retiredSlide), slideGone);
  assert.throws(() => readShape(reopened, sourceSlideId, retiredShape), shapeGone);
  assert.match(reopened.readPart('ppt/presentation.xml').toString(), /<p:extLst>.*<mkIdentity:retired/u);
  assert.match(reopened.readPart('ppt/slides/slide1.xml').toString(), /<p:extLst>.*<mkIdentity:retired/u);
  assert.deepEqual(reopened.serialize(), deleted);
  const schema = await reopened.validateSchema({});
  assert.equal(schema.family, 'strict');
  assert.equal(schema.invalidParts, 0, JSON.stringify(schema.issues));
  reopened.close();
  save('pptx-37-strict-retired-identities.pptx', deleted);
});

test('PPTX-A008 preserves exact MCE alternatives when recording a retirement in the same slide part', () => {
  const name = 'comparison-36-opaque-mce-lexicals.pptx';
  const part = 'package/hall/inspection.xml';
  const alternatives = source => source.match(/<mc:AlternateContent>[\s\S]*?<\/mc:AlternateContent>/u)?.[0];
  const doc = open(name);
  const source = doc.readPart(part).toString();
  const original = alternatives(source);
  assert.match(original, /q:stamp = '&#x41;'/u);
  assert.equal(readShape(doc, sourceSlideId, '7').name, 'section-label');
  doc.apply({ kind: 'document.batch', commands: [deleteShape(sourceSlideId, '7'),
    addShape(sourceSlideId, 'New object beside the preserved compatibility branches')] });
  const written = doc.save();
  doc.close();

  const reopened = open(name, written);
  const output = reopened.readPart(part).toString();
  assert.match(output, /<mkIdentity:retired[^>]+ids="7"/u);
  assert.equal(sha(alternatives(output)), sha(original), 'the entire compatibility block retains its original lexical bytes');
  assert.throws(() => readShape(reopened, sourceSlideId, '7'), shapeGone);
  assert.equal(readShape(reopened, sourceSlideId, '2').text, 'Dock transfer inspection');
  reopened.close();
  save('comparison-36-retired-shape-mce-preserved.pptx', written);
});
