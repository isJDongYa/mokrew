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
import { createHash } from 'node:crypto';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-ast-identity');
const moduleUrl = path => pathToFileURL(join(tree, 'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime', path));
const { createPptxDocumentSession } = await import(moduleUrl('session.js'));
const { readPptxAgentView } = await import(moduleUrl('ast/agentView.js'));
const { allocatePptxNativeId } = await import(moduleUrl('ast/nodeIdentity.js'));
const opcUrl = path => pathToFileURL(join(tree, 'node_modules/@mokrew/document/dist/opc', path));
const { parseOoxmlPackageModel } = await import(opcUrl('ooxml/packageModel.js'));
const { readOoxmlArchive, readArchiveText, writeOoxmlArchive, writeArchiveText } = await import(opcUrl('opc/package.js'));
const { parseOoxmlXml, visitOoxmlElements } = await import(opcUrl('ooxml/xmlAst.js'));
const { processMarkupCompatibility } = await import(opcUrl('ooxml/mce.js'));
const { OOXML_NAMESPACE, SUPPORTED_PPTX_NAMESPACES } = await import(opcUrl('ooxml/namespaces.js'));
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

test('PPTX-A001–A005 keep one live revision and stable identities through native slide edits and reopen', async () => {
  const doc = open();
  const initial = doc.ast();
  const source = initial.presentation.slides[0];
  const originalDrawing = readShape(doc, source.id, retiredShapeId);
  const authoredName = 'Same authored page name';
  const readAgent = (scope, selectors = {}) => doc.preview({ view: 'pptx-agent-ast', selector: { scope, ...selectors } });
  const verifyVersion = update => {
    assert.equal(update.revision, doc.state().revision);
    assert.equal(doc.preview().revision, update.revision);
    assert.equal(readAgent('slide', { slideId: source.id }).revision, update.revision);
    assert.equal(doc.ast().source, initial.source);
    assert.equal(doc.ast().presentation.slides.find(slide => slide.id === source.id), source);
    const page = doc.ast().presentation.slides.indexOf(source) + 1;
    assert.equal(readSlide(doc, source.id).name, 'Slide ' + page);
    assert.equal(doc.preview().presentation.slides[page - 1].name, 'Slide ' + page);
    assert.equal(source.name, 'Slide 1');
    assert.deepEqual(readShape(doc, source.id, retiredShapeId), originalDrawing);
  };
  const blank = doc.apply({ kind: 'presentation.addSlide', name: authoredName, position: 0 });
  verifyVersion(blank);
  const blankId = doc.ast().presentation.slides[0].id;
  assert.equal(readSlide(doc, blankId).name, authoredName);
  const copy = doc.apply({ kind: 'presentation.duplicateSlide', slideId: source.id, name: authoredName, position: 1 });
  verifyVersion(copy);
  const copyId = doc.ast().presentation.slides[1].id;
  assert.equal(readSlide(doc, copyId).name, authoredName);
  assert.notEqual(readSlide(doc, blankId).nodeId, readSlide(doc, copyId).nodeId);
  const copiedDrawing = readShape(doc, copyId, retiredShapeId);
  assert.notEqual(copiedDrawing.nodeId, originalDrawing.nodeId);
  assert.equal(copiedDrawing.text, originalDrawing.text);
  const moved = doc.apply({ kind: 'presentation.moveSlide', slideId: source.id, position: 1 });
  verifyVersion(moved);
  const order = [blankId, source.id, copyId, ...initial.presentation.slides.slice(1).map(slide => slide.id)];
  assert.deepEqual(doc.preview().presentation.slides.map(slide => slide.id), order);
  const bytes = doc.save();
  doc.close();
  const reopened = open(sample, bytes);
  try {
    const ids = reopened.ast().presentation.slides;
    const contents = reopened.readPart('ppt/presentation.xml').toString();
    const nativeOrder = [...contents.matchAll(/<p:sldId\b[^>]*\bid="(\d+)"[^>]*\br:id="([^"]+)"/gu)]
      .map(([, id, relationship]) => [id, relationship]);
    assert.deepEqual(nativeOrder, ids.map(slide => [slide.id, slide.relationshipId]));
    assert.deepEqual(nativeOrder.map(([id]) => id), order);
    const pkg = parseOoxmlPackageModel(readOoxmlArchive(bytes));
    const relationships = pkg.relationshipSets.find(set => set.sourcePart === 'ppt/presentation.xml').relationships;
    for (const slide of ids) {
      assert.equal(relationships.find(relation => relation.id === slide.relationshipId)?.resolvedTarget, slide.partPath);
    }
    assert.equal(new Set(ids.map(slide => slide.partPath)).size, ids.length);
    assert.deepEqual(ids.filter(slide => slide.name === authoredName).map(slide => slide.id), [blankId, copyId]);
    assert.equal(readShape(reopened, source.id, retiredShapeId).nodeId, originalDrawing.nodeId);
    assert.equal(readShape(reopened, copyId, retiredShapeId).nodeId, copiedDrawing.nodeId);
    assert.equal((await reopened.validateSchema({})).invalidParts, 0);
    save('pptx-02-slide-lineage-reopened.pptx', bytes);
    save('slide-lineage.json', JSON.stringify({ order, nativeOrder, originalDrawing, copiedDrawing, outputSha256: sha(bytes) }, null, 2) + '\n');
  } finally { reopened.close(); }
});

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

test('PPTX reserves inactive branch IDs for tables, drawings and media on original and copied pages', async () => {
  const file = 'pptx-36-dispatch-package.pptx';
  const part = 'ppt/slides/slide2.xml';
  const archive = readOoxmlArchive(readFileSync(join(fixtures, file)));
  const authored = readArchiveText(archive, part);
  const source = authored.replace(/(<mc:Choice\b[\s\S]*?<p:cNvPr id=")2/u, (_whole, prefix) => prefix + '8');
  assert.notEqual(source, authored);
  const choiceNamespace = source.match(/xmlns:q="([^"]+)"/u)?.[1];
  assert.ok(choiceNamespace && !SUPPORTED_PPTX_NAMESPACES.has(choiceNamespace));
  writeArchiveText(archive, part, source);
  const nativeIds = xml => nativeDrawingIds(xml, part, choiceNamespace);
  assert.ok(nativeIds(source).includes('8'), 'the alternate profile sees the preserved native drawing');

  const session = open(file, writeOoxmlArchive(archive));
  const slide = session.ast().presentation.slides[1];
  const bounds = { x: 250000, y: 250000, width: 900000, height: 500000 };
  const add = (slideId, shapeId) => ({ kind: 'presentation.addTable', slideId, bounds, rows: 1, columns: 1, shapeId });
  const addAudio = (slideId, shapeId) => ({ kind: 'presentation.addAudio', slideId, shapeId, bounds,
    name: 'Harbor cue', mimeType: 'audio/wav', dataBase64: readFileSync(join(fixtures, 'pptx-53-harbor-cue.wav')).toString('base64') });
  try {
    assert.equal(slide.elements.some(drawing => drawing.id === '8'), false, 'the active projection excludes the authored choice');
    assert.ok(session.ast().authoredShapeIdsBySlide[slide.id].includes('8'));
    assert.equal(session.apply({ kind: 'presentation.duplicateSlide', slideId: slide.id, name: 'Retains alternate drawing IDs' }).changed, true);
    const copy = session.ast().presentation.slides.at(-1);
    for (const target of [slide.id, copy.id]) {
      const before = session.ast();
      assert.throws(() => session.apply(add(target, '8')), /ID already exists or was retired/u);
      assert.throws(() => session.apply(addShape(target, 'Hidden ID collision', '8')), /ID already exists or was retired/u);
      assert.throws(() => session.apply(addAudio(target, '8')), /ID already exists or was retired/u);
      assert.strictEqual(session.ast(), before);
      assert.equal(session.apply(add(target)).changed, true);
      assert.equal(session.ast().presentation.slides.find(item => item.id === target).elements.at(-1).id, '9');
      assert.equal(session.apply(addAudio(target)).changed, true);
      const last = session.ast().presentation.slides.find(item => item.id === target).elements.at(-1);
      assert.deepEqual([last.type, last.id], ['audio', '10']);
    }

    assert.equal(session.apply({ kind: 'presentation.addSlide', name: 'Unrelated page with independent identities' }).changed, true);
    const unrelated = session.ast().presentation.slides.at(-1);
    assert.equal(session.apply(add(unrelated.id, '8')).changed, true);
    const bytes = session.save();
    const reopened = open(file, bytes);
    try {
      for (const target of [slide.id, copy.id]) {
        const found = reopened.ast().presentation.slides.find(item => item.id === target);
        const xml = reopened.readPart(found.partPath).toString();
        const ids = nativeIds(xml);
        assert.equal(ids.length, new Set(ids).size, JSON.stringify(ids));
        assert.ok(['8','9','10'].every(id => ids.includes(id)));
        assert.equal(found.elements.find(item => item.id === '10').type, 'audio');
        assert.ok(!reopened.ast().retiredIdentities.shapes[target]?.includes('8'));
      }
      const own = reopened.ast().presentation.slides.find(item => item.id === unrelated.id);
      assert.equal(own.elements.find(item => item.id === '8').type, 'table');
      // P083 deliberately contains a malformed external URI. There must be
      // no XML errors and no additional or changed relationship diagnostics.
      const report = await reopened.validateSchema({});
      assert.equal(report.invalidParts, 1);
      assert.deepEqual(report.issues.map(i => [i.code, i.sourcePart, i.relationshipId, i.target, i.origin]), [
        ['invalid-target-uri', 'package/hall/inspection.xml', 'invalidExampleUri', 'https://example.com/a%Q0', 'inherited'],
      ]);
    } finally { reopened.close(); }
    save('pptx-36-table-inactive-branch-ids-preserved.pptx', bytes);
  } finally { session.close(); }
});

function nativeDrawingIds(xml, part, choiceNamespace) {
  const ids = [];
  const namespaces = new Set([...SUPPORTED_PPTX_NAMESPACES, choiceNamespace]);
  visitOoxmlElements(processMarkupCompatibility(parseOoxmlXml(xml, part), namespaces), node => {
    if (node.name.localName === 'cNvPr' && node.name.namespaceUri === OOXML_NAMESPACE.presentationml) {
      ids.push(node.attributes.find(({ name }) => name.namespaceUri === '' && name.localName === 'id')?.value);
    }
  });
  return ids;
}

test('PPTX E516/E223 reserve copied inactive group identities before another drawing is inserted', async () => {
  const file = 'pptx-18-canvas-geometry-and-groups.pptx';
  const part = 'ppt/slides/slide2.xml';
  const choiceNamespace = 'urn:mokrew:fixture:inactive-group-drawing';
  const archive = readOoxmlArchive(readFileSync(join(fixtures, file)));
  const authored = readArchiveText(archive, part);
  const source = authored.replace(/<p:sp><p:nvSpPr><p:cNvPr id="4"[\s\S]*?<\/p:sp>/u, shape =>
    '<mc:AlternateContent xmlns:mc="' + OOXML_NAMESPACE.markupCompatibility + '" xmlns:q="' + choiceNamespace
    + '"><mc:Choice Requires="q">' + shape.replace('cNvPr id="4"', 'cNvPr id="55"')
    + '</mc:Choice><mc:Fallback>' + shape + '</mc:Fallback></mc:AlternateContent>');
  assert.notEqual(source, authored);
  writeArchiveText(archive, part, source);

  const session = open(file, writeOoxmlArchive(archive));
  try {
    const initial = session.ast();
    const slide = initial.presentation.slides[1];
    const page = id => session.ast().presentation.slides.find(item => item.id === id);
    const duplicate = (shapeId, name) => {
      const result = session.apply({ kind: 'presentation.duplicateShape', slideId: slide.id, shapeId, name });
      assert.equal(result.changed, true);
      return page(slide.id).elements.find(item => item.name === name);
    };
    assert.ok(initial.authoredGroupShapeIdsBySlide[slide.id]['7'].includes('55'));
    const first = duplicate('7', 'First native group copy');
    const second = duplicate(first.id, 'Second native group copy');
    const chosen = nativeDrawingIds(session.readPart(part).toString(), part, choiceNamespace);
    assert.equal(chosen.length, new Set(chosen).size);
    const selected = new Set(page(slide.id).elements.flatMap(shape => [shape.id, ...(shape.children ?? []).map(child => child.id)]));
    const copiedHidden = chosen.filter(id => !selected.has(id) && id !== '1' && id !== '55');
    assert.equal(copiedHidden.length, 2);
    assert.ok(copiedHidden.every(id => session.ast().authoredShapeIdsBySlide[slide.id].includes(id)));
    assert.equal(first.children.length, second.children.length);

    const table = (slideId, shapeId) => ({ kind: 'presentation.addTable', slideId, shapeId, rows: 1, columns: 1,
      bounds: { x: 250000, y: 250000, width: 900000, height: 500000 } });
    const before = session.ast();
    assert.throws(() => session.apply(table(slide.id, copiedHidden.at(-1))), /ID already exists or was retired/u);
    assert.strictEqual(session.ast(), before);
    assert.equal(session.apply(table(slide.id)).changed, true);
    assert.equal(session.apply({ kind: 'presentation.duplicateSlide', slideId: slide.id, name: 'Page containing two copied groups' }).changed, true);
    const copy = session.ast().presentation.slides.at(-1);
    assert.throws(() => session.apply(table(copy.id, copiedHidden[0])), /ID already exists or was retired/u);
    assert.equal(session.apply(table(copy.id)).changed, true);
    assert.strictEqual(session.ast().source, initial.source);

    const bytes = session.save();
    const reopened = open(file, bytes);
    try {
      for (const id of [slide.id, copy.id]) {
        const current = reopened.ast().presentation.slides.find(item => item.id === id);
        const ids = nativeDrawingIds(reopened.readPart(current.partPath).toString(), current.partPath, choiceNamespace);
        assert.equal(ids.length, new Set(ids).size, JSON.stringify(ids));
        assert.ok(copiedHidden.every(hidden => ids.includes(hidden)));
        assert.ok(copiedHidden.every(hidden => !reopened.ast().retiredIdentities.shapes[id]?.includes(hidden)));
      }
      assert.equal((await reopened.validateSchema({})).invalidParts, 0);
    } finally { reopened.close(); }
    save('pptx-18-groups-and-table-inactive-ids-preserved.pptx', bytes);
  } finally { session.close(); }
});
test('Retired slide IDs accumulate over separate saves without taking ownership of adjacent extensions', async () => {
  const name = 'pptx-15-section-organization.pptx';
  const { restorePptxOpaqueMarkup } = await import(moduleUrl('compiler/opaqueMarkup.js'));
  const part = 'ppt/presentation.xml';
  const foreign = doc => doc.ast().source.opaqueMarkup.find(record => record.name === 'qa:record' && record.partPath === part);
  for (const archiveMode of ['incremental', 'full']) {
    let session = open(name);
    try {
      const expected = foreign(session).lexical;
      const retired = [];
      for (const slideId of ['258', '261', '260']) {
        session.apply({ kind: 'presentation.deleteSlide', slideId });
        session.undo();
        session.redo();
        retired.push(slideId);
        const bytes = session.serialize({ archiveMode });
        session.close();
        session = open(name, bytes);
        assert.deepEqual(new Set(session.ast().retiredIdentities.slides), new Set(retired));
        assert.equal(foreign(session).lexical, expected);
        assert.ok(!session.ast().source.opaqueMarkup.some(record => record.name === 'mkIdentity:retired'));
      }
      session.apply({ kind: 'document.batch', commands: session.ast().presentation.sections
        .map(section => ({ kind: 'presentation.deleteSection', sectionId: section.id })) });
      const bytes = session.serialize({ archiveMode });
      session.close();
      session = open(name, bytes);
      assert.deepEqual(session.ast().presentation.sections, []);
      assert.equal(foreign(session).lexical, expected);
      const original = session.readPart(part);
      const damaged = Buffer.from(original.toString().replace('paper-copy', 'damaged'));
      assert.throws(() => restorePptxOpaqueMarkup(new Map([[part, damaged]]), new Map([[part, original]]),
        session.ast().source.opaqueMarkup), /保留扩展/u);
      session.apply({ kind: 'presentation.addSlide', position: 3 });
      assert.ok(!retired.includes(session.ast().presentation.slides.at(-1).id));
    } finally { session.close(); }
  }
});
