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
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { unzipSync } from 'fflate';

const fixtureFolder = join(resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx'), 'regressions/timing-deletion');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-delete-shape');
const metadata = JSON.parse(readFileSync(join(fixtureFolder, 'target-and-cue-fixture.json'), 'utf8'));
const inputPath = join(fixtureFolder, metadata.fixture);
const original = readFileSync(inputPath);
const engine = join(tree, 'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime');
const { createPptxDocumentSession } = await import(pathToFileURL(join(engine,'session.js')));
const { validatePptxPackageForSave } = await import(pathToFileURL(join(engine,'presentation/validation.js')));
const { readOoxmlArchive, readArchiveText, writeArchiveText } = await import(pathToFileURL(
  join(tree,'node_modules/@mokrew/document/dist/opc/opc/package.js')));
const edit = { kind:'presentation.deleteShape', slideId:metadata.slideId, shapeId:metadata.deletedShape };
const select = ast => ast.presentation.slides.find(slide => slide.id === metadata.slideId);
const element = (slide, id) => slide.elements.find(item => item.id === id);

test('PPTX E518/C025 remove the targeted timing tree branches and compile the remaining connector, resource and effects', async () => {
  const session = createPptxDocumentSession(inputPath, original);
  try {
    const baseline = session.ast();
    const source = select(baseline);
    assert.deepEqual(source.animations.map(({id}) => id), metadata.originalAnimations.map(({id}) => id));
    assert.equal(element(source, metadata.survivingConnector).startConnection.shapeId, metadata.deletedShape);
    assert.equal(element(source, metadata.duplicateImageShape).fill.partPath, metadata.sharedResource);
    const originalSchema = await session.validateSchema({});
    assert.equal(originalSchema.invalidParts, 0);
    const sourceConnector = element(source, metadata.survivingConnector);
    const deleted = session.apply(edit);
    assert.deepEqual(deleted.changedParts, [metadata.shapePart]);
    assert.ok(deleted.structuralChanges.some(change => change.kind === 'delete' && change.nodeId.endsWith(':' + metadata.deletedShape)));
    assert.ok(deleted.structuralChanges.some(change => change.property === 'connections'));
    const draft = session.ast();
    const slide = select(draft);
    assert.equal(draft.source, baseline.source);
    assert.equal(draft.presentation.slides[1], baseline.presentation.slides[1]);
    assert.ok(element(source, metadata.deletedShape));
    assert.equal(element(slide, metadata.deletedShape), undefined);
    const connector = element(slide, metadata.survivingConnector);
    assert.equal(connector.startConnection, undefined);
    assert.deepEqual(connector.endConnection, metadata.survivingEndpoint);
    assert.deepEqual(connector.bounds, sourceConnector.bounds);
    assert.deepEqual(slide.animations, source.animations.filter(item => metadata.retainedTimingIds.includes(item.id)));
    assert.ok(metadata.removedTimingIds.every(id => !slide.timingNodeIds.includes(id)));
    assert.deepEqual(session.preview().presentation.slides[0].animations, slide.animations);
    const ai = session.preview({ view:'pptx-agent-ast', selector:{ scope:'timing', slideId:metadata.slideId } }).pptx;
    assert.deepEqual(ai.animations.items, slide.animations);

    assert.equal(session.undo(), true);
    assert.deepEqual(select(session.ast()).animations, source.animations);
    assert.deepEqual(element(select(session.ast()), metadata.survivingConnector), sourceConnector);
    assert.equal(session.redo(), true);
    assert.deepEqual(select(session.ast()).animations, slide.animations);

    const saved = session.save();
    const originalParts = unzipSync(original), savedParts = unzipSync(saved);
    assert.deepEqual(Object.keys(originalParts).sort(), Object.keys(savedParts).sort());
    assert.deepEqual(Object.keys(originalParts).filter(part => !Buffer.from(originalParts[part]).equals(savedParts[part])), [metadata.shapePart]);
    const xml = Buffer.from(savedParts[metadata.shapePart]).toString();
    assert.doesNotMatch(xml, /<a:stCxn\b[^>]*\bid="4"/u);
    assert.match(xml, /<a:endCxn\b[^>]*\bid="6"/u);
    assert.doesNotMatch(xml, /<p:spTgt\b[^>]*\bspid="4"/u);
    assert.doesNotMatch(xml, /<p:tn\b/u);
    assert.match(xml, /<p:bldP\b[^>]*\bspid="7"/u);
    assert.ok(xml.includes(metadata.sharedRelationship));
    assert.deepEqual(validatePptxPackageForSave(readOoxmlArchive(saved)).slides, 2);
    const reopened = createPptxDocumentSession(inputPath, saved);
    try {
      const checked = await reopened.validateSchema({});
      assert.equal(checked.invalidParts, 0, JSON.stringify(checked.issues));
      assert.deepEqual(select(reopened.ast()).animations, slide.animations);
      assert.deepEqual(element(select(reopened.ast()), metadata.survivingConnector).endConnection, connector.endConnection);
      assert.equal(element(select(reopened.ast()), metadata.survivingConnector).startConnection, undefined);
      assert.deepEqual(reopened.serialize(), saved);
      mkdirSync(output,{ recursive:true });
      writeFileSync(join(output,'e518-target-removal-native-reopened.pptx'),saved);
      writeFileSync(join(output,'e518-target-removal-native-proof.json'), JSON.stringify({
        changedParts:deleted.changedParts, deletedNodes:deleted.changedNodeIds, keptAnimations:slide.animations,
        originalSchema:{ checked:originalSchema.checkedParts, invalid:originalSchema.invalidParts },
        reopenedSchema:{ checked:checked.checkedParts, invalid:checked.invalidParts },
      },null,2)+'\n');
    } finally { reopened.close() }
  } finally { session.close() }
});

test('PPTX A013 rejects separately reintroduced local relationships to the deleted drawing and time node', () => {
  const session = createPptxDocumentSession(inputPath,original);
  try {
    session.apply(edit);
    const saved = session.serialize();
    const detected = [];
    for (const [role, reintroduce, target] of [
      ['connector endpoint', xml => xml.replace(/<a:endCxn\b([^>]*?)id="6"/u,'<a:endCxn$1id="4"'), '4'],
      ['animation shape', xml => xml.replace(/<p:spTgt\b([^>]*?)spid="6"/u,'<p:spTgt$1spid="4"'), '4'],
      ['time node', xml => xml.replace(/<p:cond delay="0"\/>/u, '<p:cond evt="onEnd" delay="0"><p:tn val="'
        + metadata.removedTimingIds[0] + '"/></p:cond>'), metadata.removedTimingIds[0]],
    ]) {
      const entries = readOoxmlArchive(saved);
      const xml = readArchiveText(entries,metadata.shapePart);
      const corrupted = reintroduce(xml);
      assert.notEqual(corrupted,xml,role);
      writeArchiveText(entries,metadata.shapePart,corrupted);
      assert.throws(() => validatePptxPackageForSave(entries), error => {
        detected.push({ role, diagnostic:error.diagnostic });
        return error.diagnostic?.code === 'broken-relationship'
          && error.diagnostic.location.partPath === metadata.shapePart && error.diagnostic.location.target === target;
      }, role);
    }
    mkdirSync(output,{ recursive:true });
    writeFileSync(join(output,'a013-deleted-local-reference-proof.json'),JSON.stringify(detected,null,2)+'\n');
  } finally { session.close() }
});

test('Deleting an unsaved video after reordering removes its staged media and captions without a fallback', async () => {
  const session = createPptxDocumentSession(inputPath,original);
  try {
    const shapeId = '90';
    const slideId = metadata.slideId;
    const media = 'pptx-55-replacement-local.webm';
    const assets = resolve(fixtureFolder, '../..');
    const change = (kind, args = {}) => session.apply({ kind:'presentation.' + kind, slideId, shapeId, ...args });
    change('addVideo', { name:media, mimeType:'video/webm', dataBase64:readFileSync(join(assets,media)).toString('base64'),
      bounds:{ x:1_000_000,y:1_000_000,width:1_200_000,height:900_000 } });
    change('addMediaCaption', { label:'Harbor English', language:'en-US',
      dataBase64:readFileSync(join(assets,'pptx-55-harbor-english.vtt')).toString('base64') });
    change('reorderShape',{ position:1 });
    assert.equal(select(session.ast()).elements[1].id,shapeId);
    const staged = element(select(session.ast()), shapeId);
    const removedAssets = [staged.resourceId, staged.mediaCaptions[0].resourceId];
    const beforeDelete = session.entries();
    assert.ok(removedAssets.every(path => beforeDelete.has(path)));
    assert.equal(change('deleteShape').changed,true);
    assert.ok(removedAssets.every(path => !session.ast().resourcePaths.includes(path)));
    const saved = session.serialize();
    const entries = readOoxmlArchive(saved);
    for (const path of removedAssets) assert.equal(entries.has(path),false,path);
    validatePptxPackageForSave(entries);
    const reopened = createPptxDocumentSession(inputPath,saved);
    try {
      assert.equal(element(select(reopened.ast()),shapeId),undefined);
      const schema = await reopened.validateSchema({});
      assert.equal(schema.invalidParts,0);
      mkdirSync(output,{ recursive:true });
      writeFileSync(join(output,'transient-media-deletion-proof.json'),JSON.stringify({
        retiredShape:shapeId, removedAssets, schema:{ checked:schema.checkedParts, invalid:schema.invalidParts },
      },null,2)+'\n');
    } finally { reopened.close() }
  } finally { session.close() }
});

test('Deleting an authored group removes effects on its descendants and retains an independent root effect', async () => {
  const session = createPptxDocumentSession(inputPath,original);
  try {
    const page = () => session.ast().presentation.slides[1];
    const { id:slideId } = page();
    const group = element(page(),'7');
    assert.deepEqual(group.children.map(shape => shape.id),['4','5']);
    for (const animation of [
      { shapeId:'4', preset:'fade', trigger:'onClick' },
      { shapeId:'2', preset:'fade', trigger:'shapeClick', triggerShapeId:'5' },
      { shapeId:'2', preset:'appear', trigger:'onClick' },
    ]) assert.ok(session.apply({ kind:'presentation.addAnimation', slideId, ...animation }).changed);
    const independent = page().animations.find(animation => animation.preset === 'appear');
    assert.ok(session.apply({ kind:'presentation.deleteShape', slideId, shapeId:group.id }).changed);
    assert.equal(element(page(),group.id),undefined);
    assert.deepEqual(page().animations,[independent]);
    const bytes = session.serialize();
    const reopened = createPptxDocumentSession(inputPath,bytes);
    try {
      assert.equal(element(reopened.ast().presentation.slides[1],group.id),undefined);
      assert.deepEqual(reopened.ast().presentation.slides[1].animations,[independent]);
      assert.equal((await reopened.validateSchema({})).invalidParts,0);
      validatePptxPackageForSave(readOoxmlArchive(bytes));
    } finally { reopened.close() }
  } finally { session.close() }
});
