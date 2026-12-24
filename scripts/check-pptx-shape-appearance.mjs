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

const name = 'pptx-73-native-shape-picture-appearance.pptx';
const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-shape-appearance');
const load = module => import(pathToFileURL(join(tree,'node_modules/@mokrew',module)));
const { createPptxDocumentSession } = await load('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const { compilePptxArchive } = await load('growth.document.pptx/dist/engine/pptxRuntime/compiler/package.js');
const { applyPptxTransaction } = await load('growth.document.pptx/dist/engine/pptxRuntime/editor/transaction.js');
const { readPptxAgentView } = await load('growth.document.pptx/dist/engine/pptxRuntime/ast/agentView.js');
const { readOoxmlArchive } = await load('document/dist/opc/opc/package.js');
const { parseOoxmlPackageModel, ooxmlContentTypeForPart } = await load('document/dist/opc/ooxml/packageModel.js');
const file = join(fixtures,name);
const original = readFileSync(file);
const archive = readOoxmlArchive(original);
const bitmap = readFileSync(join(fixtures,'pptx-73-shape-picture-fill-source.png'));
const open = (bytes = original) => createPptxDocumentSession(file,bytes);
const slide = (session,index) => session.ast().presentation.slides[index];
const shape = (session,index,id) => slide(session,index).elements.find(item => item.id === id);
const decode = bytes => new TextDecoder().decode(bytes);
const effectDefinitions = [
  ['PPTX-E181','outerShdw',{radius:8,color:'#19263b',opacity:85,direction:0,distance:22},/blurRad="101600" dist="279400" dir="0"/u],
  ['PPTX-E182','softEdge',{radius:16},/rad="203200"/u],
  ['PPTX-E183','glow',{radius:22,color:'#e1184a',opacity:100},/rad="279400"/u],
  ['PPTX-E184','reflection',{radius:2,opacity:65,distance:4,extent:60},/blurRad="25400" dist="50800"/u],
];

function preservedExcept(written, changed) {
  for (const [part,data] of archive) if (!changed.includes(part)) assert.ok(Buffer.from(data).equals(Buffer.from(written.get(part))),part);
}
function saved(name,bytes) {
  mkdirSync(output,{recursive:true});
  writeFileSync(join(output,name),bytes);
}

test('PPTX-E181–E184 draw four independently editable shape effects using native effectLst children', () => {
  const session = open();
  try {
    for (const [index,[id,effect,settings,attrs]] of effectDefinitions.entries()) {
      const shapeId = String(index+4);
      const command = { kind:'presentation.setShapeEffect',slideId:slide(session,0).id,shapeId,effect,settings };
      assert.equal(shape(session,0,shapeId).effects.length,0);
      assert.equal(session.apply(command).changed,true,id);
      assert.equal(session.apply(command).changed,false,id);
      assert.equal(shape(session,0,shapeId).effects[0].type,effect);
      const bytes = readOoxmlArchive(session.serialize());
      const xml = decode(bytes.get('ppt/slides/slide1.xml'));
      assert.match(xml,new RegExp('<a:' + effect + '\\b[^>]*' + attrs.source));
      preservedExcept(bytes,['ppt/slides/slide1.xml']);
      const still = open(session.serialize());
      try {
        assert.deepEqual(shape(still,0,shapeId).effects,shape(session,0,shapeId).effects,id);
        assert.equal(still.apply({ ...command,settings:null }).changed,true);
        assert.equal(shape(still,0,shapeId).effects.length,0);
      } finally { still.close(); }
    }
    saved('pptx-73-native-shape-effects-reopened.pptx',session.serialize());
  } finally { session.close() }
});

test('PPTX-E178 and C005/C014/C015 import PNG assets into the current AST and compile a standalone package', () => {
  const session = open();
  try {
    const slideId = slide(session,1).id;
    const initial = session.ast();
    for (const [shapeId,mode] of [['4','stretch'],['5','tile']]) {
      const command = { kind:'presentation.setShapePictureFill',slideId,shapeId,fill:{ mode,mimeType:'image/png',dataBase64:bitmap.toString('base64') } };
      const receipt = session.apply(command);
      assert.equal(receipt.changed,true);
      assert.equal(session.apply(command).changed,false);
      const fill = shape(session,1,shapeId).fill;
      assert.equal(fill.kind,'image');
      assert.equal(fill.mode,mode);
      assert.deepEqual(session.readPreviewResource(fill.resourceId).bytes, bitmap);
      assert.deepEqual(readPptxAgentView(session.ast(), { scope: 'shape',slideId,shapeId }).pptx.shape.fill, fill);
      assert.ok(receipt.changedParts.includes('ppt/slides/slide2.xml'));
      assert.ok(receipt.changedParts.includes('ppt/slides/_rels/slide2.xml.rels'));
      assert.ok(receipt.changedParts.includes(fill.partPath));
    }
    assert.equal(session.ast().source,initial.source);
    assert.equal(session.ast().presentation.slides[0],initial.presentation.slides[0]);
    const bytes = session.serialize();
    assert.deepEqual(compilePptxArchive(session.ast(), archive).bytes, bytes, 'AST and source parts suffice without session history');
    const edited = readOoxmlArchive(bytes);
    const slideXml = decode(edited.get('ppt/slides/slide2.xml'));
    assert.match(slideXml,/<a:blipFill><a:blip r:embed="rIdMokrewPictureFill4"\s*\/><a:srcRect\s*\/><a:stretch><a:fillRect\s*\/><\/a:stretch><\/a:blipFill>/u);
    assert.match(slideXml,/<a:blipFill><a:blip r:embed="rIdMokrewPictureFill5"\s*\/><a:srcRect\s*\/><a:tile sx="100000" sy="100000"/u);
    preservedExcept(edited,['ppt/slides/slide2.xml','ppt/slides/_rels/slide2.xml.rels','[Content_Types].xml']);
    const pkg = parseOoxmlPackageModel(edited);
    const relationships = pkg.relationshipSets.find(set => set.sourcePart === 'ppt/slides/slide2.xml').relationships;
    for (const id of ['4','5']) {
      const fill = shape(session,1,id).fill;
      const relation = relationships.find(item => item.id === fill.relationshipId);
      assert.deepEqual([relation.targetMode,relation.resolvedTarget],['Internal',fill.partPath]);
      assert.equal(ooxmlContentTypeForPart(pkg.contentTypes,fill.partPath),'image/png');
      assert.deepEqual(Buffer.from(edited.get(fill.partPath)),bitmap);
    }
    const reopened = open(bytes);
    try {
      const fill = shape(reopened,1,'4').fill;
      assert.deepEqual(fill,shape(session,1,'4').fill);
      assert.equal(shape(reopened,1,'5').fill.mode,'tile');
      assert.equal(reopened.apply({kind:'presentation.setShapeStyle',slideId,shapeId:'4',fill:{color:'#5682AC'}}).changed,true);
      assert.equal(readOoxmlArchive(reopened.serialize()).has(fill.partPath),false);
    } finally { reopened.close(); }
    saved('pptx-73-native-shape-picture-fill-reopened.pptx',bytes);
  } finally { session.close() }
});

test('PPTX E178 round trip preserves source bytes until compile and discards unreferenced staged picture assets', () => {
  const session = open();
  try {
    const ast = session.ast();
    const { id: slideId } = slide(session,1);
    const base = { kind: 'presentation.setShapePictureFill',slideId,shapeId: '4' };
    const command = { ...base, fill: { mode: 'tile', mimeType: 'image/png', dataBase64: bitmap.toString('base64') } };
    const candidate = applyPptxTransaction({ ast, sourceEntries: archive, revision: 0 }, command);
    assert.equal(candidate.sourceEntries, archive);
    const asset = candidate.ast.presentation.slides[1].elements.find(item => item.id === '4').fill;
    assert.equal(archive.has(asset.partPath), false);
    assert.deepEqual(candidate.ast.pictureFillAssets[asset.partPath], { mimeType: 'image/png', dataBase64: bitmap.toString('base64') });
    const placement = { ...base, fill: { mode: 'stretch' } };
    const solid = { kind: 'presentation.setShapeStyle',slideId,shapeId: '4', fill: { color: '#5682AC' } };
    assert.throws(() => session.apply({ kind: 'document.batch', commands: [command, { ...base, fill: { mode: 'tile', tile: { scaleX: 0 } } }] }), /tile scale/u);
    assert.equal(session.ast(),ast);
    assert.deepEqual(session.serialize(),original);
    session.apply(command);
    assert.equal(session.apply(placement).changed, true);
    assert.equal(shape(session,1,'4').fill.resourceId,asset.partPath);
    assert.equal(session.undo(), true);
    assert.equal(shape(session,1,'4').fill.mode,'tile');
    assert.equal(session.redo(), true);
    assert.equal(shape(session,1,'4').fill.mode,'stretch');
    session.apply(solid);
    assert.throws(() => session.readPreviewResource(asset.partPath), /preview resource was not found/u);
    assert.equal(readOoxmlArchive(session.serialize()).has(asset.partPath),false);
  } finally { session.close() }
});

test('PPTX C013/C014 compile a tiled picture fill in Strict DrawingML and validate the new package', async () => {
  const strictFile = join(fixtures,'pptx-37-strict-channel-survey.pptx');
  const session = createPptxDocumentSession(strictFile,readFileSync(strictFile));
  try {
    const target = slide(session,0);
    const shapeId = target.elements.find(item => item.type === 'shape').id;
    const command = {
      kind: 'presentation.setShapePictureFill', slideId: target.id, shapeId,
      fill: { mode: 'tile', mimeType: 'image/png', dataBase64: bitmap.toString('base64'),
        tile: { scaleX: 83.1274, scaleY: 102.5, offsetX: -1900, offsetY: 7400, alignment: 'ctr', flip: 'x' } },
    };
    session.apply(command);
    const bytes = session.serialize();
    const entries = readOoxmlArchive(bytes);
    assert.match(decode(entries.get(target.partPath)),/<a:tile sx="83\.127%" sy="102\.5%" tx="-1900" ty="7400" algn="ctr" flip="x"/u);
    const reopened = createPptxDocumentSession(strictFile,bytes);
    try {
      assert.equal(reopened.ast().presentation.conformance,'strict');
      assert.deepEqual(shape(reopened,0,shapeId).fill,shape(session,0,shapeId).fill);
      const result = await reopened.validateSchema({});
      assert.equal(result.invalidParts,0,JSON.stringify(result.issues));
      assert.ok(result.checkedParts>0);
    } finally { reopened.close(); }
    saved('pptx-37-strict-tiled-picture-fill-reopened.pptx',bytes);
  } finally { session.close(); }
});

test('PPTX C014/C016/C017 checks a new JPEG part, catches a dangling target and retains a declared external link', () => {
  const session = open();
  const jpeg = readFileSync(join(fixtures,'pptx-73-shape-picture-fill-source.jpg'));
  try {
    const { id: slideId, partPath: slidePart } = slide(session,1);
    const shapeId = '4';
    const target = 'https://example.invalid/pptx-briefing';
    session.apply({ kind: 'document.batch', commands: [
      { kind: 'presentation.setShapePictureFill', slideId, shapeId,
        fill: { mode: 'stretch', mimeType: 'image/jpeg', dataBase64: jpeg.toString('base64') } },
      { kind: 'presentation.setShapeAction', slideId, shapeId, event: 'click',
        action: { kind: 'external', target, tooltip: 'External briefing' } },
    ] });
    const fill = shape(session,1,shapeId).fill;
    assert.equal(ooxmlContentTypeForPart(parseOoxmlPackageModel(archive).contentTypes,fill.partPath),undefined);
    const savedBytes = session.serialize();
    const entries = readOoxmlArchive(savedBytes);
    assert.deepEqual(Buffer.from(entries.get(fill.partPath)),jpeg);
    const pkg = parseOoxmlPackageModel(entries);
    assert.equal(pkg.contentTypes.overrides['/' + fill.partPath],'image/jpeg');
    assert.equal(ooxmlContentTypeForPart(pkg.contentTypes,fill.partPath),'image/jpeg');
    const rels = pkg.relationshipSets.find(item => item.sourcePart === slidePart);
    const external = rels.relationships.find(item => item.target === target);
    assert.equal(external.targetMode,'External');
    assert.match(decode(entries.get(rels.relationshipPart)), /Target="https:\/\/example\.invalid\/pptx-briefing" TargetMode="External"/u);
    const fresh = open(savedBytes);
    try {
      assert.deepEqual(shape(fresh,1,shapeId).fill,fill);
      assert.equal(shape(fresh,1,shapeId).clickAction.target,target);
      const broken = new Map(entries);
      broken.delete(fill.partPath);
      assert.throws(() => compilePptxArchive(fresh.ast(),broken), /relationship target is missing|relationship.*target.*not found/iu);
      assert.deepEqual(fresh.serialize(),savedBytes);
    } finally { fresh.close(); }
    saved('pptx-73-jpeg-fill-and-external-link-reopened.pptx',savedBytes);
  } finally { session.close(); }
});

test('PPTX P143 reopens an authored picture fill and changes placement while preserving its native picture bytes', () => {
  const authoredFile = join(fixtures,'pptx-43-native-contours-and-fills.pptx');
  const session = createPptxDocumentSession(authoredFile,readFileSync(authoredFile));
  try {
    const { id: slideId, partPath } = slide(session,0);
    const shapeId = '14';
    const initial = shape(session,0,shapeId).fill;
    assert.equal(initial.kind,'image');
    assert.ok(initial.relationshipId && initial.partPath && initial.width > 0 && initial.height > 0);
    const image = session.readPreviewResource(initial.resourceId).bytes;
    const nextMode = initial.mode === 'tile' ? 'stretch' : 'tile';
    const receipt = session.apply({ kind: 'presentation.setShapePictureFill', slideId, shapeId, fill: { mode: nextMode } });
    assert.deepEqual(receipt.changedParts,[partPath]);
    const bytes = session.serialize();
    const reopened = createPptxDocumentSession(authoredFile,bytes);
    try {
      const fill = shape(reopened,0,shapeId).fill;
      assert.equal(fill.mode,nextMode);
      assert.deepEqual([fill.relationshipId, fill.resourceId, fill.sourceBounds],[initial.relationshipId,initial.resourceId,initial.sourceBounds]);
      assert.deepEqual(reopened.readPreviewResource(fill.resourceId).bytes,image);
    } finally { reopened.close(); }
    saved('pptx-43-authored-shape-picture-fill-reopened.pptx',bytes);
  } finally { session.close(); }
});
