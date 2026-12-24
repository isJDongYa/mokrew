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
import { basename, join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { unzipSync, zipSync } from 'fflate';

const fixtures=resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output=resolve(process.argv[3] ?? 'dist/test-results/pptx-native-model3d');
const { createPptxDocumentSession }=await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
const { compilePptxArchive }=await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/compiler/package.js')));
const { readOoxmlArchive }=await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/document/dist/opc/opc/package.js')));
const { validatePptxPackageForSave }=await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/presentation/validation.js')));
const file='pptx-81-reusable-survey-prism-model.pptx';
const dualFile='regressions/pptx-107-native-model-sources.pptx';
const payload='ppt/media/survey-prism.glb';
const png='ppt/media/survey-prism-preview.png';
const sourceLink='https://assets.example.invalid/survey-prism.glb';
function verifyPage(page, dual) {
  assert.deepEqual(page.elements.map(node=>[node.id,node.type,node.resourceId]),[['87','image',png],['88','image',png]]);
  const [embedded,external]=page.models3d;
  assert.deepEqual([embedded.drawingId,embedded.primaryDrawingId,embedded.relationshipId,embedded.partPath,embedded.resourceId],
    ['87','77','rIdEmbeddedPrism',payload,payload]);
  assert.equal(embedded.contentType,'model/gltf.binary');
  assert.equal(embedded.relationshipType,'http://schemas.microsoft.com/office/2017/06/relationships/model3d');
  assert.deepEqual([embedded.raster.relationshipId,embedded.raster.partPath,embedded.raster.resourceId],['rIdPrismPreview',png,png]);
  assert.equal(embedded.raster.renderer,'EchoInk Test Projection');
  assert.equal(embedded.raster.rendererVersion,'1');
  assert.equal(embedded.raster.sources.embedded.validRelationship,true);
  assert.deepEqual([embedded.sources.embedded.validRelationship,embedded.sources.embedded.targetMode],[true,'Internal']);
  assert.deepEqual([external.drawingId,external.primaryDrawingId,external.targetMode,external.externalTarget],['88','78','External',sourceLink]);
  assert.equal(external.resourceId,undefined);
  assert.equal(external.sources.embedded,undefined);
  assert.equal(external.sources.linked.target,sourceLink);
  assert.equal(external.sources.linked.validRelationship,true);
  assert.deepEqual(embedded.sources.linked, dual ? external.sources.linked : undefined);
  assert.equal(embedded.externalTarget,dual ? sourceLink : undefined);
}

function verifyAgent(session, page) {
  const read = selector => session.preview({ view:'pptx-agent-ast', selector:{ scope:'model3d', page, ...selector } });
  const first = read({ limit:1 });
  assert.equal(first.pptx.scope,'model3d');
  assert.equal(first.pptx.models.total,2);
  assert.deepEqual(first.pptx.models.items.map(model=>model.primaryDrawingId),['77']);
  assert.deepEqual(read({ snapshot: session.preview({ view: 'pptx-agent-ast' }).snapshot, offset:1,limit:1 }).pptx.models.items.map(model=>model.primaryDrawingId),['78']);
  assert.deepEqual(read({ shapeId:'77' }).pptx.models,read({ shapeId:'87' }).pptx.models);
  assert.equal(read({ shapeId:'78' }).pptx.models.items[0].sources.linked.target,sourceLink);
}

for (const sample of [file,dualFile]) test('PPTX-P198 preserves reusable model and raster relationships for '+basename(sample),async()=>{
  const input=readFileSync(join(fixtures,sample)), original=unzipSync(input);
  const session=createPptxDocumentSession(sample,input);
  const dual=sample===dualFile;
  try {
    assert.equal((await session.validateSchema({})).invalidParts,0);
    const preview=session.preview();
    verifyPage(preview.presentation.slides[0],dual);
    verifyAgent(session,1);
    assert.equal(preview.resources[payload].mimeType,'model/gltf-binary');
    const bytes=Buffer.from(session.readPart(payload));
    assert.deepEqual(bytes,Buffer.from(original[payload]));
    assert.deepEqual([...bytes.subarray(0,4)],[103,108,84,70]);
    assert.equal(bytes.readUInt32LE(8),bytes.length);
    const scene=JSON.parse(bytes.toString('utf8',20,20+bytes.readUInt32LE(12)));
    assert.equal(scene.nodes[0].name,'Harbor pier survey prism');
    assert.equal(scene.accessors[0].count,4);
    assert.equal(session.apply({kind:'presentation.duplicateSlide',slideId:preview.presentation.slides[0].id}).changed,true);
    verifyAgent(session,2);
    const saved=session.save(), parts=unzipSync(saved);
    assert.deepEqual(Buffer.from(compilePptxArchive(session.ast(),readOoxmlArchive(input)).bytes),Buffer.from(saved));
    for (const part of [payload,png,'ppt/slides/slide1.xml','ppt/slides/_rels/slide1.xml.rels']) assert.deepEqual(parts[part],original[part],part);
    assert.equal(Object.keys(parts).filter(part=>part.endsWith('.glb')).length,1);
    const reopened=createPptxDocumentSession(sample,saved);
    try {
      assert.equal(reopened.preview().presentation.slides.length,2);
      for (const [index,page] of reopened.preview().presentation.slides.entries()) {
        verifyPage(page,dual);
        verifyAgent(reopened,index+1);
      }
      assert.equal((await reopened.validateSchema({})).invalidParts,0);
    } finally { reopened.close() }
    mkdirSync(output,{recursive:true});
    writeFileSync(join(output,dual ? 'comparison-107-dual-model-sources.pptx' : 'comparison-81-reusable-survey-prism-duplicated.pptx'),saved);
    writeFileSync(join(output,'survey-prism.glb'),bytes);
  } finally { session.close() }
});

test('A missing 3D model link stays unresolved when the fallback picture is cropped',()=>{
  const parts=unzipSync(readFileSync(join(fixtures,file)));
  const slide='ppt/slides/slide1.xml', links='ppt/slides/_rels/slide1.xml.rels';
  const missing='rIdMissingPrism';
  parts[slide]=Buffer.from(Buffer.from(parts[slide]).toString().replace('rIdEmbeddedPrism',missing));
  const session=createPptxDocumentSession(file,Buffer.from(zipSync(parts)));
  try {
    const crop={left:6,right:5,top:2,bottom:1};
    assert.equal(session.apply({kind:'presentation.setImageCrop',slideId:'256',shapeId:'87',crop}).changed,true);
    const saved=session.save(), output=unzipSync(saved);
    assert.equal(Buffer.from(output[slide]).toString().includes(missing),true);
    assert.deepEqual(output[links],parts[links]);
    const reopened=createPptxDocumentSession(file,saved);
    try {
      const view=reopened.preview({view:'pptx-agent-ast',selector:{scope:'model3d',page:1,shapeId:'87'}});
      const model=view.pptx.models.items[0];
      assert.equal(model.sources.embedded.validRelationship,false);
      assert.deepEqual(model.fallback.crop,crop);
    } finally { reopened.close() }
    const rebound=readOoxmlArchive(saved);
    rebound.set(links,Buffer.from(Buffer.from(output[links]).toString().replace('rIdEmbeddedPrism',missing)));
    assert.throws(()=>validatePptxPackageForSave(rebound,undefined,session.ast().source),/保留扩展的关系/u);
  } finally { session.close() }
});
