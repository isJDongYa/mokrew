import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

const tree=resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const fixtures=resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output=resolve(process.argv[3] ?? 'dist/test-results/pptx-native-model3d');
const { createPptxDocumentSession }=await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
const file='pptx-81-reusable-survey-prism-model.pptx';
const payload='ppt/media/survey-prism.glb';
const png='ppt/media/survey-prism-preview.png';
const sourceLink='https://assets.example.invalid/survey-prism.glb';
function verifyPage(page) {
  assert.deepEqual(page.elements.map(node=>[node.id,node.type,node.resourceId]),[['87','image',png],['88','image',png]]);
  const [embedded,external]=page.models3d;
  assert.deepEqual([embedded.drawingId,embedded.primaryDrawingId,embedded.relationshipId,embedded.partPath,embedded.resourceId],
    ['87','77','rIdEmbeddedPrism',payload,payload]);
  assert.equal(embedded.contentType,'model/gltf.binary');
  assert.equal(embedded.relationshipType,'http://schemas.microsoft.com/office/2017/06/relationships/model3d');
  assert.deepEqual([embedded.raster.relationshipId,embedded.raster.partPath,embedded.raster.resourceId],['rIdPrismPreview',png,png]);
  assert.equal(embedded.raster.renderer,'Mokrew Test Projection');
  assert.deepEqual([external.drawingId,external.primaryDrawingId,external.targetMode,external.externalTarget],['88','78','External',sourceLink]);
  assert.equal(external.resourceId,undefined);
}

test('PPTX-P198 saves and reopens original and duplicated model frames with the exact reusable GLB and raster relationships',async()=>{
  const input=readFileSync(join(fixtures,file)), original=unzipSync(input);
  const session=createPptxDocumentSession(file,input);
  try {
    assert.equal((await session.validateSchema({})).invalidParts,0);
    const preview=session.preview();
    verifyPage(preview.presentation.slides[0]);
    assert.equal(preview.resources[payload].mimeType,'model/gltf-binary');
    const bytes=Buffer.from(session.readPart(payload));
    assert.deepEqual(bytes,Buffer.from(original[payload]));
    assert.deepEqual([...bytes.subarray(0,4)],[103,108,84,70]);
    assert.equal(bytes.readUInt32LE(8),bytes.length);
    const scene=JSON.parse(bytes.toString('utf8',20,20+bytes.readUInt32LE(12)));
    assert.equal(scene.nodes[0].name,'Harbor pier survey prism');
    assert.equal(scene.accessors[0].count,4);
    assert.equal(session.apply({kind:'presentation.duplicateSlide',slideId:preview.presentation.slides[0].id}).changed,true);
    assert.equal(session.state().legacyFallbackCount,0);
    const saved=session.save(), parts=unzipSync(saved);
    for (const part of [payload,png,'ppt/slides/slide1.xml','ppt/slides/_rels/slide1.xml.rels']) assert.deepEqual(parts[part],original[part],part);
    assert.equal(Object.keys(parts).filter(part=>part.endsWith('.glb')).length,1);
    const reopened=createPptxDocumentSession(file,saved);
    try {
      assert.equal(reopened.preview().presentation.slides.length,2);
      for (const page of reopened.preview().presentation.slides) verifyPage(page);
      assert.equal((await reopened.validateSchema({})).invalidParts,0);
    } finally { reopened.close() }
    mkdirSync(output,{recursive:true});
    writeFileSync(join(output,'comparison-81-reusable-survey-prism-duplicated.pptx'),saved);
    writeFileSync(join(output,'survey-prism.glb'),bytes);
  } finally { session.close() }
});
