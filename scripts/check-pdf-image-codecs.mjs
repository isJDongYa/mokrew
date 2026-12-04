import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { mkdirSync,readFileSync,writeFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { join,resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { createCanvas,Image,loadImage } from '@napi-rs/canvas';
import { imageFixture,buildImageFixture,assertImagePixels,width,height } from './pdf-image-codec-fixture.mjs';

const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const output=resolve(process.argv[3]??'dist/test-results/pdf-native-image-codecs');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const runtime=join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const module = name=>import(pathToFileURL(join(runtime,name)));
const { createPdfPreviewDocumentSource } = await module('pdfEngine.js');
const { parsePdfDocumentModel } = await module('document/pdfDocumentModel.js');
const { createPdf2DocumentSession } = await module('editing/pdfDocumentSession.js');
const { renderPdfPageToCanvas } = await import(pathToFileURL(join(tree,'node_modules/@mokrew/document/dist/canvas/pdfCanvasDevice.js')));
const environmentCapabilities = {
  'mokrew.trait.environment.filesystem':{readFileSync},
  'mokrew.trait.environment.module':{createRequire},
};
const environmentBonds = { requireById: name=>environmentCapabilities[name] };
const ref = objectNumber=>({kind:'ref',objectNumber,generationNumber:0});
const pixels = canvas => (x,y)=>[...canvas.getContext('2d').getImageData(x,y,1,1).data];
async function render(path,phase) {
  const source = createPdfPreviewDocumentSource(path,readFileSync(path),{environmentBonds});
  const snap = await source.createPreviewSnapshot((_file,id)=>id);
  const [page] = snap.pages;
  for (const image of page.images) {
    const resource = await source.readImageResourceBuffer(image.resourceId);
    assert.equal(resource.mimeType,'image/png');
    image.imageUrl='data:image/png;base64,'+resource.buffer.toString('base64');
  }
  const canvas=createCanvas(width,height);
  await renderPdfPageToCanvas({canvas,page,renderResources:snap.renderResources,scale:1,
    browserRuntime:{document:{createElement:()=>createCanvas(1,1)},window:{Image}}});
  writeFileSync(join(output,'pdf-42-'+phase+'-echo.png'),canvas.toBuffer('image/png'));
  assertImagePixels(pixels(canvas),'mokrew image filters and stencils '+phase);

  const comparison = join(output,'pdf-42-'+phase+'-poppler');
  execFileSync('pdftoppm',['-r','72','-png','-singlefile',path,comparison]);
  const png=await loadImage(comparison+'.png');
  const reference=createCanvas(width,height);
  reference.getContext('2d').drawImage(png,0,0);
  assertImagePixels(pixels(reference),'Poppler image filters and stencils '+phase);
  return { page,source };
}
function inspect(page){
  const images=new Map(page.images.map(image=>[image.name,image]));
  assert.deepEqual([images.get('Decode').intrinsicWidth,images.get('Decode').intrinsicHeight,images.get('Decode').bitsPerComponent],[4,2,8]);
  assert.deepEqual(images.get('Decode').decode,[1,0]);
  assert.equal(images.get('Decode').renderingIntent,'AbsoluteColorimetric');
  assert.equal(images.get('Decode').interpolate,false);
  assert.equal(images.get('Jpeg2000').interpolate,true);
  assert.equal(images.get('Jpeg2000').bitsPerComponent,8);
  assert.equal(images.get('Jpeg2000').colorSpace,'DeviceRGB');
  assert.deepEqual(images.get('Key').mask,{kind:'color-key',ranges:[255,255,0,0,0,0]});
  assert.deepEqual(images.get('Explicit').mask.decode,[1,0]);
  assert.equal(images.get('Explicit').mask.ref,'19:0');
  assert.equal(images.get('Soft').softMask.ref,'17:0');
  assert.deepEqual(images.get('Jpeg').filters,['DCTDecode']);
  assert.deepEqual(images.get('Jpeg2000').filters,['ASCIIHexDecode','JPXDecode']);
  assert.deepEqual(images.get('Fax').filters,['CCITTFaxDecode']);
  assert.deepEqual(images.get('BiLevel').filters,['JBIG2Decode']);
  assert.equal(images.get('BiLevel').jbig2Globals.ref,'10:0');
  assert.ok(images.get('BiLevel').jbig2Globals.byteLength>280);
  assert.deepEqual(page.renderOps.filter(command=>command.type==='drawImageMask')
    .map(command=>[command.width,command.height,command.opaqueBit]),[[5,3,0],[5,3,1]]);
  return images;
}
test('standalone and inline stencils, real scans and shared JBIG2 globals render after native image placement editing',async()=>{
  mkdirSync(output,{recursive:true});
  const path=join(fixtures,imageFixture);
  const bytes=readFileSync(path);
  const model=parsePdfDocumentModel(bytes);
  const codecs=Object.fromEntries(Object.entries({jpeg:6,jpxWrapped:7,fax:8,jbig2:9,globalsDeflated:10})
    .map(([key,id])=>[key,model.resolve(ref(id)).data]));
  assert.deepEqual(bytes,buildImageFixture(codecs));
  const opened=await render(path,'before');
  const images=inspect(opened.page);
  assert.deepEqual((await opened.source.readOriginalImageResourceBuffer(images.get('Jpeg').resourceId)).buffer,codecs.jpeg);
  assert.deepEqual((await opened.source.readOriginalImageResourceBuffer(images.get('Jpeg2000').resourceId)).buffer,Buffer.from(codecs.jpxWrapped.toString().slice(0,-1),'hex'));
  const obj=images.get('Jpeg');
  const session=createPdf2DocumentSession(path,bytes);
  const placement={...obj.editablePlacement,x:obj.editablePlacement.x+2,width:obj.editablePlacement.width-2};
  assert.equal(session.apply({kind:'pdf.setImagePlacement',pageNumber:1,imageName:obj.name,target:obj.editTarget,...placement}).changed,true);
  const saved=session.serialize();
  assert.deepEqual(Buffer.from(saved.subarray(0,bytes.length)),bytes);
  const copy=join(output,'pdf-42-native-image-placement-reopened.pdf');
  writeFileSync(copy,saved);
  const reopenedModel=parsePdfDocumentModel(readFileSync(copy));
  for(let id=5;id<=21;id++) assert.deepEqual(reopenedModel.resolve(ref(id)),model.resolve(ref(id)));
  const reopened=await render(copy,'reopened');
  assert.deepEqual(inspect(reopened.page).get('Jpeg').editablePlacement,placement);
});
