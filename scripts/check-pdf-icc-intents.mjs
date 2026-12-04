import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { mkdirSync,readFileSync,writeFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { resolve,join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { createCanvas,Image,loadImage } from '@napi-rs/canvas';
import { iccFixture,buildIccFixture,assertIccPixels,width,height } from './pdf-icc-intent-fixture.mjs';

const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const output=resolve(process.argv[3]??'dist/test-results/pdf-icc-intents');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const runtime=join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const module=name=>import(pathToFileURL(join(runtime,name)));
const { createPdfPreviewDocumentSource }=await module('pdfEngine.js');
const { parsePdfDocumentModel }=await module('document/pdfDocumentModel.js');
const { createPdf2DocumentSession }=await module('editing/pdfDocumentSession.js');
const { renderPdfPageToCanvas }=await import(pathToFileURL(join(tree,'node_modules/@mokrew/document/dist/canvas/pdfCanvasDevice.js')));
const facilities={'mokrew.trait.environment.filesystem':{readFileSync},'mokrew.trait.environment.module':{createRequire}};
const environmentBonds={requireById:key=>facilities[key]};
const ref=objectNumber=>({kind:'ref',objectNumber,generationNumber:0});
const pixels=canvas=>(x,y)=>[...canvas.getContext('2d').getImageData(x,y,1,1).data];

async function render(path,phase){
  const source=createPdfPreviewDocumentSource(path,readFileSync(path),{environmentBonds});
  const snapshot=await source.createPreviewSnapshot((_,id)=>id);
  const page=snapshot.pages[0];
  for(const image of page.images){
    const {buffer,mimeType}=await source.readImageResourceBuffer(image.resourceId);
    image.imageUrl='data:'+mimeType+';base64,'+buffer.toString('base64');
  }
  const canvas=createCanvas(width,height);
  await renderPdfPageToCanvas({canvas,page,renderResources:snapshot.renderResources,scale:1,
    browserRuntime:{document:{createElement:()=>createCanvas(1,1)},window:{Image}}});
  writeFileSync(join(output,'pdf-58-'+phase+'-echo.png'),canvas.toBuffer('image/png'));
  assertIccPixels(pixels(canvas),'mokrew '+phase);
  const comparison=join(output,'pdf-58-'+phase+'-poppler');
  execFileSync('pdftoppm',['-r','72','-png','-singlefile',path,comparison]);
  const png=await loadImage(comparison+'.png');
  const reference=createCanvas(width,height);
  reference.getContext('2d').drawImage(png,0,0);
  assertIccPixels(pixels(reference),'Poppler '+phase,8,true);
  assert.ok(page.renderOps.some(command=>command.type==='setRenderingIntent' && command.intent==='Saturation'));
  assert.ok(page.renderOps.some(command=>command.type==='setRenderingIntent' && command.intent==='AbsoluteColorimetric'));
  assert.equal(page.images.find(image=>image.name==='Patch').renderingIntent,'Saturation');
  return source;
}
test('real matrix and CLUT ICC profiles, cached brushes, images, and shadings honor intent and survive native save/reopen',async()=>{
  mkdirSync(output,{recursive:true});
  const path=join(fixtures,iccFixture);
  const bytes=readFileSync(path);
  const original=parsePdfDocumentModel(bytes);
  const profileInputs={intents:original.resolve(ref(6)).data,matrix:original.resolve(ref(7)).data};
  assert.deepEqual(bytes,buildIccFixture(profileInputs));
  await render(path,'before');
  const update=createPdf2DocumentSession(path,bytes);
  const text='ICC colors verified';
  assert.equal(update.apply({kind:'pdf.appendText',pageNumber:1,x:20,y:296,fontSize:7,text}).changed,true);
  const saved=update.serialize();
  assert.deepEqual(Buffer.from(saved.subarray(0,bytes.length)),bytes);
  const copy=join(output,'pdf-58-native-icc-intents-reopened.pdf');
  writeFileSync(copy,saved);
  const parsed=parsePdfDocumentModel(saved);
  for(let number=4;number<=10;number++) assert.deepEqual(parsed.resolve(ref(number)),original.resolve(ref(number)));
  const reopened=await render(copy,'reopened');
  assert.ok(reopened.readTextPages(text).length);
});
