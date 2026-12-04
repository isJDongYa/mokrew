import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { mkdirSync,readFileSync,writeFileSync } from 'node:fs';
import { join,resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { createCanvas,loadImage } from '@napi-rs/canvas';
import { transparencyFixture,buildTransparencyFixture,assertTransparencyPixels,width,height } from './pdf-transparency-fixture.mjs';

const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const output=resolve(process.argv[3]??'dist/test-results/pdf-transparency');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const runtime=join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const module = name=>import(pathToFileURL(join(runtime,name)));
const { readPdfDocumentBuffer } = await module('pdfEngine.js');
const { parsePdfDocumentModel } = await module('document/pdfDocumentModel.js');
const { createPdf2DocumentSession } = await module('editing/pdfDocumentSession.js');
const { renderPdfPageToCanvas } = await import(pathToFileURL(join(tree,'node_modules/@mokrew/document/dist/canvas/pdfCanvasDevice.js')));
const ref = objectNumber=>({kind:'ref',objectNumber,generationNumber:0});
const pixels = canvas => (x,y)=>[...canvas.getContext('2d').getImageData(x,y,1,1).data];

async function render(path,phase) {
  const snap = await readPdfDocumentBuffer(path,readFileSync(path));
  const page=snap.pages[0];
  const canvas=createCanvas(width,height);
  await renderPdfPageToCanvas({canvas,page,renderResources:page.renderResources,scale:1,
    browserRuntime:{document:{createElement:()=>createCanvas(1,1)}}});
  writeFileSync(join(output,'pdf-56-'+phase+'-echo.png'),canvas.toBuffer('image/png'));
  assertTransparencyPixels(pixels(canvas),'mokrew transparency '+phase);
  const comparison=join(output,'pdf-56-'+phase+'-poppler');
  execFileSync('pdftoppm',['-r','72','-png','-f','1','-l','1','-singlefile',path,comparison]);
  const png=await loadImage(comparison+'.png');
  const reference=createCanvas(width,height);
  reference.getContext('2d').drawImage(png,0,0);
  assertTransparencyPixels(pixels(reference),'Poppler transparency '+phase,false);
  return snap;
}
function inspect(snap){
  const op=type=>snap.pages[0].renderOps.filter(command=>command.type===type);
  assert.equal(op('setGraphicsBlendMode')[0].mode,'Multiply');
  assert.deepEqual(op('beginTransparencyGroup').map(({group})=>[group.isolated,group.knockout]),[
    [true,false],[false,false],[true,true],[true,true],[false,true],[true,false],
  ]);
  assert.deepEqual(op('setAlphaSource').map(command=>command.enabled),[false,true,false,false,false,false]);
  const masks=op('setSoftMask').filter(command=>command.softMask).map(command=>command.softMask);
  assert.deepEqual(masks.map(mask=>[mask.subtype,mask.group.ref]),[
    ['Alpha','20:0'],['Luminosity','21:0'],['Alpha','20:0'],['Alpha','20:0'],
  ]);
  assert.deepEqual(masks[1].backdropColor,[.25,.25,.25]);
  assert.equal(masks[2].transferFunction.kind,'lookup');
  assert.equal(masks[2].transferFunction.samples[0],1);
  assert.equal(masks[2].transferFunction.samples.at(-1),0);
  assert.equal(snap.pages[1].renderOps.some(command=>command.type==='setGraphicsBlendMode'),false);
}
test('native blend, isolated/knockout, soft mask source and AIS preserve compositing after a native save and reopen',async()=>{
  mkdirSync(output,{recursive:true});
  const path=join(fixtures,transparencyFixture);
  const bytes=readFileSync(path);
  assert.deepEqual(bytes,buildTransparencyFixture());
  const model=parsePdfDocumentModel(bytes);
  const opened=await render(path,'before');
  inspect(opened);
  const session=createPdf2DocumentSession(path,bytes);
  const witness='Native transparency verified';
  assert.equal(session.apply({kind:'pdf.appendText',pageNumber:1,x:24,y:357,fontSize:6,text:witness}).changed,true);
  const saved=session.serialize();
  assert.deepEqual(Buffer.from(saved.subarray(0,bytes.length)),bytes);
  const copy=join(output,'pdf-56-native-transparency-reopened.pdf');
  writeFileSync(copy,saved);
  const reopenedModel=parsePdfDocumentModel(readFileSync(copy));
  for(let id=5;id<=26;id++) assert.deepEqual(reopenedModel.resolve(ref(id)),model.resolve(ref(id)));
  const reopened=await render(copy,'reopened');
  assert.ok(reopened.pages[0].text.includes(witness));
  inspect(reopened);
});
