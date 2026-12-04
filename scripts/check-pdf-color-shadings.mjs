import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { createCanvas,loadImage } from '@napi-rs/canvas';
import { colorFixture,buildColorFixture,assertColorPixels,width,height } from './pdf-color-shading-fixture.mjs';

const input=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const output=resolve(process.argv[3]??'dist/test-results/pdf-color-shadings');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const runtime=join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const module = name=>import(pathToFileURL(join(runtime,name)));
const {readPdfDocumentBuffer}=await module('pdfEngine.js');
const {parsePdfDocumentModel}=await module('document/pdfDocumentModel.js');
const {createPdf2DocumentSession}=await module('editing/pdfDocumentSession.js');
const {createPdfColorContext}=await module('content/pdfStreamContexts.js');
const {resolvePdfPaintingColorSpace}=await module('color/pdfColorspaces.js');
const {evaluatePdfFunctionValue}=await module('functions/pdfFunctions.js');
const {renderPdfPageToCanvas}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/document/dist/canvas/pdfCanvasDevice.js')));
const ref=objectNumber=>({kind:'ref',objectNumber,generationNumber:0});
const pixel=canvas=> (x,y)=>[...canvas.getContext('2d').getImageData(x,y,1,1).data];
async function render(path,label) {
  const snapshot = await readPdfDocumentBuffer(path,readFileSync(path));
  const failures = [];
  for (const page of snapshot.pages) {
    const prefix='pdf-41-' + label + '-p' + page.pageNumber;
    const canvas = createCanvas(width,height);
    await renderPdfPageToCanvas({canvas,page,renderResources:page.renderResources,scale:1,
      browserRuntime:{document:{createElement:()=>createCanvas(1,1)}}});
    writeFileSync(join(output,prefix+'-echo.png'),canvas.toBuffer('image/png'));
    try { assertColorPixels(pixel(canvas),page.pageNumber,'Echo '+prefix); }
    catch(error) { failures.push(error.message); }
    const pathPrefix = join(output,prefix+'-poppler');
    execFileSync('pdftoppm',['-r','72','-png','-f',String(page.pageNumber),'-l',String(page.pageNumber),'-singlefile',path,pathPrefix]);
    const image=await loadImage(pathPrefix+'.png');
    const comparison=createCanvas(width,height);
    comparison.getContext('2d').drawImage(image,0,0);
    try { assertColorPixels(pixel(comparison),page.pageNumber,'Poppler '+prefix,false); }
    catch(error) { failures.push(error.message); }
  }
  assert.deepEqual(failures,[]);
  return snapshot;
}
function checkModel(model,snapshot) {
  const context=createPdfColorContext(model.objects);
  const [page1]=model.getPages();
  const space=name=>resolvePdfPaintingColorSpace(context,page1.resources,name);
  assert.deepEqual(space('Grey'),{kind:'CalGray',whitePoint:[.95047,1,1.08883],blackPoint:[0,0,0],gamma:2});
  assert.deepEqual(space('Cal').gamma,[2,2,2]);
  assert.equal(space('Cal').matrix.length,9);
  assert.deepEqual(space('LabA').range,[-24,24,-30,30]);
  assert.equal(space('Profile').components,3);
  assert.deepEqual(space('Profile').range,[0,1,0,1,0,1]);
  assert.equal(space('Profile').profile.colorSpace,'RGB');
  assert.equal(space('Profile').profile.connectionSpace,'XYZ');
  assert.equal(space('Profile').profile.byteLength,588);
  assert.deepEqual(space('Profile').alternate,{kind:'DeviceRGB'});
  assert.deepEqual(space('Palette').lookup,model.resolve(ref(9)).data);
  assert.equal(space('Palette').highValue,3);
  assert.equal(space('Harbor').colorantName,'HarborGreen');
  assert.deepEqual(space('Harbor').tintTransform,ref(10));
  assert.deepEqual(space('InkMix').colorantNames,['InkGreen','InkRuby']);
  assert.equal(space('InkMix').attributes.entries.Subtype.value,'DeviceN');
  assert.equal(space('DeviceGray').gamma,1);

  const fn=(number,...operands)=>evaluatePdfFunctionValue(context,ref(number),operands);
  const near=(actual,expected)=>assert.ok(actual?.length===expected.length &&
    actual.every((value,index)=>Math.abs(value-expected[index])<.006),JSON.stringify({actual,expected}));
  near(fn(33,-1),[.1,.2,.3]);
  near(fn(33,1.4),[.2,.6,.5]);
  near(fn(34,-2),[.1]);
  near(fn(34,.5),[.25]);
  near(fn(34,2),[.5]);
  near(fn(35,.25),[.25,0,0]);
  near(fn(35,.5),[0,.5,0]);
  near(fn(35,.75),[0,.25,0]);
  near(fn(36,.25),[.0625]);
  near(fn(36,.75),[.25]);
  near(fn(32,-.5,1),[.25,.75,.25]);

  const [painting,shading]=snapshot.pages;
  const op=(page,type)=>page.renderOps.filter(command=>command.type===type);
  assert.deepEqual(op(painting,'setRenderingIntent').map(op=>op.intent),['Perceptual','Saturation']);
  assert.deepEqual(op(painting,'setOverprint'),[
    {type:'setOverprint',stroke:true,fill:false,mode:1},{type:'setOverprint',stroke:false,fill:false,mode:0},
  ]);
  assert.deepEqual(op(painting,'setHalftone')[0].halftone,{kind:'screen',halftoneType:1,frequency:64,angle:15,spotFunction:'Round'});
  assert.equal(op(painting,'setFillTilingPattern')[0].pattern.paintType,2);
  assert.ok(op(painting,'setFillTilingPattern')[0].pattern.baseColor.every((color,index)=>
    Math.abs(color-[.18,.58,.72][index])<.0001));
  const property=(type,key)=>op(painting,type)[0][key];
  assert.equal(property('setTransferFunction','transferFunction').source,'29:0');
  assert.equal(property('setBlackGeneration','blackGeneration').source,'30:0');
  assert.equal(property('setUndercolorRemoval','undercolorRemoval').source,'31:0');
  assert.equal(property('setUndercolorRemoval','undercolorRemoval').samples[0],-.5);
  assert.equal(op(shading,'paintShading').find(item=>item.shading.kind==='radial').shading.coords.length,6);
  const functional=op(shading,'paintShading').find(item=>item.shading.kind==='function').shading;
  assert.deepEqual(functional.domain,[-1,1,-2,2]);
  assert.deepEqual(functional.matrix,[46,0,0,16,65,43]);
  assert.deepEqual(op(shading,'paintShading').filter(item=>item.shading.kind==='mesh').map(item=>item.shading.meshType),
    ['free-form-gouraud-triangle','lattice-gouraud-triangle','coons-patch','tensor-product-patch']);
}

test('calibrated colors, native shadings and source graphics states render and survive native editing',async()=>{
  mkdirSync(output,{recursive:true});
  const path=join(input,colorFixture);
  const bytes=readFileSync(path);
  const model=parsePdfDocumentModel(bytes);
  assert.deepEqual(bytes,buildColorFixture(model.resolve(ref(8)).data));
  const first=await render(path,'before');
  assert.ok(first.pages.flatMap(page=>page.diagnostics).every(item=>item.source!=='pdf-content'));
  checkModel(model,first);
  const session=createPdf2DocumentSession(path,bytes);
  const witness='Color atlas native verified';
  assert.equal(session.apply({kind:'pdf.appendText',pageNumber:1,x:25,y:319,fontSize:7,text:witness}).changed,true);
  const saved=session.serialize();
  assert.deepEqual(Buffer.from(saved.subarray(0,bytes.length)),bytes);
  const edited=join(output,'pdf-41-native-colors-saved.pdf');
  writeFileSync(edited,saved);
  const savedModel=parsePdfDocumentModel(readFileSync(edited));
  for (let i=5;i<=41;i++) assert.deepEqual(savedModel.resolve(ref(i)),model.resolve(ref(i)));
  const second=await render(edited,'reopened');
  assert.ok(second.pages[0].text.includes(witness));
  checkModel(savedModel,second);
});
