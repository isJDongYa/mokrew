import assert from 'node:assert/strict';
import { execFileSync, spawn } from 'node:child_process';
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { createCanvas, DOMMatrix, Image, ImageData, Path2D, loadImage } from '@napi-rs/canvas';

const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-stencil-soft-mask');
const output=resolve(process.argv[3]??'dist/test-results/pdf-stencil-soft-mask');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const pkg=join(tree,'node_modules/@mokrew');
const load=(name,path)=>import(pathToFileURL(join(pkg,name,'dist',path)).href);
const {create:pdfFormat}=await load('growth.document.pdf','format.js');
const {parsePdfDocumentModel}=await load('growth.document.pdf','engine/pdfRuntime/document/pdfDocumentModel.js');
const {renderPdfPageToCanvas}=await load('document','canvas/pdfCanvasDevice.js');
const format=pdfFormat({context:async()=>({createCanvas,DOMMatrix,Image})},{existsSync,readFileSync},{spawn});
const wasm=process.env.MOKREW_GS_WASM? (await import(pathToFileURL(resolve(process.env.MOKREW_GS_WASM)).href)).default : undefined;
const browserRuntime={window:{Image,DOMException,DOMMatrix},document:{createElement:()=>createCanvas(1,1)}};
Object.assign(globalThis,{DOMMatrix,ImageData,Path2D});
const open=(id,bytes)=>format.open({id,name:id+'.pdf',bytes,history:[],cursor:0,cleanCursor:0});
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const source=join(fixtures,'pdf20-stencil-soft-mask.pdf');
const reopened=join(output,'pdf20-stencil-soft-mask-reopened.pdf');
const original=readFileSync(source);
const softPositions=[[30,33],[30,78],[63,33],[110,33],[110,78],[145,33]];
const groupPositions=[[193,33],[193,78],[224,78]];
const decodedExpected=[
  [215,168,155],[201,106,81],[230,230,230],
  [130,178,210],[32,128,191],[230,230,230],
  [230,230,230],[32,128,191],[230,230,230],
];
mkdirSync(output,{recursive:true});

function pixels(canvas,positions=[...softPositions,...groupPositions]) {
  const context=canvas.getContext('2d');
  return positions.map(([x,y])=>{
    const rgba=[...context.getImageData(x,y,1,1).data];
    assert.equal(rgba[3],255);
    return rgba.slice(0,3);
  });
}
function near(found,expected,context) {
  assert.equal(found.length,expected.length);
  for (const [index,pixel] of found.entries()) {
    assert.ok(pixel.every((sample,channel)=>Math.abs(sample-expected[index][channel])<=2),
      context+' pixel '+index+' got '+pixel+' expected '+expected[index]);
  }
}
async function pngPixels(bytes,positions) {
  const image=await loadImage(bytes);
  const canvas=createCanvas(image.width,image.height);
  canvas.getContext('2d').drawImage(image,0,0);
  return pixels(canvas,positions);
}
async function ghostscript(file,page,pngPath) {
  const options=['-q','-dSAFER','-dNOPAUSE','-dBATCH','-sDEVICE=png16m','-r72','-dFirstPage='+page,'-dLastPage='+page];
  if (wasm) {
    const engine=await wasm({printErr:line=>console.error(line)});
    engine.FS.writeFile('/source.pdf',readFileSync(file));
    assert.equal(engine.callMain([...options,'-sOutputFile=/out.png','/source.pdf']),0);
    writeFileSync(pngPath,engine.FS.readFile('/out.png'));
  } else {
    execFileSync(process.env.MOKREW_GS??'gs',[...options,'-sOutputFile='+pngPath,file],{stdio:['ignore','pipe','pipe']});
  }
  return pngPixels(readFileSync(pngPath),softPositions);
}
async function poppler(file,page) {
  const png=execFileSync('pdftoppm',['-r','72','-singlefile','-f',String(page),'-l',String(page),'-png',file],{stdio:['ignore','pipe','pipe']});
  return pngPixels(png,groupPositions);
}
async function draw(id,page,print=false) {
  const snapshot=await format.project(id,{page,print});
  const paper=snapshot.pages[0];
  assert.deepEqual([paper.width,paper.height],[263,112]);
  const canvas=createCanvas(paper.width,paper.height);
  await renderPdfPageToCanvas({canvas,page:paper,renderResources:snapshot.renderResources,scale:1,browserRuntime});
  return {colors:pixels(canvas),png:canvas.toBuffer('image/png')};
}
await open('initial',original);
const initial=await draw('initial',1);
const print=await draw('initial',1,true);
assert.deepEqual(print.colors,initial.colors);
near(initial.colors,decodedExpected,'Echo initial');
near(await ghostscript(source,1,join(output,'ghostscript-initial.png')),initial.colors.slice(0,6),'Ghostscript stencil');
near(await poppler(source,1),initial.colors.slice(6),'Poppler active graphics mask mismatches');

format.apply('initial',{kind:'pdf.movePage',pageNumber:1,position:2});
assert.deepEqual((await draw('initial',2)).colors,initial.colors);
assert.equal(format.undo('initial'),true);
assert.deepEqual((await draw('initial',1)).colors,initial.colors);
assert.equal(format.redo('initial'),true);
const saved=Buffer.from(await format.serialize('initial',false));
assert.deepEqual(saved.subarray(0,original.length),original);
writeFileSync(reopened,saved);
const model=parsePdfDocumentModel(saved);
assert.equal(model.header.version,'2.0');
assert.deepEqual(model.getPages().map(({pageRef})=>pageRef.objectNumber),[11,3]);
const resources=model.resolve(model.getPages()[1].resources.entries.XObject);
const stencil=model.resolve(resources.entries.Stencil);
assert.equal(stencil.dict.entries.SMask.objectNumber,6);
assert.equal(stencil.dict.entries.ImageMask,true);
assert.equal(stencil.dict.entries.BitsPerComponent,1);
assert.equal(model.resolve(stencil.dict.entries.SMask).dict.entries.Width,16);
const originalModel=parsePdfDocumentModel(original);
assert.deepEqual(stencil.data,originalModel.resolve(resources.entries.Stencil).data);
assert.deepEqual(model.resolve(stencil.dict.entries.SMask).data,originalModel.resolve(stencil.dict.entries.SMask).data);

await open('reopened',saved);
const final=await draw('reopened',2);
assert.deepEqual(final.colors,initial.colors);
assert.deepEqual((await draw('reopened',2,true)).colors,initial.colors);
near(await ghostscript(reopened,2,join(output,'ghostscript-reopened.png')),final.colors.slice(0,6),'Ghostscript reopened');
near(await poppler(reopened,2),final.colors.slice(6),'Poppler reopened graphics mask');
writeFileSync(join(output,'echo-initial.png'),initial.png);
writeFileSync(join(output,'echo-reopened.png'),final.png);
const report={status:'verified',source,sourceSha256:sha(original),reopened,reopenedSha256:sha(saved),version:'2.0',pages:2,
  renderers:['mokrew stencil and graphics mask','Ghostscript stencil soft mask and constant opacity','Poppler graphics-state soft mask control'],
  edit:'native page-tree move and lossless preservation of independently referenced stencil and soft-mask streams',
  observed:final.colors};
writeFileSync(join(output,'roundtrip.json'),JSON.stringify({summary:{treeLock:sha(readFileSync(join(tree,'tree-lock.json'))),
  files:1,verified:1},results:[report]},null,2)+'\n');
console.log('Stencil SMask verified at actual Ghostscript pixels, with the following graphics-state mask restored through native save/reopen.');
