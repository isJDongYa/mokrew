import assert from 'node:assert/strict';
import { execFileSync, spawn } from 'node:child_process';
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { createCanvas, DOMMatrix, Image, loadImage } from '@napi-rs/canvas';
import UTIF from 'utif';

const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-process-screen-state');
const output=resolve(process.argv[3]??'dist/test-results/pdf-process-screen-state');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const root=join(tree,'node_modules/@mokrew/growth.document.pdf/dist');
const load=path=>import(pathToFileURL(join(root,path)).href);
const {create:pdfFormat}=await load('format.js');
const {parsePdfDocumentModel}=await load('engine/pdfRuntime/document/pdfDocumentModel.js');
const wasm=process.env.MOKREW_GS_WASM ? (await import(pathToFileURL(resolve(process.env.MOKREW_GS_WASM)).href)).default : undefined;
const driver=pdfFormat({context:async()=>({createCanvas,DOMMatrix,Image})},{existsSync,readFileSync},{spawn});
const channelOrder=['Cyan','Magenta','Yellow','Black'];
const left=[105,80,370,320];
const right=[570,80,870,320];
const sha=value=>createHash('sha256').update(value).digest('hex');
const open=(id,bytes)=>driver.open({id,name:id+'.pdf',bytes,history:[],cursor:0,cleanCursor:0});
const paint=(id,page,colorant)=>driver.project(id,{view:'process-screen-proof',page,colorant});
const record=[];
mkdirSync(output,{recursive:true});

function state(bytes,number,name) {
  const model=parsePdfDocumentModel(bytes);
  const target=model.getPages()[number-1];
  const states=model.resolve(target.resources.entries.ExtGState);
  return {model,state:model.resolve(states.entries[name])};
}

function pixelsIn(raster,[left,top,right,bottom],dx=0,dy=0) {
  const values=new Uint8Array((right-left)*(bottom-top));
  for(let y=top;y<bottom;y++) for(let x=left;x<right;x++) {
    const pixel=raster.pixels[((y+dy)*raster.width+x+dx)*4];
    assert.ok(pixel===0||pixel===255);
    values[(y-top)*(right-left)+x-left]=pixel;
  }
  return values;
}

async function png(result) {
  const picture=await loadImage(Buffer.from(result.image,'base64'));
  const canvas=createCanvas(picture.width,picture.height);
  const context=canvas.getContext('2d');
  context.drawImage(picture,0,0);
  return {width:picture.width,pixels:context.getImageData(0,0,picture.width,picture.height).data};
}

function tif(bytes) {
  const data=new Uint8Array(bytes).buffer;
  const page=UTIF.decode(data)[0];
  UTIF.decodeImage(data,page);
  return {width:page.width,pixels:UTIF.toRGBA8(page)};
}

async function ghost(source,prefix) {
  const args=['-q','-dSAFER','-dNOPAUSE','-dBATCH','-dUseFastColor=true','-sDEVICE=tiffsep1','-sCompression=none','-r288'];
  const read=(base,number,channel)=>base+'-'+number+'('+channel+').tif';
  if (wasm) {
    const mod=await wasm({print:()=>{},printErr:msg=>console.error(msg)});
    mod.FS.writeFile('/source.pdf',readFileSync(source));
    assert.equal(mod.callMain([...args,'-sOutputFile=/out-%d.tif','/source.pdf']),0);
    return (number,channel)=>tif(mod.FS.readFile(read('/out',number,channel)));
  }
  const base=join(output,prefix);
  execFileSync(process.env.MOKREW_GS??'gs',[...args,'-sOutputFile='+base+'-%d.tif',source],{stdio:['ignore','pipe','pipe']});
  return (number,channel)=>tif(readFileSync(read(base,number,channel)));
}

function saveProof(source,original,reopened,saved,version,pages,renderers,edit) {
  assert.deepEqual(saved.subarray(0,original.length),original);
  assert.deepEqual(readFileSync(source),original);
  record.push({status:'verified',source,sourceSha256:sha(original),reopened,reopenedSha256:sha(saved),version,pages,renderers,edit});
}

const phase=join(fixtures,'pdf20-halftone-origin-frozen-ctm.pdf');
const phaseBefore=readFileSync(phase);
await open('phase',phaseBefore);
const shifted=await png(await paint('phase',1,'Cyan'));
const zero=await png(await paint('phase',2,'Cyan'));
assert.notDeepEqual(pixelsIn(shifted,left),pixelsIn(zero,left));
assert.deepEqual(pixelsIn(shifted,left),pixelsIn(zero,left,-7,3));
assert.deepEqual(pixelsIn(shifted,right),pixelsIn(zero,right));
const origin={kind:'pdf.setProcessScreenOrigin',pageNumber:1,resource:'Phase',origin:[-1,0]};
driver.apply('phase',origin);
assert.equal((await paint('phase',1,'Cyan')).image,(await paint('phase',2,'Cyan')).image);
assert.equal(driver.undo('phase'),true);
assert.deepEqual((await png(await paint('phase',1,'Cyan'))).pixels,shifted.pixels);
assert.equal(driver.redo('phase'),true);
const phaseSaved=Buffer.from(await driver.serialize('phase',false));
const phaseOutput=join(output,'halftone-origin-reopened.pdf');
writeFileSync(phaseOutput,phaseSaved);
assert.deepEqual(state(phaseSaved,1,'Phase').state.entries.HTO,[-1,0]);
assert.deepEqual(state(phaseSaved,3,'Phase').state.entries.HTO,[.75,.75]);
await open('phaseSaved',phaseSaved);
assert.deepEqual((await png(await paint('phaseSaved',1,'Cyan'))).pixels,zero.pixels);
assert.deepEqual((await png(await paint('phaseSaved',3,'Cyan'))).pixels,shifted.pixels);
saveProof(phase,phaseBefore,phaseOutput,phaseSaved,'2.0',3,['mokrew','independent device-coordinate raster comparison'],
  'page-local HTO edit preserves CTM-at-selection phase and q/Q');
writeFileSync(join(output,'halftone-origin-before.png'),Buffer.from((await paint('phaseSaved',3,'Cyan')).image,'base64'));
writeFileSync(join(output,'halftone-origin-after.png'),Buffer.from((await paint('phaseSaved',1,'Cyan')).image,'base64'));

const curves=join(fixtures,'pdf12-black-generation-undercolor-removal.pdf');
const curvesBefore=readFileSync(curves);
await open('curves',curvesBefore);
assert.throws(()=>driver.apply('curves',{...origin,resource:'Plate'}),/超出了/u);
for (const channel of channelOrder) {
  assert.equal((await paint('curves',1,channel)).image,(await paint('curves',2,channel)).image);
}
const reference=await ghost(curves,'curve-original');
for (const channel of channelOrder) {
  assert.deepEqual(reference(1,channel).pixels,reference(2,channel).pixels);
}
const oldCyan=pixelsIn(await png(await paint('curves',1,'Cyan')),left);
const oldBlack=pixelsIn(await png(await paint('curves',1,'Black')),left);
assert.ok(oldCyan.includes(0) && oldCyan.includes(255) && oldBlack.includes(0) && oldBlack.includes(255));
const change={kind:'pdf.setLegacyProcessCurve',pageNumber:1,resource:'Plate'};
driver.apply('curves',{...change,curve:'blackGeneration',endpoints:[0,0]});
driver.apply('curves',{...change,curve:'undercolorRemoval',endpoints:[-1,-1]});
assert.ok(pixelsIn(await png(await paint('curves',1,'Cyan')),left).every(value=>value===0));
assert.equal(driver.undo('curves'),true);
// Ghostscript clamps negative UCR for this device. Use a positive replacement
// for the cross-renderer comparison and keep the negative case as an Echo assertion.
driver.apply('curves',{...change,curve:'undercolorRemoval',endpoints:[1,1]});
const curvesSaved=Buffer.from(await driver.serialize('curves',false));
const curvesOutput=join(output,'black-generation-undercolor-removal-reopened.pdf');
writeFileSync(curvesOutput,curvesSaved);
const {model,state:newState}=state(curvesSaved,1,'Plate');
assert.equal(model.header.version,'1.2');
assert.equal(model.resolve(newState.entries.BG).dict.entries.FunctionType,0);
assert.equal(model.resolve(newState.entries.UCR).dict.entries.FunctionType,0);
assert.deepEqual(model.resolve(newState.entries.BG).data,Buffer.alloc(4));
assert.deepEqual(model.resolve(newState.entries.UCR).data,Buffer.alloc(4,255));
assert.equal(state(curvesSaved,2,'Plate').state.entries.UCR.objectNumber,10);
await open('curvesSaved',curvesSaved);
const proofAfter=await ghost(curvesOutput,'curve-reopened');
for(const kind of ['Cyan','Black']) {
  assert.ok(pixelsIn(await png(await paint('curvesSaved',1,kind)),left).every(value=>value===255));
  assert.ok(pixelsIn(proofAfter(1,kind),left).every(value=>value===255));
  assert.deepEqual(proofAfter(2,kind).pixels,reference(2,kind).pixels);
}
saveProof(curves,curvesBefore,curvesOutput,curvesSaved,'1.2',2,['mokrew','Ghostscript tiffsep1 with classic device conversion'],
  'page-local BG and UCR sampled-function edits match the DeviceCMYK control and expected empty plates');
writeFileSync(join(output,'roundtrip.json'),JSON.stringify({summary:{treeLock:sha(readFileSync(join(tree,'tree-lock.json'))),
  files:record.length,verified:record.length},results:record},null,2)+'\n');
console.log('HTO phase shifts 7 × -3 pixels exactly, and BG/UCR agree with independent Ghostscript plates after native reopen.');
