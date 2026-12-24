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
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { canvas as surfaceKit } from './support/raster.mjs';
import { installed, packageFile, buildId } from '../document-check.mjs';
import { engine, out as output, sha as digest } from './support/runtime.mjs';
import { archive } from './support/arlington-fixtures.mjs';
import { inspectUi } from './support/inspect-ui.mjs';

const { createCanvas, DOMMatrix, Image, loadImage } = surfaceKit;
const input = archive('arlington-rich-screen-annotations', 'pdf20-companion-richmedia-screen.pdf', 'rich-screen-source.json');
const {create}=await installed('growth.document.pdf/dist/format.js');
const {parsePdfDocumentModel}=await engine('document/pdfDocumentModel');
const {createPdfIncrementalUpdate}=await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const {createPdfPreviewDocumentSource}=await engine('pdfEngine');
const {renderPdfPageToCanvas}=await installed('document/dist/canvas/pdfCanvasDevice.js');
const driver=create({context:async()=>({createCanvas,DOMMatrix,Image})},{existsSync,readFileSync},{spawn:undefined});
const qpdf=process.env.MOKREW_TEST_QPDF ?? packageFile('sand.process/qpdf/bin/qpdf');
const hash = digest;
const manifest=JSON.parse(readFileSync(join(input,'rich-screen-source.json'),'utf8'));
const {refs,attachments,art,bg}=manifest;
const source=join(input,manifest.filename), bytes=readFileSync(source);
const reopened=join(output,'rich-screen-native-reopened.pdf');
const offsets={rich:[20,16],screen:[27,16]};
const refText=ref=>`${ref.objectNumber}:${ref.generationNumber}`;
const annotationId=ref=>'annot:'+refText(ref);
const original=parsePdfDocumentModel(bytes);
const instances=[['rich','RichMedia'],['screen','Screen']];
const browserRuntime={window:{Image,DOMMatrix,DOMException},document:{createElement:()=>createCanvas(1,1)}};
const multiply=ink=>ink.map((v,i)=>Math.round(v*bg[i]/255));
const screen=ink=>ink.map((v,i)=>Math.round(255-(255-v)*(255-bg[i])/255));
mkdirSync(output,{recursive:true});
assert.equal(hash(bytes),manifest.sha256);
assert.equal(original.header.version,manifest.version);
execFileSync(qpdf,['--check',source]);

async function raster(path,bytes,layers) {
  const opened=createPdfPreviewDocumentSource(path,bytes,{layers});
  const preview=await opened.createPreviewSnapshot(()=>'',{pageOffset:0,pageLimit:1});
  const canvas=createCanvas(1,1);
  await renderPdfPageToCanvas({canvas,page:preview.pages[0],renderResources:preview.renderResources,scale:1,browserRuntime});
  return canvas;
}
function pixel(canvas,x,y) {
  return [...canvas.getContext('2d').getImageData(x,canvas.height-y,1,1).data];
}
function compare(canvas,x,y,expected) {
  const actual=pixel(canvas,x,y);
  assert.ok([...expected,255].every((channel,i)=>Math.abs(actual[i]-channel)<=4),JSON.stringify({x,y,actual,expected}));
}

const open=(id,data)=>driver.open({id,name:manifest.filename,bytes:data,history:[],cursor:0,cleanCursor:0});
async function project(id,moved) {
  const snapshot=await driver.project(id,{page:1});
  const cases=[];
  for(const [key,subtype] of instances) {
    const ref=refs[key];
    const annotation=snapshot.annotationIndex.find(row=>row.id===annotationId(ref));
    const shift=moved?offsets[key]:[0,0];
    assert.equal(annotation.subtype,subtype);
    assert.deepEqual(annotation.rect,manifest[key+'Rect'].map((p,i)=>p+shift[i%2]));
    assert.deepEqual(annotation.border,[3,2,11]);
    assert.deepEqual(annotation.borderDash,[4,2]);
    assert.deepEqual(annotation.color,[1,0,1]);
    assert.equal(annotation.opacity,.4);
    assert.equal(annotation.language,'en-GB');
    assert.equal(annotation.modifiedAt,'D:20261203161000Z');
    assert.equal(annotation.optionalContentRef,refText(refs[key+'Layer']));
    const element=snapshot.logicalStructure.elements.find(row=>row.kids?.some(kid=>kid.kind==='object'&&kid.ref===refText(ref)));
    assert.equal(element.type,'Figure');
    assert.equal(snapshot.logicalStructure.parentTree.entries.find(row=>row.key===annotation.structParent).elementRefs[0],element.ref);
    const companion=attachments[key+'Companion'];
    const attached=snapshot.attachments.find(row=>row.filename===companion.file);
    assert.equal(attached.associations[0].ownerRef,refText(ref));
    assert.equal(attached.associations[0].ownerSubtype,subtype);
    assert.equal(hash((await driver.asset(id,attached.resourceId)).bytes),companion.sha256);
    const details=annotation.specialized;
    if(key==='rich') {
      assert.equal(annotation.appearanceState,'Poster');
      const config=details.configurations[0];
      assert.equal(config.type,'Video');
      assert.equal(config.instances[0].type,'Video');
      assert.equal(config.instances[0].asset.fileRef,refText(attachments.richClip.spec));
      assert.equal(details.controls.configuration,refText(refs.configuration));
      assert.deepEqual([details.controls.activation,details.controls.deactivation,details.controls.style],['XA','XD','Windowed']);
    } else {
      assert.equal(details.renditions[0].rendition.kind,'MR');
      assert.equal(details.renditions[0].rendition.controls.volume,60);
    }
    const media=key==='rich'?details.assets[0]:details.renditions[0].rendition.asset;
    const {resourceId}=media.playback;
    const data=await driver.asset(id,resourceId);
    assert.equal(data.mimeType,'video/mp4');
    assert.equal(hash(data.bytes),attachments[key+'Clip'].sha256);
    cases.push({key,annotation,resourceId,base64:data.bytes.toString('base64')});
  }
  return cases;
}

await open('before',bytes);
const casesBefore=await project('before',false);
const before=await raster(source,bytes);
const probes=[[38,99,multiply(art.rich),'rich'],[113,109,multiply(art.richStripe),'rich'],[216,99,screen(art.screen),'screen']];
for (const [x,y,target] of probes) compare(before,x,y,target);
const richHidden=await raster(source,bytes,{visibility:{['ocg:'+refText(refs.richLayer)]:false}});
compare(richHidden,38,99,bg);
compare(richHidden,216,99,screen(art.screen));
const screenHidden=await raster(source,bytes,{visibility:{['ocg:'+refText(refs.screenLayer)]:false}});
compare(screenHidden,38,99,multiply(art.rich));
compare(screenHidden,216,99,bg);

const updatedBytes=patches=>createPdfIncrementalUpdate(original,{objects:patches.map(([key,edit])=>{
  const ref=refs[key], value=original.resolve(ref);
  return {ref,value:{...value,entries:edit({...value.entries})}};
})});
const ignored=updatedBytes(instances.map(([key])=>[key,entries=>{
  for(const item of ['Border','C','ca','CA']) delete entries[item];
  return entries;
}]));
assert.deepEqual((await raster(source,ignored)).toBuffer('image/png'),before.toBuffer('image/png'));
const alternate=updatedBytes([['rich',entries=>({...entries,AS:{kind:'name',value:'Alternate'}})]]);
compare(await raster(source,alternate),38,99,multiply(art.alternate));
const noBlend=updatedBytes(instances.map(([key])=>[key,entries=>({...entries,BM:{kind:'name',value:'Normal'}})]));
const normal=await raster(source,noBlend);
compare(normal,38,99,art.rich);
compare(normal,216,99,art.screen);

for(const [key] of instances) {
  const [x,y]=manifest[key+'Rect'], [dx,dy]=offsets[key];
  driver.apply('before',{operation:'moveAnnotation',pageNumber:1,annotationId:annotationId(refs[key]),x:x+dx,y:y+dy});
}
assert.equal(driver.undo('before'),true);
assert.equal(driver.redo('before'),true);
await project('before',true);
const saved=Buffer.from(await driver.serialize('before',false));
assert.deepEqual(saved.subarray(0,bytes.length),bytes);
writeFileSync(reopened,saved);
execFileSync(qpdf,['--check',reopened]);
const after=parsePdfDocumentModel(saved);
assert.equal(after.header.version,manifest.version);
for (const [key,ref] of Object.entries(refs)) {
  const actual=after.resolve(ref), prior=original.resolve(ref);
  if(key==='rich'||key==='screen') {
    const {Rect: actualRect,...actualEntries}=actual.entries;
    const {Rect: priorRect,...priorEntries}=prior.entries;
    assert.notDeepEqual(actualRect,priorRect);
    assert.deepEqual(actualEntries,priorEntries);
  } else assert.deepEqual(actual,prior);
}
await open('reopened',saved);
const casesAfter=await project('reopened',true);
const afterSurface=await raster(reopened,saved);
for (const [x,y,target,key] of probes) {
  const [dx,dy]=offsets[key];
  compare(afterSurface,x+dx,y+dy,target);
}
compare(afterSurface,38,99,bg);
compare(afterSurface,216,99,bg);
const proof=path=>execFileSync(process.env.MOKREW_TEST_PDFTOPPM ?? 'pdftoppm',['-r','72','-f','2','-l','2','-singlefile','-png',path]);
const png=proof(source);
assert.deepEqual(proof(reopened),png);
const image=await loadImage(png);
const independent=createCanvas(image.width,image.height);
independent.getContext('2d').drawImage(image,0,0);
for (const [x,y,target] of probes) compare(independent,x,y,target);
writeFileSync(join(output,'before-echo.png'),before.toBuffer('image/png'));
writeFileSync(join(output,'reopened-echo.png'),afterSurface.toBuffer('image/png'));
writeFileSync(join(output,'independent-poppler-proof.png'),png);

await driver.release();

const browser=String.raw`
import { showPdfSpecialAnnotations } from './office-pdf-catalog.js';
const docs=proofInputs;
const expect=(ok,message)=>{if(!ok)throw new Error(message);};
const wait=async check=>{for(let i=0;i<175;i++){if(check())return;await new Promise(r=>setTimeout(r,24));}throw new Error('Timed out');};
const pixel=video=>{
  const canvas=document.createElement('canvas');canvas.width=160;canvas.height=88;
  const ctx=canvas.getContext('2d');ctx.drawImage(video,0,0);
  return [...ctx.getImageData(80,44,1,1).data];
};
window.run=async()=>{
  const results=[];
  for(const [revision,assets] of Object.entries(docs)) {
    for(const {key,annotation,resourceId,base64} of assets) {
      let loads=0;
      showPdfSpecialAnnotations({language:'en-GB'},[annotation],async request=>{
        expect(request===resourceId,'Click referenced the wrong native asset');
        loads++;return {mime:'video/mp4',base64};
      });
      const dialog=document.querySelector('dialog[open]');
      expect(loads===0,'Resource loaded before explicit click');
      const button=dialog.querySelector('[data-pdf-media-name]');
      expect(button&&button.dataset.pdfMediaName==='inspection-'+key+'-video.mp4','Wrong movie label');
      button.click();
      await wait(()=>dialog.querySelector('video')?.readyState>=2);
      const video=dialog.querySelector('video');
      video.currentTime=.25;
      await wait(()=>!video.seeking&&video.readyState>=2&&pixel(video)[0]>175);
      const opening=pixel(video);
      expect(opening[0]>175 && opening[1]<90,'Expected the red opening frame: '+key+' '+opening);
      const window=dialog.querySelector('[data-pdf-media-surface]');
      if(key==='rich') expect(window?.clientWidth===320&&window.clientHeight===176,'RichMedia window does not match PDF points');
      else expect(!window && Math.abs(video.volume-.6)<.01,'Screen embedded player or volume differs');
      video.currentTime=1.2;
      await wait(()=>!video.seeking&&video.readyState>=2);
      await video.play();
      await wait(()=>video.currentTime>1.4);
      video.pause();
      const played=pixel(video);
      expect(played[1]>130&&played[0]<95,'Expected green video while playing');
      results.push({revision,key,loads,opening,played,position:video.currentTime,window:window?[window.clientWidth,window.clientHeight]:null});
      dialog.close();
      await wait(()=>!dialog.isConnected);
    }
  }
  return results;
};`;
const observed=await inspectUi(browser,{before:casesBefore,reopened:casesAfter},1080,700);
assert.equal(observed.length,4);
assert.ok(observed.every(item=>item.loads===1));
assert.deepEqual(observed.slice(2).map(row=>[row.key,row.opening,row.played]),observed.slice(0,2).map(row=>[row.key,row.opening,row.played]));
writeFileSync(join(output,'roundtrip.json'),JSON.stringify({
  summary:{treeLock:buildId(),fixtures:1,verified:1},
  results:[{status:'verified',source,sourceSha256:hash(bytes),reopened,reopenedSha256:hash(saved),pages:2,version:manifest.version,
    operation:'native-richmedia-and-screen-annotation-moves-and-media-preservation',renderers:['mokrew canvas','Poppler composite reference','Chromium MP4']}],
  observed,
},null,2)+'\n');
console.log('RichMedia and Screen annotations passed scoped playback, appearance, associated files and native save/reopen.');
