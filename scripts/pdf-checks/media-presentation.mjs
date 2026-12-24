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
import {inspectUi} from './support/inspect-ui.mjs';
import {engine, fixtures as samples, out as output, sample, sha} from './support/runtime.mjs';
import {canvas} from './support/raster.mjs';
import {installed} from '../document-check.mjs';
import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';

import {readFileSync, writeFileSync} from 'node:fs';

import {join, resolve} from 'node:path';

const { createCanvas,DOMMatrix,Image } = canvas;

const fixtures=join(samples,'arlington-media-playback');
const {parsePdfDocumentModel}=await engine('document/pdfDocumentModel');
const {createPdfPreviewDocumentSource}=await engine('pdfEngine');
const {createPdf2DocumentSession}=await engine('editing/pdfDocumentSession');
const {createPdfIncrementalUpdate}=await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const {snapshotPdfSpecialAnnotation,readPdfEmbeddedMediaResource}=await engine('document/pdfSpecialAnnotationStructure');
const {renderPdfPageToCanvas}=await installed('document/dist/canvas/pdfCanvasDevice.js');
const manifest=JSON.parse(readFileSync(join(fixtures,'media-source.json'),'utf8'));
const file=join(fixtures,manifest.pdfName);
const bytes=sample('arlington-media-playback/'+manifest.pdfName);
assert.equal(sha(bytes),manifest.sha256);

function inspect(pdf,expectedDuration=1.375) {
  const model=parsePdfDocumentModel(pdf);
  const page=model.getPages()[0];
  const [screen,rich]=model.resolve(page.dict.entries.Annots);
  const screenDetails=snapshotPdfSpecialAnnotation(model,screen,'Screen',page);
  const richDetails=snapshotPdfSpecialAnnotation(model,rich,'RichMedia',page);
  const [legacy,active]=screenDetails.renditions[0].rendition.options;
  assert.equal(legacy.playerLists[0].required[0].id,'vnd.adobe.swname:ADBE_Acrobat');
  assert.deepEqual(legacy.playerLists[0].required[0].upper,[12,0]);
  assert.equal(active.playerLists[0].excluded[0].id,'vnd.adobe.swname:RNWK_RealPlayer');
  assert.equal(active.baseURL,'https://example.org/harbour-signals/');
  assert.deepEqual(active.range,{start:1,end:3});
  assert.deepEqual(active.controls.duration,{mode:'T',seconds:expectedDuration});
  assert.equal(active.controls.volume,50);
  assert.equal(active.presentation.mode,0);
  assert.equal(active.presentation.floating.position,8);
  assert.deepEqual(active.presentation.floating.dimensions,[350,235]);
  assert.equal(richDetails.controls.style,'Windowed');
  assert.deepEqual(richDetails.controls.window.width,{default:240,min:96,max:480});
  assert.equal(richDetails.controls.window.position.horizontal,'Center');
  const resourceId=active.asset.playback.resourceId;
  const media=readPdfEmbeddedMediaResource(model,resourceId);
  assert.equal(sha(media.bytes),manifest.assetSha256);
  return {asset:{resourceId,mime:media.mimeType,base64:media.bytes.toString('base64')},expectedDuration,
    screen:{subtype:'Screen',pageNumber:1,specialized:screenDetails},
    rich:{subtype:'RichMedia',pageNumber:1,specialized:richDetails}};
}

const before=inspect(bytes);
const native=createPdf2DocumentSession(file,bytes);
assert.equal(native.apply({kind:'pdf.setMetadata',values:{Title:'Reviewed harbour playback'}}).changed,true);
const reopenedBytes=Buffer.from(native.save());
native.close();
assert.deepEqual(reopenedBytes.subarray(0,bytes.length),bytes);
assert.deepEqual(readFileSync(file),bytes);
const reopenedPath=join(output,'native-reopened-media-presentation.pdf');
writeFileSync(reopenedPath,reopenedBytes);
const after=inspect(reopenedBytes);
assert.deepEqual(after,before);

// Exercise a direct native AST edit of the duration value in addition to the ordinary save session.
const model=parsePdfDocumentModel(reopenedBytes);
const page=model.getPages()[0];
const [screen]=model.resolve(page.dict.entries.Annots);
const action=model.resolve(model.resolve(screen).entries.A);
const selector=model.resolve(action.entries.R);
const [,activeRef]=model.resolve(selector.entries.R);
const active=model.resolve(activeRef);
const play=model.resolve(active.entries.P);
const required=model.resolve(play.entries.MH);
const duration=model.resolve(required.entries.D);
const span=model.resolve(duration.entries.T);
const replace=(dictionary,key,value)=>({kind:'dict',entries:{...dictionary.entries,[key]:value}});
const nextDuration=replace(duration,'T',replace(span,'V',0.5));
const adjusted=replace(active,'P',replace(play,'MH',replace(required,'D',nextDuration)));
const editedBytes=createPdfIncrementalUpdate(model,{objects:[{ref:activeRef,value:adjusted}]});
const editedPath=join(output,'native-edited-media-duration.pdf');
writeFileSync(editedPath,editedBytes);
const durationEdit=inspect(editedBytes,0.5);
assert.equal(durationEdit.asset.base64,before.asset.base64);

const assetPath=join(output,'embedded-signal.webm');
writeFileSync(assetPath,Buffer.from(before.asset.base64,'base64'));
const independent=JSON.parse(execFileSync('ffprobe',['-v','error','-show_chapters','-show_format','-show_frames','-show_entries',
  'frame=best_effort_timestamp_time:chapter=start_time,end_time:chapter_tags=title:format=duration','-of','json',assetPath],{encoding:'utf8'}));
assert.deepEqual(independent.frames,manifest.frames);
assert.deepEqual(independent.chapters,manifest.chapters);

const options={window:{Image,DOMException,DOMMatrix},document:{createElement:()=>createCanvas(1,1)}};
async function renderPoster(input,buffer) {
  const canvas=createCanvas(1,1);
  const preview=await createPdfPreviewDocumentSource(input,buffer).createPreviewSnapshot(()=>'',{pageLimit:1});
  await renderPdfPageToCanvas({canvas,page:preview.pages[0],renderResources:preview.renderResources,scale:1,browserRuntime:options});
  const image=canvas.getContext('2d').getImageData(33,155,1,1).data;
  assert.ok(image[2]>image[0]*1.7 && image[3]===255,'normal appearance paints a real blue control');
  return canvas.toBuffer('image/png');
}
const poster=await renderPoster(file,bytes);
assert.deepEqual(await renderPoster(reopenedPath,reopenedBytes),poster);
assert.deepEqual(await renderPoster(editedPath,editedBytes),poster);
writeFileSync(join(output,'echo-poster.png'),poster);
const referencePoster=input=>execFileSync('pdftoppm',['-r','72','-f','1','-l','1','-singlefile','-png',input],{stdio:['ignore','pipe','pipe']});
const referencePng=referencePoster(file);
assert.deepEqual(referencePoster(reopenedPath),referencePng);
assert.deepEqual(referencePoster(editedPath),referencePng);
writeFileSync(join(output,'poppler-poster.png'),referencePng);

const testScript=String.raw`
import {showPdfSpecialAnnotations} from './office-pdf-catalog.js';
const wait = async predicate => {
  const deadline=performance.now()+6000;
  while (performance.now()<deadline) {
    if (predicate()) return;
    await new Promise(resolve=>setTimeout(resolve,25));
  }
  throw new Error('Media state did not arrive');
};
const require = (ok,message) => { if (!ok) throw new Error(message); };
const pixel = media => {
  const canvas=document.createElement('canvas');
  canvas.width=media.videoWidth; canvas.height=media.videoHeight;
  const context=canvas.getContext('2d');
  context.drawImage(media,0,0);
  return Array.from(context.getImageData(80,50,1,1).data);
};
const source=proofInputs;
window.run=async () => {
  const result=[];
  for (const [revision,documentState] of Object.entries(source)) {
    const loads=[];
    const read=id=>{
      loads.push(id);
      require(id===documentState.asset.resourceId,'Requested media id differs');
      return Promise.resolve(documentState.asset);
    };
    showPdfSpecialAnnotations({language:'en-US'},[documentState.screen],read);
    const dialog=document.querySelector('dialog');
    require(dialog.querySelectorAll('[data-pdf-media-name]').length===1,'selector exposes exactly one reachable clip');
    require(loads.length===0,'media loaded before user action');
    dialog.querySelector('[data-pdf-media-name]').click();
    await wait(()=>dialog.querySelector('video')?.readyState>=2 && Math.abs(dialog.querySelector('video').currentTime-1)<.06);
    const video=dialog.querySelector('video');
    const panel=dialog.querySelector('[data-pdf-media-window]');
    const surface=dialog.querySelector('[data-pdf-media-surface]');
    require(panel.textContent.includes('Frame and chapter clip'),'Localized floating title did not render');
    require(surface.clientWidth===350 && surface.clientHeight===235,'Wrong floating window size');
    require(getComputedStyle(surface).backgroundColor==='rgba(18, 46, 71, 0.75)','Wrong floating window background');
    require(surface.getBoundingClientRect().x>innerWidth/2 && surface.getBoundingClientRect().y>innerHeight/2,'Wrong lower-right positioning');
    const initial=pixel(video);
    require(initial[1]>180 && initial[0]<80 && initial[2]<80,'Frame 8 is not green: '+initial);
    require(video.paused && Math.abs(video.volume-.5)<.01,'Initial playback state/volume does not match PDF');
    await video.play();
    const expectedEnd=1+documentState.expectedDuration;
    await wait(()=>video.paused && Math.abs(video.currentTime-expectedEnd)<.055);
    const final=pixel(video);
    require(expectedEnd>2 ? final[2]>150 && final[0]<90 : final[1]>180 && final[0]<80,
      'Native duration should determine which frame is visible at the end: '+final);
    result.push({revision,mode:'Screen',initial,final,stop:video.currentTime,loads:loads.length,width:surface.clientWidth});
    dialog.close();
    await wait(()=>!dialog.isConnected);
    showPdfSpecialAnnotations({language:'en-US'},[documentState.rich],read);
    const richDialog=document.querySelector('dialog');
    richDialog.querySelector('[data-pdf-media-name]').click();
    await wait(()=>richDialog.querySelector('video')?.readyState>=2);
    const rich=richDialog.querySelector('video');
    const richSurface=richDialog.querySelector('[data-pdf-media-surface]');
    require(richSurface.clientWidth===320 && richSurface.clientHeight===200,'RichMedia width and height do not match the PDF points');
    require(Math.abs(richSurface.getBoundingClientRect().x+160-innerWidth/2)<10,'RichMedia horizontal alignment is not centered');
    const reference=pixel(rich);
    require(reference[0]>170 && reference[1]<80,'Incorrect first frame: '+reference);
    result.push({revision,mode:'RichMedia',reference,width:richSurface.clientWidth,height:richSurface.clientHeight});
    richDialog.close();
    await wait(()=>!richDialog.isConnected);
  }
  return result;
};
`;
const observed=await inspectUi(testScript,{before,after,durationEdit},1240,850);
assert.equal(observed.length,6);
writeFileSync(join(output,'verified-media-presentation.json'),JSON.stringify({sha256:manifest.sha256,reopened:sha(reopenedBytes),
  nativeDurationEdit:sha(editedBytes),independentFrames:independent.frames.length,independentChapters:independent.chapters.length,observed},null,2)+'\n');
