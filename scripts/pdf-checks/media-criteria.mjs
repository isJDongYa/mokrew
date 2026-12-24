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

const { createCanvas, Image, DOMMatrix, loadImage } = surfaceKit;
const input = archive('arlington-media-criteria-choices', 'fallback.mp4', 'media-criteria-source.json', 'pdf15-embedded-media-criteria-choices.pdf', 'preferred.mp4');
const {create}=await installed('growth.document.pdf/dist/format.js');
const {parsePdfDocumentModel}=await engine('document/pdfDocumentModel');
const format=create({context:async()=>({createCanvas,Image,DOMMatrix})},{existsSync,readFileSync},{spawn:undefined});
const qpdf=process.env.MOKREW_TEST_QPDF ?? packageFile('sand.process/qpdf/bin/qpdf');
const manifest=JSON.parse(readFileSync(join(input,'media-criteria-source.json'),'utf8'));
const hash = digest;
const path=join(input,manifest.filename), source=readFileSync(path);
const reopened=join(output,'pdf15-media-criteria-native-reopened.pdf');
const zone={A:'audioDescription',C:'captions',O:'audioOverdubs',S:'subtitles'};
const refText=ref=>`${ref.objectNumber}:${ref.generationNumber}`;
const open=(id,bytes)=>format.open({id,name:manifest.filename,bytes,history:[],cursor:0,cleanCursor:0});
mkdirSync(output,{recursive:true});
assert.equal(hash(source),manifest.sha256);
const beforeModel=parsePdfDocumentModel(source);
assert.equal(beforeModel.header.version,manifest.version);
for(const {filename,sha256} of Object.values(manifest.clips)) assert.equal(hash(readFileSync(join(input,filename))),sha256);
execFileSync(qpdf,['--check',path]);

async function snapshot(id,moved) {
  const projection=await format.project(id,{page:1});
  const annotations={};
  const assets={};
  for (const record of manifest.cases) {
    const key=record.key;
    const annotation=projection.annotationIndex.find(entry=>entry.id==='annot:'+refText(record.screen));
    assert.equal(annotation.title,record.caption);
    if(key==='A') assert.deepEqual(annotation.rect,moved?[54,52,174,124]:[36,42,156,114]);
    const {rendition}=annotation.specialized.renditions[0];
    assert.equal(rendition.kind,'SR');
    assert.equal(rendition.options.length,2);
    const [preferred,fallback]=rendition.options;
    const sourceCriteria=key==='C'?'preferences':'criteria';
    if (zone[key]) {
      assert.equal(preferred[sourceCriteria].accessibility[zone[key]],true);
      assert.equal(fallback[sourceCriteria].accessibility[zone[key]],false);
    }
    if(key==='A') assert.equal(preferred.preferences.accessibility,undefined,'MH replaces the same key in BE');
    if(key==='R') assert.equal(preferred.criteria.minimumBitrate,2_000_000);
    if(key==='V') {
      assert.deepEqual(preferred.criteria.software,['vnd.adobe.swname:ADBE_Acrobat']);
      assert.deepEqual(fallback.criteria.software,[]);
    }
    if(key==='P') {
      assert.deepEqual(preferred.criteria.pdfVersions,['1.5','1.7']);
      assert.deepEqual(fallback.criteria.pdfVersions,[]);
    }
    for (const [role,rendition] of [['preferred',preferred],['fallback',fallback]]) {
      assert.equal(rendition.asset.filename,role+'.mp4');
      const resourceId=rendition.asset.playback.resourceId;
      const media=await format.asset(id,resourceId);
      assert.equal(media.mimeType,'video/mp4');
      assert.equal(hash(media.bytes),manifest.clips[role].sha256);
      assets[resourceId]={mime:media.mimeType,base64:media.bytes.toString('base64'),role};
    }
    annotations[key]=annotation;
  }
  return {annotations,assets};
}

await open('source',source);
const original=await snapshot('source',false);
const first=manifest.cases[0];
format.apply('source',{operation:'moveAnnotation',pageNumber:1,annotationId:'annot:'+refText(first.screen),x:54,y:52});
assert.equal(format.undo('source'),true);
assert.equal(format.redo('source'),true);
const saved=Buffer.from(await format.serialize('source',false));
assert.deepEqual(saved.subarray(0,source.length),source);
writeFileSync(reopened,saved);
execFileSync(qpdf,['--check',reopened]);
await open('reopened',saved);
const after=await snapshot('reopened',true);
assert.deepEqual(after.assets,original.assets);
const afterModel=parsePdfDocumentModel(saved);
for(const row of manifest.cases) for(const ref of row.choices) assert.deepEqual(afterModel.resolve(ref),beforeModel.resolve(ref));

async function pixel(png,x,y,wanted,height=155) {
  const image=await loadImage(png), canvas=createCanvas(image.width,image.height), context=canvas.getContext('2d');
  context.drawImage(image,0,0);
  const px=Math.round(x*canvas.width/275), py=Math.round(canvas.height-y*canvas.height/height);
  const actual=[...context.getImageData(px,py,1,1).data];
  assert.ok([...wanted,255].every((v,i)=>Math.abs(v-actual[i])<=2),JSON.stringify({x,y,actual,wanted}));
}
await open('original-raster',source);
for (const [id,file,x] of [['original-raster',path,42],['reopened',reopened,60]]) {
  const rendered=await format.render(id,1,new AbortController().signal);
  const plane=String(manifest.proofPage);
  const independent=execFileSync(process.env.MOKREW_TEST_PDFTOPPM ?? 'pdftoppm',['-r','72','-f',plane,'-l',plane,'-singlefile','-png',file]);
  const proofOffset=id==='reopened'?155:0;
  await pixel(rendered.bytes,x,64,[36,110,156]);
  await pixel(independent,x,64+proofOffset,[36,110,156],310);
  if(id==='reopened') {
    await pixel(rendered.bytes,42,64,[237,245,247]);
    await pixel(independent,42,64+proofOffset,[237,245,247],310);
  }
  writeFileSync(join(output,id+'-echo.png'),rendered.bytes);
  writeFileSync(join(output,id+'-poppler-reference.png'),independent);
}

await format.release();

const browser=String.raw`
import { showPdfSpecialAnnotations } from './office-pdf-catalog.js';
const cases=proofInputs;
const assert=(condition,message)=>{if(!condition)throw new Error(message);};
const wait=async (check,message)=>{
  for(let i=0;i<220;i++){if(check())return;await new Promise(resolve=>setTimeout(resolve,18));}
  throw new Error(message);
};
function point(video) {
  const canvas=document.createElement('canvas');canvas.width=120;canvas.height=72;
  const context=canvas.getContext('2d');context.drawImage(video,0,0);
  return [...context.getImageData(60,36,1,1).data];
}
const labels={A:'Audio descriptions',C:'Captions',O:'Dubbed audio',S:'Subtitles'};
const setDownlink=value=>Object.defineProperty(navigator,'connection',{configurable:true,value:{downlink:value}});
window.run=async()=>{
  const observations=[];
  const app={language:'en-US'};
  for(const [revision,state] of Object.entries(cases)) {
    function show(key,downlink) {
      setDownlink(downlink);
      const calls=[];
      showPdfSpecialAnnotations(app,[state.annotations[key]],async id=>{
        const clip=state.assets[id];
        assert(clip,revision+' '+key+': unexpected media asset '+id);
        calls.push(clip.role);return clip;
      });
      const modal=document.querySelector('dialog[open]');
      const inputs=[...modal.querySelectorAll('fieldset.pdf-media-preferences input')];
      if(labels[key]) {
        assert(inputs.length===1&&inputs[0].parentElement.textContent===labels[key],key+' preference missing');
      } else assert(inputs.length===0,key+' showed an unrelated preference');
      return {modal,calls,option:inputs[0]};
    }
    async function play(key,view,role,context) {
      const buttons=[...view.modal.querySelectorAll('[data-pdf-media-name]')];
      assert(buttons.length===1&&buttons[0].dataset.pdfMediaName===role+'.mp4',revision+' '+key+' '+context+': wrong candidate '+buttons.map(b=>b.dataset.pdfMediaName));
      const count=view.calls.length;
      const permission=view.modal.querySelector('label.pdf-media-preferences input[aria-label]');
      assert(permission?.checked,'Default media permission missing');
      permission.click();
      assert(buttons[0].disabled,'Media permission did not disable playback');
      buttons[0].click();
      assert(view.calls.length===count,'Disabled playback requested a media asset');
      permission.click();
      assert(!buttons[0].disabled,'Playback remained disabled after granting permission');
      buttons[0].click();
      await wait(()=>view.modal.querySelector('video')?.readyState>=2,key+' '+context+': missing decoder');
      const video=view.modal.querySelector('video');
      await video.play();
      try {
        await wait(()=>video.currentTime>.12 && (role==='preferred'?point(video)[1]>150:point(video)[0]>180),key+' '+context+': wrong decoded frame');
        const color=point(video);
        assert(role==='preferred'?color[0]<100:color[1]<100,key+' '+context+': wrong pixel '+color);
        assert(view.calls.length===count+1&&view.calls.at(-1)===role,key+' '+context+': wrong native asset');
        observations.push({revision,key,context,role,color});
      } finally {video.pause();}
    }
    async function close(view) {
      view.modal.close();
      await wait(()=>!view.modal.isConnected,'Media inspector did not close');
    }
    for(const key of ['A','C','O','S']) {
      const view=show(key);
      assert(!view.option.checked,key+' preference did not default off');
      await play(key,view,'fallback','preference off');
      view.option.click();
      await play(key,view,'preferred','preference on');
      await close(view);
      const remembered=show(key);
      assert(remembered.option.checked,key+' preference was not remembered');
      assert(remembered.modal.querySelector('[data-pdf-media-name]')?.dataset.pdfMediaName==='preferred.mp4',key+' reopened with wrong selection');
      remembered.option.click();
      await close(remembered);
    }
    for(const [downlink,role,context] of [[2,'preferred','at minimum'],[1.999,'fallback','below minimum'],[undefined,'fallback','unavailable measure']]) {
      const view=show('R',downlink);
      await play('R',view,role,context);
      await close(view);
    }
    for(const [key,reason] of [['V','other software identity'],['P','full profile unavailable']]) {
      const view=show(key,4);
      await play(key,view,'fallback',reason);
      await close(view);
    }
  }
  return observations;
};`;
const observed=await inspectUi(browser,{original,reopened:after},1000,760);
assert.equal(observed.length,26);
const compare=revision=>observed.filter(row=>row.revision===revision).map(({revision,...rest})=>rest);
assert.deepEqual(compare('original'),compare('reopened'));
writeFileSync(join(output,'roundtrip.json'),JSON.stringify({
  summary:{treeLock:buildId(),fixtures:1,verified:1},
  results:[{status:'verified',source:path,sourceSha256:hash(source),reopened,reopenedSha256:hash(saved),pages:manifest.proofPage,version:manifest.version,
    operation:'native-screen-annotation-relocation-and-media-criteria-selection',renderers:['mokrew canvas','Chromium MP4','Poppler']}],
  observed,
},null,2)+'\n');
console.log('Verified per-key media preference, bandwidth, unsupported identity/profile fallback, native save and reopen.');
