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
import {test} from 'node:test';
import assert from 'node:assert/strict';
import {join} from 'node:path';
import {writeFileSync,readFileSync} from 'node:fs';
import {installed} from '../document-check.mjs';
import {execFileSync} from 'node:child_process';
import { engine, out, parse, read, sample, save, setup, sha, verifier } from './support/runtime.mjs';

const fixture='pdf-24-editable-scan-register.pdf',mixed='pdf-ui-mixed-native-ocr-line-20261211.pdf';
const batch='pdf-21-scan-adjustments-and-export.pdf';
const api=({send,tool,query},id)=>{
  const state=()=>send('document.status',{id});
  const ocr=async(page,languages,region)=>(await send('document.preview',{id,view:'ocr',page,languages,...(region?{region}:{})})).content;
  const change=async edit=>tool('document_edit',{id,revision:(await state()).revision,edit});
  const hints=page=>query(id,'ocr-candidates',{page});
  const body=async page=>(await query(id,'text',{page})).items.filter(item=>item.source==='ocr');
  const history=direction=>send('document.command',{id,direction});
  return {state,ocr,change,hints,body,history};
};
const layer=pages=>({operation:'writeOcrTextLayer',pages});
const readAgain=async(ctx,id,path,file)=>{
  await ctx.send('document.save',{id});
  writeFileSync(join(out,file),readFileSync(path));
  await ctx.send('document.discard',{id});
  const next=(await ctx.send('document.open',{path,editor:true})).id;
  await ctx.send('document.mode',{id:next,edit:true});
  return api(ctx,next);
};
test('PDF-K-162 local component discovery disabled, no process and no fallback',async()=>{
  const {imageRecognition}=await installed('document/dist/canvas/imageRecognition.js');
  let spawned=0;
  const off=imageRecognition(()=>{spawned++;throw new Error('unexpected process')},()=>false);
  assert.deepEqual(await off.languages(),{available:false,languages:[]});
  await assert.rejects(off.recognize(Buffer.from([0]),[],[0,0,1,1]),/unavailable/);
  assert.equal(spawned,0);
  save('unavailable',{spawned,available:false});
});
test('PDF-K-162/164/165 rotated Form image placed twice, localized OCR, correction provenance and stale alternatives',()=>setup(async ctx=>{
  const {id,path}=await ctx.open(fixture),d=api(ctx,id);
  await d.change({operation:'duplicatePage',pageNumber:2,position:3});
  await d.change({operation:'stitchPages',pageNumbers:[2,3],direction:'horizontal'});
  const region=[752.5,740,910,805];
  const result=await d.ocr(2,['zh-Hans'],region);
  const candidate=await d.hints(2);
  assert.equal(candidate.total,1);
  const {images,engineRevision,systemVersion,platform,inputSha256}=candidate.details;
  assert.ok(engineRevision>0 && systemVersion && platform.includes('Darwin'));
  const [left,right]=images;
  assert.equal(images.length,2);assert.equal(left.resourceId,right.resourceId);
  assert.notEqual(left.occurrenceId,right.occurrenceId);
  assert.deepEqual(right.transform,[0,-945,725,0,725,945]);
  const [line]=candidate.items;
  assert.match(line.text,/号归零$/u);
  assert.ok(line.words?.length>=2);
  for(const item of [line,...line.words]){
    assert.deepEqual(item.images.map(i=>i.occurrenceId),[right.occurrenceId]);
    const [x,b,r,t]=item.rect;
    for(const [i,[px,py]] of item.images[0].corners.entries()){
      const [X,Y]=[[x,t],[r,t],[r,b],[x,b]][i];
      assert.ok(px>=0&&px<=1512&&py>=0&&py<=1160);
      assert.ok(Math.abs(1450-py*725/1160-X)<1e-6 && Math.abs(945-px*945/1512-Y)<1e-6);
    }
  }
  assert.deepEqual(await d.body(2),[]);
  result.runs[0].text='箱号归零';
  await d.change({...layer([result]),ocrChannel:'editor'});
  assert.deepEqual((await d.body(2)).map(i=>i.text),['箱号归零']);
  await d.history('undo');assert.deepEqual(await d.body(2),[]);
  await d.history('redo');
  const fresh=await readAgain(ctx,id,path,'nested-registered.pdf');
  const [entry]=await fresh.body(2);
  assert.equal(entry.ocrRecognition.channel,'agent');
  assert.equal(entry.ocrRecognition.input,inputSha256);
  assert.equal(entry.ocrRecognition.revision,engineRevision);
  assert.equal(entry.ocrRecognition.languages,'zh-Hans');
  assert.equal(entry.ocrCorrected,line.text!==entry.text);
  assert.ok(entry.x>725 && Math.abs(entry.x-line.rect[0])<.05 && Math.abs(entry.y-line.rect[1])<.05);
  assert.equal((await fresh.hints(2)).stage,'none');
  const independent=JSON.parse(execFileSync(verifier,['-c',`
import sys,pikepdf,pymupdf,json
with pikepdf.open(sys.argv[1]) as pdf:assert not pdf.check_pdf_syntax()
with pymupdf.open(sys.argv[1]) as doc:
 page=doc[1]
 found=page.search_for('箱号归零')
 assert len(found)==1 and found[0].x0>725
 print(json.dumps(list(found[0])))`,path],{encoding:'utf8'}));
  assert.ok(Math.abs(independent[0]-entry.x)<.05);
  save('nested',{candidate,independent,confirmed:entry.ocrRecognition,raw:line.text,corrected:entry.text,digest:sha(readFileSync(path))});
}));
test('PDF-K-165/169 fail closed for disputed digits, changed page order, deletes during recognition and partial confirmation',()=>setup(async ctx=>{
  const {id,path}=await ctx.open(batch),d=api(ctx,id);
  const selections=await Promise.all([1,2,3].map(page=>d.ocr(page,['en-US'])));
  const previous=await d.state();
  const pending=selections[0].runs.find(r=>r.sensitive);
  assert.ok(pending?.review.length);assert.equal(pending.text,'03 Signed intake retained on file');
  await assert.rejects(d.change(layer(selections)),/核对/);
  assert.deepEqual(await d.state(),previous);
  const accept=pages=>pages.map(page=>({...page,runs:page.runs.map(run=>{
    if(run.sensitive)assert.equal(run.text,'03 Signed intake retained on file');
    return {...run,confirmed:true};
  })}));
  const active=accept(selections);
  const during=d.ocr(2,['en-US']).then(value=>({value}),error=>({error:error.message}));
  await d.change({operation:'deletePage',pageNumber:2});
  const finish=await during;
  if(finish.value)await assert.rejects(d.change(layer([finish.value])),/失效|范围|页/);
  const remaining=await d.state();
  await assert.rejects(d.change(layer(active)),/失效|页/);
  assert.deepEqual(await d.state(),remaining);
  assert.deepEqual(await d.body(2),[]);
  await d.history('undo');
  const selected=accept(await Promise.all([1,3].map(page=>d.ocr(page,['en-US']))));
  await d.change(layer(selected));
  const inspect=async api=>Promise.all([1,2,3].map(async page=>(await api.body(page)).length));
  const expected=[selected[0].runs.length,0,selected[1].runs.length];
  assert.deepEqual(await inspect(d),expected);
  await d.history('undo');assert.deepEqual(await inspect(d),[0,0,0]);
  await d.history('redo');assert.deepEqual(await inspect(d),expected);
  const fresh=await readAgain(ctx,id,path,'confirmed-range.pdf');
  assert.deepEqual(await inspect(fresh),expected);
  save('batch',{observed:pending.text,review:pending.review,deleted:finish.error??'stale response refused',expected,sha:sha(readFileSync(path))});
}));
