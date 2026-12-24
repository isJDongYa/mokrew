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
import { fixtures, out, sample, save, setup, sha, verifier } from './support/runtime.mjs';
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { join } from 'node:path';
import { readFileSync, copyFileSync } from 'node:fs';
import { execFileSync } from 'node:child_process';

const truth=JSON.parse(readFileSync(new URL('./support/vision-truth.json',import.meta.url)));
const {file,pages}=truth;
const transform=([a,b,c,d,e,f],[x,y])=>[a*x+c*y+e,b*x+d*y+f];
const near=(a,b)=>assert.ok(Math.abs(a-b)<1e-5,a+' vs '+b);
const count=text=>[...text].length;
const layer=row=>({operation:'writeOcrTextLayer',pages:[row]});
function distance(a,b) {
  const row=Array.from({length:count(b)+1},(_,i)=>i);
  for(const ch of a){
    let previous=row[0]++;
    for(const [j,letter] of [...b].entries()){
      const next=row[j+1];
      row[j+1]=Math.min(previous+Number(ch!==letter),next+1,row[j]+1);
      previous=next;
    }
  }
  return row.at(-1);
}
function overlap([x,y,r,t],[a,b,c,d]){
  const area=Math.max(0,Math.min(r,c)-Math.max(x,a))*Math.max(0,Math.min(t,d)-Math.max(y,b));
  return area/((r-x)*(t-y)+(c-a)*(d-b)-area);
}
function measure(truth,items) {
  const rows=[],extras=[],used=new Set();
  let denominator=0,errors=0,missed=0,duplicates=0,boxEdges=0,boxError=0;
  for(const {text,rect} of truth.lines){
    denominator+=count(text);
    const matches=items.filter(item=>!used.has(item)&&overlap(rect,item.rect)>.15);
    const seen=matches.sort((a,b)=>overlap(rect,b.rect)-overlap(rect,a.rect))[0];
    const cost=distance(text,seen?.text??'');
    errors+=cost;
    if(!seen){
      missed++;
      rows.push({text,rect,errors:cost,reason:'无覆盖真值行的候选，IoU 未超过 0.15；系统识别服务未返回内部原因'});
      continue;
    }
    used.add(seen);
    const deviation=rect.map((v,i)=>Math.abs(v-seen.rect[i]));
    boxEdges+=4;
    boxError+=deviation.reduce((a,b)=>a+b,0);
    rows.push({text,rect,actual:seen.text,box:seen.rect,deviation,errors:cost,confidence:seen.confidence,
      sensitive:seen.sensitive,reason:cost?'原样计入识别差异，包括空格。详见真值与候选。':undefined});
  }
  for(const item of items)if(!used.has(item)){
    const duplicate=[...used].some(i=>overlap(i.rect,item.rect)>.15 && i.text===item.text);
    if(duplicate)duplicates++;
    errors+=count(item.text);
    extras.push({text:item.text,rect:item.rect,duplicate});
  }
  return {page:truth.page,category:truth.category,pixels:truth.pixels,rows,extras,
    expected:truth.lines.length,matched:used.size,missed,duplicates,denominator,errors,cer:errors/denominator,
    accuracy:1-errors/denominator,boxEdges,boxError,meanEdgePt:boxEdges?boxError/boxEdges:null};
}
test('PDF-K-170 missing, duplicated and substituted characters count separately',()=>{
  const rect=[0,0,10,10],a={text:'明',rect};
  const result=measure({lines:[a,{text:'海',rect:[0,40,10,50]}]},[a,{...a}]);
  assert.deepEqual([result.duplicates,result.missed,result.denominator,result.errors],[1,1,2,2]);
  assert.equal(distance('山水🍀','山山🌸'),2);
});

test('PDF-K-163/170 Vision on seven fixed inputs, backprojection and disputed numerals remain detached',()=>setup(async ctx=>{
  const {id,path}=await ctx.open(file);
  assert.equal(sha(sample(file)),truth.sha256);
  const status=()=>ctx.send('document.status',{id});
  const before=await status();
  const inspect=async opts=>(await ctx.send('document.preview',{id,view:'ocr',...opts})).content;
  const hints=page=>ctx.query(id,'ocr-candidates',{page});
  const raw=await inspect({page:5,languages:['en-US']});
  const plain=(await hints(5)).details;
  const report=[];
  let amount=false,identifier=false;
  for(const expected of pages){
    const {page,languages,preprocess}=expected;
    const result=await inspect({page,languages,preprocess});
    const {items,details,stage,compiled}=await hints(page);
    assert.equal(stage,'unconfirmed');
    assert.equal(compiled,false);
    assert.equal(details.preprocess.sourceChanged,false);
    assert.deepEqual(items.map(i=>i.text),result.runs.map(i=>i.text));
    assert.equal((await ctx.query(id,'text',{page})).items.length,0);
    if(page===5){
      assert.notEqual(plain.inputSha256,details.inputSha256);
      assert.equal(details.preprocess.deskew,6);
    }
    const tr=details.pixelTransform;
    for(const line of items)for(const part of [line,...(line.words??[])]){
      assert.equal(part.images.length,1);
      for(const p of [part.rect.slice(0,2),part.rect.slice(2)]){
        const [x,y]=transform(tr.surfaceToPage,transform(tr.pageToSurface,p));
        near(x,p[0]);near(y,p[1]);
      }
    }
    if(page===3||page===4){
      for(const line of items.filter(i=>i.sensitive)){
        const entry={pageNumber:page,candidateId:result.candidateId,runs:result.runs.filter(r=>r.lineId===line.lineId)};
        await assert.rejects(ctx.tool('document_edit',{id,revision:before.revision,edit:layer(entry)}),/单独核对/);
        if(page===3 && /\d{6}/.test(line.text))identifier=true;
        if(page===4 && line.lowConfidence && /\d+\.\d+/.test(line.text))amount=true;
      }
    }
    const measurements=measure(expected,items);
    report.push({...measurements,input:details.inputSha256,engine:details.version,platform:details.systemVersion,options:details.preprocess});
    if(page!==6){
      assert.equal(measurements.missed,0);
      assert.ok(measurements.meanEdgePt<6);
      assert.ok(measurements.cer<.15);
    }
  }
  assert.ok(identifier && amount);
  const crop=await inspect({page:2,languages:['en-US'],region:[15,161,240,212],preprocess:{contrast:1.6,denoise:true,threshold:160}});
  assert.deepEqual(crop.runs.map(i=>i.text),['LOCAL PAPER']);
  assert.ok(crop.runs[0].rect[1]>170);
  for(const preprocess of [{deskew:17},{threshold:260},{turn:45},{contrast:-1},{denoise:'yes'}])
    await assert.rejects(inspect({page:2,preprocess}),/识别输入/);
  assert.equal(sha(readFileSync(path)),truth.sha256);
  assert.deepEqual(await status(),before);
  const totals=Object.fromEntries(['denominator','errors','expected','matched','missed','duplicates','boxEdges','boxError']
    .map(key=>[key,report.reduce((n,r)=>n+r[key],0)]));
  save('quality',{file,sha:truth.sha256,totals,rawSkew:raw.runs,crop:crop.runs,amount,identifier,report});
  console.log('Measured',JSON.stringify(totals));
}));

test('PDF-K-163 confirmed scan compression retains soft mask and text, reopens rotated with registered boxes',()=>setup(async ctx=>{
  const {id,path}=await ctx.open(file);
  const page=2;
  const preview=async(view,options={})=>(await ctx.send('document.preview',{id,page,view,...options})).content;
  const apply=async edit=>ctx.send('document.pdfEdit',{id,revision:(await ctx.send('document.status',{id})).revision,edit});
  const state=async doc=>{
    const pageInfo=(await ctx.send('document.preview',{id:doc,page})).content.pages[0];
    const body=(await ctx.query(doc,'text',{page,order:'drawing'})).items;
    assert.equal(body.filter(i=>i.source!=='ocr').length,0);
    return {matrix:pageInfo.images[0].transform,rotation:pageInfo.rotation,
      lines:body.map(i=>({text:i.text,x:i.x,y:i.y,w:i.width,h:i.height,rect:i.userRect,recognition:i.ocrRecognition}))};
  };
  const initial=await state(id);
  const recognized=await preview('ocr',{languages:['en-US']});
  await apply(layer({pageNumber:page,candidateId:recognized.candidateId,runs:recognized.runs}));
  const base=await state(id);
  assert.deepEqual(base.lines.map(r=>r.text),pages[1].lines.map(r=>r.text));
  await ctx.send('document.command',{id,direction:'undo'});
  assert.deepEqual(await state(id),initial);
  await ctx.send('document.command',{id,direction:'redo'});
  assert.deepEqual(await state(id),base);
  await assert.rejects(preview('scan-prepare',{filter:{deskew:2}}),/配准/);
  const filter={quality:90,turn:90};
  const {edits}=await preview('scan-prepare',{filter});
  assert.equal(edits.length,2);
  assert.deepEqual(await state(id),base);
  await apply({operation:'batch',edits});
  const after=await state(id);
  assert.deepEqual(after.matrix,[0,-360,216,0,0,360]);
  assert.equal(after.rotation,90);
  assert.equal(after.lines.length,base.lines.length);
  for(const [i,line] of after.lines.entries()){
    const prior=base.lines[i];
    assert.equal(line.text,prior.text);
    near(line.x,prior.y);near(line.y,360-prior.x);near(line.w,prior.w);near(line.h,prior.h);
    assert.deepEqual(line.recognition,prior.recognition);
  }
  await ctx.send('document.command',{id,direction:'undo'});
  assert.deepEqual(await state(id),base);
  await ctx.send('document.command',{id,direction:'redo'});
  assert.deepEqual(await state(id),after);
  assert.deepEqual(readFileSync(path),sample(file));
  await ctx.send('document.save',{id});
  await ctx.send('document.discard',{id});
  const fresh=await ctx.send('document.open',{path,editor:true});
  const again=await state(fresh.id);
  assert.deepEqual(again,after);
  const before=join(fixtures,file);
  const proof=JSON.parse(execFileSync(verifier,['-c',`import sys,hashlib,json,pikepdf as p
def inspect(path):
 with p.open(path) as doc:
  assert not doc.check_pdf_syntax()
  page=doc.pages[1]
  obj=page.Resources.XObject.Scan
  decoded=p.PdfImage(obj).as_pil_image().convert('RGB')
  assert decoded.size==(obj.Width,obj.Height)
  data=decoded.tobytes()
  mask=obj.SMask.read_bytes()
  assert set(mask)=={87,192,255}
  placement=[list(map(float,op.operands)) for op in p.parse_content_stream(page) if str(op.operator)=='cm']
  return dict(sha=hashlib.sha256(data).hexdigest(),mask=hashlib.sha256(mask).hexdigest(),ref=obj.SMask.objgen,placement=placement,rotation=page.get('/Rotate',0),dims=[obj.Width,obj.Height])
before,after=map(inspect,sys.argv[1:3])
assert before['sha']!=after['sha'] and before['rotation']==0 and after['rotation']==90
for key in ['mask','ref','placement','dims']:assert before[key]==after[key]
print(json.dumps(dict(before=before,after=after)))`,before,path],{encoding:'utf8'}));
  copyFileSync(path,join(out,'scan-reopened.pdf'));
  save('registered',{base,again,proof,sha:sha(readFileSync(path))});
}));
