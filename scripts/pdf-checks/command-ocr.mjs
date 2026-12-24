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
import {readFileSync} from 'node:fs';
import {execFileSync} from 'node:child_process';
import {join} from 'node:path';
import {commands,fixture} from './support/commands.mjs';
import {fixtures,out,save,sha,verifier} from './support/runtime.mjs';

const project=async ({env,status},args)=>(await env.send('document.preview',{id:(await status()).id,...args})).content;
const rows=async(query,n=1)=>(await query('text',{page:n,glyphDetails:true})).items;
const capture=async query=>({
  text:(await rows(query)).map(r=>({text:r.text,block:r.ocrBlock,source:r.source,visible:r.paintsVisibleInk})),
  images:(await query('objects',{page:1})).items.filter(i=>i.type==='image').map(i=>[i.item.definition,i.item.transform,i.item.name]),
});
async function recognize(ctx,page,languages) {
  const before=await ctx.status(),current=sha(readFileSync(ctx.path));
  const original=await rows(ctx.query,page);
  const data=await project(ctx,{view:'ocr',page,languages});
  const pending=await ctx.query('ocr-candidates',{page});
  assert.ok(pending.items.length);
  assert.equal(pending.stage,'unconfirmed');
  assert.equal(pending.page,page);
  assert.equal(pending.compiled,false);
  assert.equal(pending.candidateId,data.candidateId);
  assert.equal(pending.revision,(await ctx.query('overview')).revision);
  assert.deepEqual(await rows(ctx.query,page),original);
  assert.deepEqual(await ctx.status(),before);
  assert.equal(sha(readFileSync(ctx.path)),current);
  return {data,pending};
}
const checkRaster=(file,name,unchanged)=>{
  const proof=execFileSync(verifier,['-c',String.raw`
import hashlib,json,pymupdf,sys
def check(path):
 with pymupdf.open(path) as d:
  def digest(data):return hashlib.sha256(data).hexdigest()
  return dict(images=[[digest(d.xref_stream(i[0])) for i in p.get_images()] for p in d],
   pages=[digest(p.get_pixmap(matrix=pymupdf.Matrix(2,2)).samples) for p in d])
a,b=map(check,sys.argv[1:3])
assert a['images']==b['images']
assert (a['pages']==b['pages'])==(sys.argv[3]=='true')
print(json.dumps([a,b]))
`,join(fixtures,fixture(file)),join(out,name+'.pdf'),String(unchanged)],{encoding:'utf8'});
  save(name+'-pixels',JSON.parse(proof));
};
let phrase;
const hidden={id:'KM1-009',file:5,async edit(_,ctx){
  const {data,pending}=await recognize(ctx,1,['en-US']);
  save('KV3-001',{data,pending});
  phrase=data.runs.find(r=>r.text.length>4).text;
  assert.equal((await ctx.query('search',{query:phrase})).items.length,0);
  return {operation:'writeOcrTextLayer',pages:[data]};
},async verify(a,b,{query}){
  assert.deepEqual(a.images,b.images);
  assert.equal((await query('search',{query:phrase})).items.length,1);
  assert.ok((await query('text',{page:1,sourceType:'ocr-hidden'})).items.some(r=>r.text===phrase));
},after(){checkRaster(5,'KM1-009',true)}};
const line='EDITABLE beam ABC-24',replacement='VERIFIED beam ZYX-35';
async function blocks(ctx) {
  const pages=[];
  for(const [page,language] of [[1,'en-US'],[2,'zh-Hans']]){
    const {data,pending}=await recognize(ctx,page,[language]);
    const run=data.runs.find(v=>page===1?v.text===line:v.text.endsWith('号归零'));
    assert.ok(run);
    pages.push({pageNumber:page,candidateId:data.candidateId,runs:[run]});
    save('KV3-002-'+page,{data,pending});
  }
  const prior=await ctx.status();
  const plan=await project(ctx,{view:'ocr-block-prepare',pages});
  for(const [i,item] of plan.edit.pages.entries()) {
    assert.equal(item.pageNumber,pages[i].pageNumber);
    assert.equal(item.candidateId,pages[i].candidateId);
    assert.deepEqual(item.runs[0].rect,pages[i].runs[0].rect);
    assert.equal(item.runs[0].background.length,3);
    assert.equal((await ctx.query('text',{page:i+1,sourceType:'native'})).items.length,0);
  }
  assert.deepEqual(await ctx.status(),prior);
  save('KV3-002-plan',plan.edit.pages);
  return plan.edit;
}
const visible={id:'KM1-010',file:24,edit:(_,ctx)=>blocks(ctx),async verify(a,b,{query}) {
  assert.deepEqual(a.images,b.images);
  const current=(await query('text',{page:1,sourceType:'ocr-editable'})).items;
  assert.equal(current.length,1);assert.equal(current[0].text,line);
  assert.ok(current[0].ocrBlock.ref);
  assert.equal((await query('search',{query:line})).items.length,1);
  assert.equal((await query('text',{page:2,sourceType:'ocr-editable'})).items.length,1);
},after(){checkRaster(24,'KM1-010',false)}};
const corrected={id:'KM1-011',file:24,prepare:async ctx=>ctx.apply(await blocks(ctx)),
  async edit(_,ctx) {
    const [run]=(await ctx.query('text',{page:1,sourceType:'ocr-editable'})).items;
    return {operation:'editOcrBlock',pageNumber:1,blockRef:run.ocrBlock.ref,text:replacement};
  },async verify(a,b,{query,bytes}){
    assert.deepEqual(a.images,b.images);
    // A cold parse mints new AST node ids for the previously inserted block.
    // Compare PDF object identities, operator order and all operands there.
    const rest=s=>s.pages.slice(1).map(({operations,...page})=>({...page,operations:
      operations.map(({ops,...source})=>({...source,ops:ops.map(([id,...op])=>bytes?op:[id,...op])}))}));
    assert.deepEqual(rest(a),rest(b));
    assert.equal((await query('search',{query:line})).items.length,0);
    assert.equal((await query('search',{query:replacement})).items.length,1);
  },after(){checkRaster(24,'KM1-011',false)}};
const scan={id:'KV3-005',file:21,
 async edit(_,ctx) {
   const row=(await ctx.query('objects',{page:1})).items.find(o=>o.type==='image').item;
   const request={view:'scan-prepare',page:1,image:row.resourceId,filter:{quality:90,turn:0,ink:'none',deskew:0}};
   const before=await ctx.status();
   await assert.rejects(project(ctx,{...request,image:'other'}),/扫描图像/);
   const plan=await project(ctx,request);
   assert.equal(plan.edits.length,1);
   const [e]=plan.edits;
   assert.equal(e.resourceId,row.resourceId);assert.equal(e.pageNumber,1);assert.equal(e.imageName,row.name);
   assert.deepEqual(await ctx.status(),before);
   save('KV3-005-plan',{original:plan.originalBytes,planned:plan.outputBytes,request,matrix:row.transform,imageName:e.imageName});
   return e;
 },verify(a,b){
   assert.deepEqual(a.images[0][1],[532,0,0,616,40,74]);
   assert.deepEqual(a.images[0].slice(1),b.images[0].slice(1));
   assert.deepEqual(a.text,b.text);
 }};
commands('OCR plans, source image binding, hidden layer and editable blocks',[hidden,visible,corrected,scan].map(c=>({capture,...c})));
