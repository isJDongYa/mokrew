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
import test from 'node:test';
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {execFileSync} from 'node:child_process';
import { verifier, fixtures, save, out, sha, sample, setup } from './support/runtime.mjs';
import {ready} from './support/views.mjs';

const directory=fixtures;
const thousand='pdf-core-mokrew-k212-1000-pages-20261214-d4be.pdf';
const oracle=(source,paths)=>JSON.parse(execFileSync(verifier,['-c',`
import json,sys,pymupdf,pikepdf,hashlib
def signature(page):
 pix=page.get_pixmap(alpha=True,annots=True)
 return [pix.width,pix.height,hashlib.sha256(pix.samples).hexdigest(),hashlib.sha256(page.get_text().encode()).hexdigest(),sum(1 for a in page.annots())]
with pymupdf.open(sys.argv[1]) as src:
 expected=list(map(signature,src))
for path in sys.argv[2:]:
 with pikepdf.open(path,attempt_recovery=False) as d:
  assert len(d.pages)==len(expected)
 with pymupdf.open(path) as actual:
  assert len(actual)==len(expected)
  for i,page in enumerate(actual):
   assert signature(page)==expected[i],(i,path)
print(json.dumps(dict(first=expected[0],last=expected[-1],pages=len(expected),outputs=len(sys.argv)-2,
    allPages=hashlib.sha256(json.dumps(expected).encode()).hexdigest())))`,source,...paths],{encoding:'utf8'}));

async function copy(view,pages,filename){
  const {pages:count,base64}=await view('page-copy',{pageNumbers:pages});
  const target=join(out,filename);
  assert.equal(count,pages.length);
  const bytes=Buffer.from(base64,'base64');
  writeFileSync(target,bytes,{flag:'wx'});
  return {target,digest:sha(bytes),count,filename};
}

test('PDF-K-LOCAL-007 twelve full native exports and all one thousand pages retain the actual page programs',()=>setup(async ctx=>{
  const ledger=[];
  for(const [sourceName,size,repeats] of [[9,6,12],[thousand,1000,1]]) {
    await ready(ctx,sourceName,async({status,q,path,view,name,source})=>{
      const initial=await status();
      assert.equal((await q('overview')).pageCount,size);
      const pages=Array.from({length:size},(_,i)=>i+1);
      const outputs=[];
      for(let i=0;i<repeats;i++)outputs.push(await copy(view,pages,'K-LOCAL-007-'+size+'-'+(i+1)+'.pdf'));
      assert.deepEqual(await status(),initial);
      assert.equal(sha(readFileSync(path)),source);
      const report=oracle(join(directory,name),outputs.map(o=>o.target));
      assert.equal(report.pages,size);
      assert.equal(report.outputs,repeats);
      ledger.push({name,source,repeats,outputs:outputs.map(({target,...details})=>details),report});
    });
  }
  save('K-LOCAL-007',ledger);
}));

test('PDF-K-LOCAL-008 full-copy output has no added content on blank, decorated or annotated pages',()=>setup(async ctx=>{
  await ready(ctx,18,async({apply,q,view,status,restored,saveAs,path,name,source})=>{
    const count=async()=>(await q('overview')).pageCount;
    await apply({operation:'batch',edits:[
      {operation:'appendText',pageNumber:1,text:'REVIEW',x:138,y:370,fontSize:19,opacity:0.6,rotationDegrees:35,
        color:[.6,.2,.2],decoration:{role:'watermark',id:'copy'}},
      {operation:'insertBlankPage',position:3,width:310,height:410}]});
    const verify=async()=>{
      assert.equal(await count(),3);
      assert.equal((await q('page',{page:1})).decorations[0].text,'REVIEW');
      assert.equal((await q('annotations',{page:2})).items.length,2);
      assert.equal((await q('text',{page:3})).items.length,0);
      assert.equal((await q('objects',{page:3})).items.length,0);
    };
    await verify();await restored(async()=>assert.equal(await count(),2),verify);
    const initial=await status();
    const {target,digest}=await copy(view,[1,2,3],'K-LOCAL-008-output.pdf');
    assert.deepEqual(await status(),initial);
    assert.equal(sha(readFileSync(path)),source);
    const saved=await saveAs('K-LOCAL-008-input');
    await verify();
    const report=oracle(path,[target]);
    assert.equal(report.pages,3);
    const blank=JSON.parse(execFileSync(verifier,['-c',`
import sys,json,pymupdf
with pymupdf.open(sys.argv[1]) as d:
 assert d[0].get_text().count('REVIEW')==1
 assert not d[2].get_text() and not list(d[2].annots())
 assert not d[2].get_images() and not d[2].get_drawings() and not any(d[2].get_pixmap(alpha=True).samples)
 print(json.dumps(dict(text=0,annotations=0,images=0,drawings=0,paintedPixels=0)))`,target],{encoding:'utf8'}));
    save('K-LOCAL-008',{name,source,saved,digest,report,blank});
  });
}));
