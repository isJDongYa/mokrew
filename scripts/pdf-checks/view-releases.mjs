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
import { fileURLToPath } from 'node:url';
import test from 'node:test';
import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {readFileSync,writeFileSync,copyFileSync} from 'node:fs';
import {join} from 'node:path';
import { verifier, out, parse, save, setup, sha } from './support/runtime.mjs';
import { textSample } from './support/ocr-sample.mjs';
import {ready,png} from './support/views.mjs';

test('PDF-KV4-014/015 appearance and plan are temporary, issuing a new revision retires every mark handle',()=>setup(async ctx=>{
  await ready(ctx,25,async({name,path,source,q,status,view,apply,restored,saveAs})=>{
    const original=await status();
    const options=async()=>(await view('text-redaction-options')).marks;
    const word=async()=>(await q('search',{page:2,query:'AUTHORED DETAIL GAMMA-25'})).items.length;
    const marks=await options(),first=marks[0];
    assert.equal(marks.length,4);assert.equal(await word(),1);
    const plan=await view('redaction-plan',{markIds:[first.id]});
    assert.equal(plan.stage,'planned');assert.ok(plan.glyphs>0);assert.equal(plan.base64,undefined);
    const item=await view('redaction-preview',{page:first.page,annotationId:first.annotationId});
    const before=png('KV4-015-before',item.before),preview=png('KV4-015-overlay',item.preview);
    assert.notEqual(before,preview);
    assert.equal(await word(),1);assert.deepEqual(await status(),original);
    assert.equal(sha(readFileSync(path)),source);
    await apply({operation:'deleteAnnotation',pageNumber:marks[1].page,annotationId:marks[1].annotationId});
    const check=async()=>{
      const previous=await status();
      const current=await options();assert.equal(current.length,3);
      for(const purpose of ['redaction-plan','text-redacted-copy']) {
        await assert.rejects(view(purpose,{markIds:[first.id]}),/版本已变更/);
      }
      const live=current.find(n=>n.annotationId===first.annotationId);
      assert.notEqual(live.id,first.id);
      const next=await view('redaction-plan',{markIds:[live.id]});
      assert.equal(next.stage,'planned');assert.equal(next.glyphs,plan.glyphs);
      assert.deepEqual(await status(),previous);assert.equal(await word(),1);
      return next;
    };
    const after=await check();
    await restored(async()=>assert.equal((await options()).length,4),check);
    const saved=await saveAs('KV4-014');
    assert.equal((await options()).length,3);assert.equal(await word(),1);
    save('KV4-014',{name,source,marks,plan,before,preview,after,saved});
  });
}));

for(const num of [27,29])test('PDF-KV4 release '+num+' verify delivered bytes, decoded content and whole rendered pages',()=>setup(async ctx=>{
  await ready(ctx,num,async({name,path,source,view,q,status})=>{
    const initial=await status();
    const {marks}=await view('text-redaction-options');
    assert.equal(marks.length,num===27?5:3);
    const all=marks.map(n=>n.id);
    // The last mark on 27 covers part of an OCR line that must survive.
    if(num===27)await assert.rejects(view('redaction-plan',{markIds:all}),/complete OCR line.*18:0/);
    const markIds=num===27?all.slice(0,-1):all;
    const foreign=await ctx.open('pdf-25-release-review-redaction-marks.pdf');
    await assert.rejects(ctx.send('document.preview',{id:foreign.id,view:'redaction-plan',markIds}),/版本已变更|current PDF redaction marks/);
    const byPage=new Map();
    for(const row of marks){
      if (!byPage.has(row.page)) byPage.set(row.page,(await q('annotations',{page:row.page})).items);
      const sourceMark=byPage.get(row.page).find(n=>n.annotation.id===row.annotationId);
      assert.equal(sourceMark.annotation.subtype,'Redact');
      assert.deepEqual(row.rect,sourceMark.annotation.rect);
    }
    const plan=await view('redaction-plan',{markIds});
    assert.equal(plan.stage,'planned');assert.equal(plan.marks,markIds.length);
    const request=num===27?'text-redacted-copy':'content-redacted-copy';
    const {base64,...report}=await view(request,{markIds});
    assert.equal(report.stage,'compiled-and-reopened');
    assert.deepEqual(report.coverage,plan.coverage);
    assert.equal(sha(readFileSync(path)),source);assert.deepEqual(await status(),initial);
    const id=num===27?'KV4-016':'KV4-012',file=join(out,id+'.pdf');
    writeFileSync(file,Buffer.from(base64,'base64'));
    assert.equal(sha(readFileSync(file)),report.digest);
    const delivered=join(ctx.project,id+'.pdf');
    copyFileSync(file,delivered);
    const reopened=await ctx.send('document.open',{path:delivered,editor:true});
    const verify=async checks=>(await ctx.send('document.preview',{id:reopened.id,view:'redacted-copy-verification',digest:report.digest,checks})).content;
    const verified=await verify(report.checks);assert.ok(verified.contentMatches);
    assert.equal((await verify(report.checks.map(n=>({...n,images:'tampered'})))).contentMatches,false);
    assert.equal(parse(readFileSync(file)).model.xref.revisions.length,1);
    if(num===27){
      for(const query of ['ROTATE SECRET-27','SECOND TOKEN-27','HIDDEN OCR TOKEN-27','EDITABLE OCR TOKEN-27']){
        assert.equal((await ctx.query(reopened.id,'search',{query})).items.length,0);
      }
    }
    const verifyFile = fileURLToPath(new URL('./support/release-objects.py', import.meta.url));
    const independent = JSON.parse(execFileSync(verifier, [verifyFile, path, file], { encoding: 'utf8', timeout: 45000 }));
    assert.equal(independent.sha,report.digest);
    save(id,{name,source,request,marks,markIds,plan,report,verified,independent});
  },textSample);
}));
