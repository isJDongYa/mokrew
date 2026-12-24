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
import { canvas as surfaceKit } from './support/raster.mjs';
import { sample, save, sha } from './support/runtime.mjs';
import { installed } from '../document-check.mjs';
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync, existsSync } from 'node:fs';
import { spawn } from 'node:child_process';
import { setImmediate as tick } from 'node:timers/promises';
const { createCanvas, DOMMatrix, Image } = surfaceKit;
const {PdfWorkQueue,pdfWorkFor}=await installed('growth.document.pdf/dist/ui/pdf-work-queue.js');
const {create}=await installed('growth.document.pdf/dist/format.js');
const fixture='pdf-core-mokrew-k212-1000-pages-20261214-d4be.pdf';

test('PDF-K-214 queued work tracks the current viewport, reserves interactive slots and isolates late failures',async()=>{
  const queue=new PdfWorkQueue(),started=[],gates=new Map();
  const job=(kind,page,cancel)=>queue.run(kind,page,cancel?.signal,()=>new Promise((ok,fail)=>{
    started.push(kind+page);gates.set(page,{ok,fail});
  }));
  const ocr=new AbortController(),off=new AbortController();
  const batch=job('export',91),recognition=job('ocr',92,ocr);
  await tick();
  const old=job('prefetch',5,off),next=job('visible',2),soon=job('visible',7),first=job('visible',8);
  queue.focus(8);
  await tick();
  assert.deepEqual(started,['ocr92','export91','visible8','visible7']);
  assert.equal(await queue.run('input',8,undefined,async()=>'typed'),'typed');
  const canceled=[assert.rejects(recognition,{name:'AbortError'}),assert.rejects(old,{name:'AbortError'})];
  off.abort();ocr.abort();await Promise.all(canceled);
  gates.get(92).fail(new Error('stale recognition'));
  gates.get(8).ok('fresh');
  assert.equal(await first,'fresh');
  await tick();
  assert.ok(!gates.has(5)&&gates.has(2));
  const error=assert.rejects(soon,/offline/);
  gates.get(7).fail(new Error('offline'));
  gates.get(2).ok(2);gates.get(91).ok(91);
  assert.deepEqual(await Promise.all([error,next,batch]),[undefined,2,91]);
  const kinds=[{view:'inline-text-draft'},{page:8},{view:'search-matches'},{view:'ocr'},{view:'pdf-pptx-conversion'},{print:true}].map(pdfWorkFor);
  assert.deepEqual(kinds,['input','visible','search','ocr','export','export']);
  save('queue',{started,kinds,obsolete:5,typed:true});
});
test('PDF-K-214 interrupt real thousand-page search and structured export, read and edit the same AST immediately',async()=>{
  const pdf=create({context:async()=>({createCanvas,DOMMatrix,Image})},{existsSync,readFileSync},{spawn});
  const bytes=sample(fixture),id='pending';
  await pdf.open({id,name:fixture,bytes,history:[],cursor:0,cleanCursor:0});
  const read=(args,signal=new AbortController().signal)=>pdf.project(id,args,signal);
  const search={view:'search-matches',query:'Parcel'};
  const attempts=[];
  for(const request of [search,{view:'text',textFormat:'structured'}]){
    const ctrl=new AbortController();
    const work=read(request,ctrl.signal);
    const abort=assert.rejects(work,{name:'AbortError'});
    await tick();
    ctrl.abort();
    await abort;
    const r=await read({view:'pdf-agent-ast',selector:{scope:'text',page:731}});
    assert.equal(r.items[0].text,'Parcel 0731');
    attempts.push({request,canceled:true,page:731,revision:r.revision});
  }
  const current=await read({view:'pdf-agent-ast',selector:{scope:'text',page:731}});
  const stale=read(search);
  const rejected=assert.rejects(stale,/版本已变更/);
  await tick();
  pdf.apply(id,{operation:'replaceText',pageNumber:731,target:current.items[0].editTarget,text:'Parcel 5131'});
  await rejected;
  const fresh=await read({view:'search-matches',query:'Parcel 5131'});
  assert.deepEqual(fresh.matches.map(m=>m.page),[731]);
  assert.equal((await read(search)).matches.length,1000);
  await pdf.release();
  save('interrupt',{fixture,source:sha(bytes),attempts,postEdit:fresh.matches,results:1000});
});
