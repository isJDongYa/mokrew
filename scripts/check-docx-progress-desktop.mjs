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
import { join } from 'node:path';
import { readFileSync,writeFileSync } from 'node:fs';
import { createHash } from 'node:crypto';
import { probe } from './check-docx-page-geometry-desktop.mjs';
import { getDocument } from 'pdfjs-dist/legacy/build/pdf.mjs';

export const progressFiles=['arch07-round2-4276a040387b.docx'];
const hash=b=>createHash('sha256').update(b).digest('hex');
const paper='.document-body .office-page[data-document-page]';
const dialog='.word-print-preview[open]';

export async function checkWordProgress(ctx){
 const {evaluate,until,tree,project,shot,activeDocument,host,openOffice,resize,hit,savedChecklistSamples}=ctx;
 const [name]=progressFiles;
 const test=probe(ctx,name);
 const digest=()=>hash(readFileSync(join(project,name)));
 const report={name,source:digest(),build:hash(readFileSync(join(tree,'tree-lock.json')))};
 const checkpoint=()=>test.report('progress',report);
 await resize(1620,1010);
 await evaluate(`(()=>{
   const original=window.fetch,states=window.paperStages=[];
   const originalURL=URL.createObjectURL,click=HTMLAnchorElement.prototype.click,blobs=new Map();
   URL.createObjectURL=function(blob){
     const url=originalURL.call(this,blob);
     if(blob.type==='application/pdf')blobs.set(url,blob);
     return url;
   };
   HTMLAnchorElement.prototype.click=function(){
     const blob=blobs.get(this.href);
     if(!this.download||!blob)return click.call(this);
     const reader=new FileReader(); reader.onload=()=>{window.progressOutput=String(reader.result).split(',',2)[1]};
     reader.readAsDataURL(blob);
   };
   window.fetch=async function(url,opts){
     if(url!=='/api/action'||typeof opts?.body!=='string')return original.call(this,url,opts);
     const req=JSON.parse(opts.body);
     if(req.action!=='document.preview'||req.args.view!=='word-paper-positions')return original.call(this,url,opts);
     const {revision,serial,complete,pages,environment}=req.args;
     const response=await original.call(this,url,opts);
     // A font change first retires the old projection with an empty report.
     if(!pages.length)return response;
     states.push({revision,serial,complete,environment,count:pages.length,status:document.querySelector('.word-page-status')?.textContent});
     if(!complete)await new Promise(done=>window.releasePartial=done);
     return response;
   };
 })()`);
 await openOffice(name,paper);
 const id=await activeDocument();
 const status=()=>host.runtime.dispatch('document.status',{id});
 const read=async page=>(await host.runtime.dispatch('document.preview',{id,view:'word-agent-ast',selector:{scope:'page',page,limit:100}})).content.word;
 const stages=()=>evaluate('window.paperStages');
 await until(async()=>(await stages()).length,'first paper report');
 console.log('first',await stages());
 report.first=await read(1);
 report.initial=await status();
 checkpoint();
 assert.equal(report.first.paginationComplete,false);
 assert.equal(report.first.pageCount,undefined);
 assert.equal(report.first.laidOutPages,3);
 await assert.rejects(read(30),e=>{
   report.denied={code:e.code,text:e.message,retryable:e.retryable};
   return e.code==='docx-pagination-pending'||/仍在分页/u.test(e.message);
 });
 report.requested=await evaluate(`(()=>{
   const controls=document.querySelector('.document-reading-controls:not([hidden])');
   const jump=controls.querySelector('.page-controls input[type=number]');
   const print=controls.querySelector('button[aria-label="打印预览"]');
   if(!jump||!print)return {jump:!!jump,print:!!print};
   const old=jump.value;
   jump.value='15';
   jump.dispatchEvent(new Event('change',{bubbles:true}));
   print.click();
   window.releasePartial();
   return {old,target:15};
 })()`);
 console.log('requested',report.requested);
 checkpoint();
 assert.equal(report.requested.target,15);
 await until(()=>evaluate('Boolean(document.querySelector("'+dialog+' .word-print-paper"))'),'print preview opened',30000);
 await until(async()=>(await stages()).some(e=>e.complete&&e.count>3),'full paper report');
 const pages=await test.pages('final');
 assert.equal(pages.length,30);
 assert.equal(pages[0].paginationComplete,true);
 assert.equal(pages[0].pageCount,30);
 assert.deepEqual(pages[0].items,report.first.items);
 assert.equal(pages[0].environment,report.first.environment);
 report.target=await read(15);
 report.stages=await stages();
 report.live=await evaluate(`(()=>{
    const first=document.querySelector('${paper}');
    return {resumed:first.dataset.wordResumed,stats:JSON.parse(first.dataset.wordReflow||'null'),
      current:document.querySelector('.document-reading-controls .page-controls input')?.value};
 })()`);
 console.log('resumed',report.live.current,report.live.resumed,report.live.stats?.restored);
 checkpoint();
 assert.equal(report.live.resumed,'jump');
 assert.equal(report.live.current,'15');
 assert.ok(report.live.stats.reused>0);
 await shot('progress-print-ready');
 await hit('export all sheets',dialog+' [data-word-print-export-pdf]:not(:disabled)');
 await until(()=>evaluate('typeof window.progressOutput==="string"'),'receive real print output',90000);
 const bytes=Buffer.from(await evaluate('window.progressOutput'),'base64');
 writeFileSync(join(savedChecklistSamples,'progress.pdf'),bytes);
 const check=getDocument({data:new Uint8Array(bytes),verbosity:0,isEvalSupported:false});
 try{
   const pdf=await check.promise;
   assert.equal(pdf.numPages,pages.length);
   report.printed=[];
   const compact=value=>value.replace(/\s/gu,'');
   // This is a page-boundary test. Preserve all extraction differences
   // alongside the original output, including any radical code points.
   const normalize=value=>compact(value.normalize('NFKC')).replaceAll('⻚','页');
   for(const page of pages){
     const rendered=await pdf.getPage(page.physical);
     const text=(await rendered.getTextContent()).items.map(v=>v.str).join('');
     const parts=page.items.map(v=>normalize(v.text)).filter(Boolean);
     const first=parts[0],last=parts.at(-1);
     const matches=parts.filter(v=>normalize(text).includes(v));
     const literal=page.items.map(v=>compact(v.text)).filter(Boolean);
     const different=literal.filter(item=>!compact(text).includes(item));
     report.printed.push({physical:page.physical,first,last,parts:parts.length,matched:matches.length,text,different});
     checkpoint();
     assert.equal(normalize(text),parts.join('')+'BODY/CONTROL',String(page.physical));
   }
 }finally{await check.destroy()}
 await hit('close preview',dialog+' button[aria-label="关闭"]');
 report.final=await status();report.disk=digest();report.output=hash(bytes);checkpoint();
 assert.equal(report.final.cursor,report.initial.cursor);
 assert.equal(report.final.revision,report.initial.revision);
 assert.equal(report.final.dirty,false);
 assert.equal(report.disk,report.source);
}

export async function checkWordParallelOutput(ctx){
 const {evaluate,until,tree,project,shot,activeDocument,host,hit,savedChecklistSamples}=ctx;
 const {localDocxDriver}=await import('./check-docx-visual-desktop.mjs');
 const {unzipSync,strFromU8}=await import('fflate');
 const [name]=progressFiles,test=probe(ctx,name),d=localDocxDriver(ctx);
 const raw=()=>readFileSync(join(project,name));
 const report={name,source:hash(raw()),build:hash(readFileSync(join(tree,'tree-lock.json'))),events:[]};
 const record=()=>test.report('parallel',report);
 const id='word:para:E0000000',key=paper+' p[data-paragraph="'+id+'"]';
 await test.open();
 const state=async(label)=>{
   const value=await d.status();
   const {text}=await test.read({scope:'paragraph',id});
   const event={label,text,id:value.id,path:value.path,cursor:value.cursor,revision:value.revision,history:value.historyNode,binding:value.binding,savedNode:value.savedNode,
     ast:value.astRevision,dirty:value.dirty,disk:hash(raw())};
   report.events.push(event);record();return event;
 };
 const initial=await state('initial');
 assert.equal(initial.text,'ALPHA 417');
 const first='ALPHA 417 OPEN',next='ALPHA 417 SAVED';
 const edit=(from,to)=>test.edit({kind:'word.editTextSelection',paragraphId:id,startOffset:initial.text.length,endOffset:from.length,
   text:to.slice(initial.text.length)});
 await edit(initial.text,first);
 await d.expect(key,first);
 const changed=await state('source');
 assert.ok(changed.dirty&&changed.disk===report.source);
 await d.history('撤销');await d.expect(key,initial.text);
 assert.equal((await state('undo')).cursor,initial.cursor);
 await d.history('重做');await d.expect(key,first);
 const pinned=await state('pinned');
 await evaluate(`(()=>{
   const original=window.fetch,download=HTMLAnchorElement.prototype.click,url=URL.createObjectURL,reports=window.outputs={},pdfs=new Map();
   URL.createObjectURL=function(blob){
     const id=url.call(this,blob);if(blob.type==='application/pdf')pdfs.set(id,blob);return id;
   };
   HTMLAnchorElement.prototype.click=function(){
     if(!this.download||!pdfs.has(this.href))return download.call(this);
     reports.name=this.download;
     const reader=new FileReader();
     reader.onload=()=>{reports.data=String(reader.result).split(',',2)[1]};
     reader.readAsDataURL(pdfs.get(this.href));
   };
   window.fetch=async function(url,opts){
     if(url!=='/api/action'||typeof opts?.body!=='string')return original.call(this,url,opts);
     const {action,args}=JSON.parse(opts.body);
     if(action!=='document.preview'||args.view!=='word-print-pdf')return original.call(this,url,opts);
     if(!reports.pin){
       reports.pin={id:args.id,revision:args.revision,count:args.plan.length};
       reports.attempts=[];
       await new Promise(done=>reports.release=done);
     }
     const reply=await original.call(this,url,opts);
     reports.attempts.push({status:reply.status,revision:args.revision,bytes:args.base64.length,count:args.plan.length});
     reports.status=reply.status;
     if(!reply.ok)reports.error=await reply.clone().text();
     return reply;
   };
   reports.restore=()=>{reports.release?.();URL.createObjectURL=url;HTMLAnchorElement.prototype.click=download;window.fetch=original};
 })()`);
 try{
   await hit('open print preview','.document-ribbon button[aria-label="打印预览"]:enabled, .office-quick-actions button[aria-label="打印预览"]:enabled');
   await until(()=>evaluate('Boolean(document.querySelector("'+dialog+' .word-print-paper"))'),'paper preview');
   await shot('parallel-preview');
   await hit('create print PDF',dialog+' [data-word-print-export-pdf]:not(:disabled)');
   report.pin=await until(()=>evaluate('outputs.pin'),'print before packaging',60000);
   assert.equal(report.pin.revision,pinned.revision);
   assert.equal(report.pin.id,pinned.id);
   const documentId=await activeDocument();
   await host.runtime.dispatch('document.save',{id:documentId,revision:pinned.revision});
   const saved=await state('ordinary-save');
   assert.equal(saved.history,pinned.history);
   assert.ok(!saved.dirty&&saved.disk!==report.source);
   assert.equal(saved.path,initial.path);
   assert.equal(saved.cursor,pinned.cursor);
   const ordinary=raw();
   writeFileSync(join(savedChecklistSamples,'ordinary.docx'),ordinary);
   assert.ok(strFromU8(unzipSync(ordinary)['word/document.xml']).includes(' OPEN'));
   await evaluate('outputs.release()');
   await until(()=>evaluate('outputs.status===200'),'finish packaging',20000).catch(async e=>{
     report.attempts=await evaluate('outputs.attempts');report.error=await evaluate('outputs.error');record();throw e;
   });
   report.attempts=await evaluate('outputs.attempts');
   assert.deepEqual(report.attempts.map(t=>t.revision),[pinned.revision,saved.revision]);
   assert.equal(report.attempts[0].bytes,report.attempts[1].bytes);
   assert.equal(saved.history,saved.savedNode);
   await until(()=>evaluate('Boolean(outputs.data)'),'download ready',30000);
   report.download=await evaluate('outputs.name');
   const bytes=Buffer.from(await evaluate('outputs.data'),'base64');
   report.printHash=hash(bytes);
   writeFileSync(join(savedChecklistSamples,'parallel.pdf'),bytes);
   assert.notEqual(report.printHash,saved.disk);
   assert.match(report.download,/\.pdf$/iu);
   const check=getDocument({data:new Uint8Array(bytes),verbosity:0,isEvalSupported:false});
   try{
     const pdf=await check.promise;
     report.count=pdf.numPages;
     assert.equal(report.count,report.pin.count);
     const sheet=await pdf.getPage(1);
     report.start=(await sheet.getTextContent()).items.map(v=>v.str).join('').slice(0,136);
     assert.match(report.start.replace(/\s/gu,''),/ALPHA417OPEN/u);
   }finally{await check.destroy()}
   await hit('close preview',dialog+' button[aria-label="关闭"]');
   const completed=await state('after-print');
   assert.deepEqual(completed,{...saved,label:'after-print'});
   await d.history('撤销');await d.expect(key,initial.text);
   assert.equal((await state('undo-after-save')).cursor,initial.cursor);
   await d.history('重做');await d.expect(key,first);
   assert.equal((await state('redo-after-save')).history,pinned.history);
   await edit(first,next);await d.expect(key,next);await state('newer');
   await d.history('撤销');await d.expect(key,first);
   await d.history('重做');await d.expect(key,next);
   await test.reopen();
   const final=await state('reopened');
   assert.equal(final.text,next);
   assert.equal(final.path,initial.path);
   assert.notEqual(final.disk,saved.disk);
   await shot('parallel-reopened');
   assert.equal(hash(readFileSync(join(savedChecklistSamples,'parallel.pdf'))),report.printHash);
   record();
 }finally{await evaluate('outputs.restore()')}
 ctx.passed('DOCX-07-SV-02');
}
