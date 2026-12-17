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
