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
import {join} from 'node:path';
import {pathToFileURL} from 'node:url';
import {readFileSync,writeFileSync} from 'node:fs';
import {createHash} from 'node:crypto';
import {getDocument} from 'pdfjs-dist/legacy/build/pdf.mjs';
import {strFromU8,unzipSync} from 'fflate';
import {flowFixtures} from './check-docx-flow-desktop.mjs';
import {collectWordPrint} from './check-docx-print-parity-desktop.mjs';

export const paperInputs=flowFixtures;
const hash=b=>createHash('sha256').update(b).digest('hex');
const paper='.document-body .office-page[data-document-page]';
const dialog='.word-print-preview[open]';
const compact=s=>s.replace(/\s+/gu,'');

function observePaper(){
  const send=window.fetch;
  const entries=window.paperPhases=[];
  window.fetch=async function(url,options){
    if(url!=='/api/action'||typeof options?.body!=='string')return send.call(this,url,options);
    const {args,action}=JSON.parse(options.body);
    if(action!=='document.preview'||args.view!=='word-paper-positions'||!args.pages.length)return send.call(this,url,options);
    const {serial,environment,complete,revision,pages}=args;
    const page=document.querySelector('.document-body .office-page[data-document-page]');
    const text=page?.querySelector('p[data-paragraph]');
    const row={serial,revision,environment,complete,count:pages.length,first:pages[0],last:pages.at(-1),at:performance.now(),
      resumed:page?.dataset.wordResumed,bodyWidth:text?.getBoundingClientRect().width,
      status:document.querySelector('.word-page-status')?.textContent,fonts:document.fonts.status};
    const reply=await send.call(this,url,options);
    row.response=reply.status;entries.push(row);
    if(!complete&&!window.firstSeen){
      window.firstSeen=true;
      await new Promise(done=>window.releaseFirst=done);
    }
    return reply;
  };
}
export async function checkPaperCauses(ctx){
  const {host,openOffice,tree,project,resize,savedChecklistSamples:out,activeDocument,shot,until,evaluate,hit}=ctx;
  const name=paperInputs[0],mode=process.env.MOKREW_DOCX_SCENARIO;
  const path=join(project,name),raw=readFileSync(path);
  const {createDocxDocumentSession:open}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js')));
  const doc=open(name,raw),w=doc.ast().word;
  const blocks=w.blocks.map(p=>p.text);
  const data={name,mode,source:hash(raw),build:hash(readFileSync(join(tree,'tree-lock.json'))),count:blocks.length};
  const checkpoint=()=>writeFileSync(join(out,'paper.json'),JSON.stringify(data,null,2));
  const note='Secure upper gate at sunrise.';
  if(mode!=='paperBase'){
    const command=mode==='paperNote'?{kind:'word.insertNote',noteType:'footnote',text:note,paragraphId:w.blocks[2].id,offset:blocks[2].length}
      :{kind:'word.setSectionLayout',sectionId:w.sections[0].id,columns:{count:1,spacing:36,items:[{width:163,spacing:0}]}};
    doc.apply(command);data.command=command;
    assert.ok(doc.undo());assert.deepEqual(doc.ast().word.blocks.map(p=>p.text),blocks);
    assert.ok(doc.redo());writeFileSync(path,doc.serialize());
  }
  doc.close();
  const bytes=readFileSync(path),cold=open(name,bytes),word=cold.ast().word;
  data.input=hash(bytes);data.layout=word.sections[0].pageLayout;data.notes=word.footnotes?.length??0;
  assert.equal(data.notes,mode==='paperNote'?1:0);
  if(mode==='paperWidth')assert.equal(data.layout.columns.items[0].width,163);
  assert.deepEqual(word.blocks.map(p=>p.text),blocks);
  cold.close();
  writeFileSync(join(out,'sample.docx'),bytes);
  const xml=strFromU8(unzipSync(raw)['word/document.xml']);
  const lines=[...xml.matchAll(/<w:t\b[^>]*>([^<]*)<\/w:t>/gu)].map(m=>compact(m[1]));
  assert.equal(lines.length,4140);data.sequence=hash(lines.join(' '));checkpoint();
  await resize(1560,980);
  await evaluate('('+observePaper.toString()+')()');
  await evaluate('('+collectWordPrint.toString()+')()');
  await openOffice(name,paper);
  const id=await activeDocument(),status=()=>host.runtime.dispatch('document.status',{id});
  const read=async page=>(await host.runtime.dispatch('document.preview',{id,view:'word-agent-ast',selector:{scope:'page',page,limit:100}})).content.word;
  const stages=()=>evaluate('window.paperPhases');
  const initial=await status();
  await until(async()=> (await stages()).length,'first paper positions',60000);
  try{
    data.first=await read(1);
    data.stages=await stages();checkpoint();
    console.log('first',data.stages[0].count,data.first.paginationComplete);
    await shot('first-paper');
  }finally{await evaluate('window.releaseFirst?.()')}
  await until(async()=> (await stages()).some(v=>v.complete),'automatic full pagination',120000);
  data.stages=await stages();checkpoint();
  const final=await read(1);
  assert.equal(final.paginationComplete,true);
  data.last=await read(final.pageCount);data.total=final.pageCount;
  assert.ok(data.last.items.some(i=>JSON.stringify(i).includes('4000')));
  assert.deepEqual(final.items,data.first.items);
  console.log('full',final.pageCount,data.stages.map(t=>[t.count,t.resumed,t.bodyWidth]));
  await shot('idle-paper');
  await hit('preview every page','.document-reading-controls:not([hidden]) button[aria-label="打印预览"]');
  const ready=dialog+' [data-word-print-export-pdf]:enabled';
  await until(()=>evaluate('Boolean(document.querySelector('+JSON.stringify(ready)+'))'),'complete print plan',120000);
  data.plan=await evaluate(`Array.from(document.querySelectorAll('${dialog} .word-print-sheets .word-print-sheet > .word-print-paper'),s=>({
    number:s.dataset.wordPrintPage,text:s.textContent
  }))`);
  checkpoint();
  assert.equal(data.plan.length,data.total);
  await shot('print-complete');
  await hit('save actual output',ready);
  const output=Buffer.from(await until(()=>evaluate('window.parityPDF'),'download all pages',180000),'base64');
  writeFileSync(join(out,'paper.pdf'),output);data.output=hash(output);
  const job=getDocument({data:new Uint8Array(output),verbosity:0,isEvalSupported:false});
  data.rendered=[];
  try{
    const pdf=await job.promise;
    assert.equal(pdf.numPages,data.total);
    for(let i=1;i<=pdf.numPages;i++){
      const page=await pdf.getPage(i);
      const text=(await page.getTextContent()).items.map(t=>t.str).join('');
      data.rendered.push(compact(text));
      page.cleanup();
    }
  }finally{await job.destroy()}
  const end=await status();
  assert.equal(end.cursor,initial.cursor);assert.equal(end.revision,initial.revision);assert.equal(end.dirty,false);
  assert.equal(hash(readFileSync(path)),data.input);
  checkpoint();
  let marker='';
  if(data.notes){
    marker=compact(note);
    assert.ok(data.rendered.some(line=>line.includes(marker)));
  }
  const text=data.rendered.join('');
  let position=0;
  for(const [index,line]of lines.entries()){
    position=text.indexOf(line,position);
    assert.notEqual(position,-1,'row '+(index+1)+' '+line);
    position+=line.length;
  }
  assert.equal((text.match(/FLOW\d{4}/gu)??[]).length,4000);
  data.verified=lines.length;checkpoint();
  ctx.passed('DOCX same-source pagination '+mode);
}
