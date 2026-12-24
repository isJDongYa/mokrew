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
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {getDocument,OPS} from 'pdfjs-dist/legacy/build/pdf.mjs';
import {sample} from './check-docx-paragraph-geometry-desktop.mjs';
import {collectWordPrint,checkPrintedSheets} from './check-docx-print-parity-desktop.mjs';

export const targetFiles=['arch07-heading-print-64f698efabea.docx'];
function holdPrintResult(){
  const send=window.fetch;
  const queue=window.headingProof={};
  window.fetch=async function(url,opts){
    if(url!=='/api/action'||typeof opts?.body!=='string')return send.call(this,url,opts);
    const {action,args}=JSON.parse(opts.body);
    if(action!=='document.preview'||args.view!=='word-print-pdf')return send.call(this,url,opts);
    const result=await send.call(this,url,opts);
    queue.ready={revision:args.revision,id:args.id,count:args.plan.length,status:result.status};
    await new Promise(resolve=>queue.finish=resolve);
    window.fetch=send;
    return result;
  };
}

const paper='.document-body .office-page[data-document-page]';
const print='.word-print-preview[open]';
const sheets=print+' .word-print-sheets .word-print-sheet > .word-print-paper';
const enabled=print+' [data-word-print-export-pdf]:enabled';
function measure(selector){
  return Array.from(document.querySelectorAll(selector),node=>{
    const page=node.getBoundingClientRect();
    const width=parseFloat(node.style.inlineSize)||node.offsetWidth;
    const scale=width/page.width,lines=new Map();
    const reader=document.createTreeWalker(node,NodeFilter.SHOW_TEXT);
    while(reader.nextNode()){
      const text=reader.currentNode;
      for(const m of text.data.matchAll(/Q\d{4}/gu)){
        const range=new Range();range.setStart(text,m.index);range.setEnd(text,m.index+5);
        const r=range.getBoundingClientRect();if(!r.width)continue;
        const y=Math.round((r.top-page.top)*scale);
        if(!lines.has(y))lines.set(y,[]);
        lines.get(y).push(m[0]);
      }
    }
    const images=Array.from(node.querySelectorAll('img'),img=>{
      const r=img.getBoundingClientRect();
      return [img.naturalWidth,img.naturalHeight,...[r.left-page.left,r.top-page.top,r.width,r.height].map(n=>Math.round(n*scale))];
    });
    return {width,header:node.querySelector('header')?.textContent,lines:[...lines.values()],images};
  });
}
export async function checkPrintTargets(ctx){
  const {until,evaluate,hit,shot,valueOf,savedChecklistSamples:out}=ctx;
  const {test,d,start,capture,reopen}=sample(ctx,targetFiles[0],'print-targets');
  await evaluate('('+collectWordPrint.toString()+')()');
  await start();
  const inspect=selector=>evaluate('('+measure.toString()+')('+JSON.stringify(selector)+')');
  const screen=()=>inspect(paper);
  const ready=()=>until(()=>evaluate('Boolean(document.querySelector('+JSON.stringify(enabled)+'))'),'ready to export pages');
  const title='word:para:7F000000',query=paper+' p[data-paragraph="'+title+'"]';
  const waitText=label=>until(()=>evaluate('document.querySelector('+JSON.stringify(query)+')?.textContent.includes('+JSON.stringify(label)+')'),'paint heading '+label);
  const open=async()=>{
    await hit('open print for the editable document','.document-ribbon:not([hidden]) button[aria-label="打印预览"]');
    await ready();
  };
  const close=async()=>{
    await hit('return to the same selection',print+' button[aria-label="关闭"]');
    await until(()=>evaluate('!document.querySelector('+JSON.stringify(print)+')'),'close print preview');
  };
  const exportPages=async label=>{
    const layout=await inspect(sheets);
    const pdf=await checkPrintedSheets(ctx,label,{},layout.map((_,i)=>[i+1]));
    const file=readFileSync(join(out,label+'.pdf'));
    const job=getDocument({data:new Uint8Array(file),verbosity:0,isEvalSupported:false});
    try{
      const doc=await job.promise;
      for(const item of pdf.items){
        const ops=await (await doc.getPage(item.page)).getOperatorList();
        item.pictures=ops.fnArray.filter(n=>[OPS.paintImageXObject,OPS.paintInlineImageXObject].includes(n)).length;
        item.lines=[...new Set(item.text.map(t=>t.y))].flatMap(y=>{
          const row=item.text.filter(t=>t.y===y).map(t=>t.s).join('');
          const codes=row.match(/Q\d{4}/gu);return codes?[codes]:[];
        });
      }
    }finally{await job.destroy()}
    await capture(label,{layout,pdf});
    for(const [i,x]of pdf.items.entries()){
      assert.deepEqual(x.lines,layout[i].lines);
      assert.equal(x.pictures,layout[i].images.length);
      assert.ok(x.text.map(t=>t.s).join('').replaceAll(' ','').includes(layout[i].header.replaceAll(' ','')));
    }
    return layout;
  };
  const live=await until(async()=>{const rows=await screen();return rows.length===2&&rows.every(v=>v.images[0]?.[0]===80)&&rows},'both numbered pages with pictures');
  await capture('screen',{live});console.log('screen',live.map(r=>[r.header,r.lines.length,r.images]));
  assert.deepEqual(live.map(x=>x.header),['Report / River intake','Report / West outlet']);
  const select=await d.select(query,query,1,6);assert.equal(select,'iver ');
  await shot('controller-selection');
  await open();
  const match=await exportPages('same-paper');
  assert.deepEqual(match,live);
  await valueOf(print+' [data-word-print-size]','A5');
  await until(async()=> (await inspect(sheets)).length>2,'reflow for smaller paper');
  await ready();
  const narrow=await exportPages('a5-paper');
  assert.ok(narrow.length>2&&narrow[0].lines.length>live[0].lines.length/2);
  assert.notDeepEqual(narrow[0].lines[0],live[0].lines[0]);
  assert.deepEqual(await screen(),live);
  await close();
  const selected=await evaluate('getSelection().toString()');assert.equal(selected,select);
  const newer='East intake';
  await open();
  const oldStatus=await d.status();
  await evaluate('window.parityPDF=null;('+holdPrintResult.toString()+')()');
  await hit('freeze output of the original header',enabled);
  const pin=await until(()=>evaluate('window.headingProof.ready'),'wait for pinned print result');
  assert.equal(pin.revision,oldStatus.revision);assert.equal(pin.status,200);
  try{
    await test.edit({kind:'word.editTextSelection',paragraphId:title,startOffset:0,endOffset:12,text:newer});
    assert.ok((await d.status()).revision>pin.revision);
  }finally{await evaluate('window.headingProof.finish()')}
  const pinned=Buffer.from(await until(()=>evaluate('window.parityPDF'),'deliver the frozen PDF'),'base64');
  writeFileSync(join(out,'pinned.pdf'),pinned);
  const task=getDocument({data:new Uint8Array(pinned),verbosity:0,isEvalSupported:false});
  try{
    const doc=await task.promise;
    const page=await doc.getPage(1),text=(await page.getTextContent()).items.map(t=>t.str).join('').replaceAll(' ','');
    assert.ok(text.includes('Report/Riverintake')&&!text.includes('Eastintake'));
    await capture('pinned',{pin,text});
  }finally{await task.destroy()}
  await close();
  await waitText(newer);
  await test.history('撤销');await waitText('River intake');
  await test.history('重做');await waitText(newer);
  await capture('reapplied',{selected,live:await screen()});
  await open();
  const after=await exportPages('new-heading');
  assert.equal(after[0].header,'Report / '+newer);
  await close();
  await reopen();
  await waitText(newer);
  await capture('cold',{live:await screen()});
  ctx.passed('DOCX page-specific running headings, isolated print paper and selection');
}
