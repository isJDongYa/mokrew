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
import {join} from 'node:path';
import {probe} from './check-docx-page-geometry-desktop.mjs';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';
import {assertTestCopy} from './check-docx-t021-desktop.mjs';

export const crossPageFiles=['docx-03-repeated-table-headers.docx'];

function points(){
  const blocks=[...document.querySelectorAll('.document-body .office-page p[data-paragraph]')];
  const first=blocks.find(p=>p.textContent==='Top line');
  const last=blocks.find(p=>p.textContent==='12345678');
  first.closest('.office-page').scrollIntoView({block:'start',behavior:'instant'});
  const at=(p,offset)=>{
    const walker=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);
    let node=walker.nextNode();
    while(node&&offset>=node.length){offset-=node.length;node=walker.nextNode()}
    if(!node)throw new Error('missing glyph '+p.dataset.paragraph);
    const range=new Range();range.setStart(node,offset);range.setEnd(node,offset+1);
    const box=range.getBoundingClientRect();
    const x=box.left+box.width*.13,y=box.top+box.height/2;
    if(!p.contains(document.elementFromPoint(x,y)))throw new Error('obscured '+p.dataset.paragraph);
    return {point:{x,y},page:Number(p.closest('.office-page').dataset.documentPage),id:p.dataset.paragraph};
  };
  return [at(first,4),at(last,4)];
}

export async function checkCrossPageSelection(ctx){
  const {evaluate,tree,project,until,call,shot,passed,mouseClick}=ctx;
  const [name]=crossPageFiles;
  const test=probe(ctx,name),d=localDocxDriver(ctx),copy=assertTestCopy(project,name);
  const report={name,build:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(),source:copy.hash,stages:[]};
  const p=(n,t,props='')=>'<w:p w14:paraId="BA00000'+n+'"><w:pPr>'+props+'</w:pPr><w:r><w:t>'+t+'</w:t></w:r></w:p>';
  const body=p(1,'Top line')+p(2,'Other page','<w:pageBreakBefore/>')+
    '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="5100"/></w:tblGrid><w:tr><w:tc>'+p(3,'12345678')+
    '</w:tc></w:tr></w:tbl>'+p(4,'Bottom')+
    '<w:sectPr><w:pgSz w:w="6400" w:h="3850"/><w:pgMar w:left="400" w:right="400" w:top="350" w:bottom="350" w:header="100" w:footer="100"/></w:sectPr>';
  test.prepare(xml=>xml.replace(/<w:body>[\s\S]*?<\/w:body>/u,'<w:body>'+body+'</w:body>'));
  report.input=copy.check();
  await test.open();
  const drag=async()=>{
    const [a,b]=await evaluate('('+points.toString()+')()');
    assert.deepEqual([a.page,b.page],[1,2]);
    const mouse=(type,p,buttons)=>call('Input.dispatchMouseEvent',{type,...p,button:'left',buttons,clickCount:1});
    await mouse('mousePressed',a.point,1);
    for(let n=1;n<=12;n++)await mouse('mouseMoved',{x:a.point.x+(b.point.x-a.point.x)*n/12,y:a.point.y+(b.point.y-a.point.y)*n/12},1);
    await mouse('mouseReleased',b.point,0);
    report.from=a;report.to=b;
  };
  const current=async(label,bold)=>{
    const result=await until(async()=>{
      const data=await test.read({scope:'selection'}).catch(()=>undefined);
      return data?.items.length===3&&data;
    },'published selection '+label).catch(async e=>{
      console.log(await evaluate('getSelection().toString()'),await test.read({scope:'selection'}).catch(e=>e.message));
      throw e;
    });
    const copied=await evaluate(`(()=>{
      const data=new DataTransfer();
      const e=new ClipboardEvent('copy',{clipboardData:data,bubbles:true,cancelable:true});
      document.querySelector('.document-body').dispatchEvent(e);
      return {plain:data.getData('text/plain'),prevented:e.defaultPrevented};
    })()`);
    const paragraphs=await Promise.all(result.items.map(i=>test.read({scope:'paragraph',id:i.paragraphId})));
    const ranges=paragraphs.map(p=>p.runs.flatMap(r=>Array(r.text.length).fill(!!r.bold)));
    const {cursor,revision}=await d.status();
    const value={label,cursor,revision,result,copied,ranges};
    report.stages.push(value);test.report('cross-page',report);
    assert.ok(copied.prevented);
    assert.equal(copied.plain,'line\nOther page\n1234');
    assert.equal(result.items.map(i=>i.text).join('\n'),copied.plain);
    assert.deepEqual(result.start,{paragraphId:report.from.id,offset:4});
    assert.deepEqual(result.end,{paragraphId:report.to.id,offset:4});
    assert.deepEqual(result.items.map(i=>i.physical),[1,2,2]);
    assert.equal(result.items[0].cellId,undefined);
    assert.ok(result.items[2].cellId);
    const flags=(n,value)=>Array(n).fill(value);
    assert.deepEqual(ranges,[[...flags(4,false),...flags(4,bold)],flags(10,bold),[...flags(4,bold),...flags(4,false)]]);
    return value;
  };
  await test.pages('cross-initial');
  await drag();
  const first=await current('drag',false);
  await shot('cross-table-drag');
  await mouseClick('.document-ribbon button[aria-label="加粗"]:enabled');
  const wait=cursor=>until(async()=>(await d.status()).cursor===cursor,'history '+cursor);
  await wait(first.cursor+1);await current('bold',true);
  await d.history('撤销');
  await wait(first.cursor);await current('undo',false);
  await shot('cross-table-undo');
  await d.history('重做');
  await wait(first.cursor+1);await current('redo',true);
  await test.reopen();
  report.saved=copy.check();
  assert.notEqual(report.saved,report.input);
  await test.pages('cross-reading');
  await drag();
  report.reading=await until(async()=>{
    const range=await test.read({scope:'selection'}).catch(()=>undefined);
    return range?.items.length===3 && range;
  },'fresh multi-page range while reading');
  assert.equal(report.reading.items.map(item=>item.text).join('\n'),'line\nOther page\n1234');
  assert.deepEqual(report.reading.items.map(item=>item.physical),[1,2,2]);
  test.report('cross-page',report);
  await shot('cross-table-reading');
  await mouseClick('button.document-mode[aria-label="编辑"]');
  await d.observe('.document-body[data-word-paper-editor]');
  await test.pages('cross-cold');
  // The reopened editor can restore a paragraph selection. Start the new
  // drag outside it so the browser does not drag the selected text itself.
  await d.clickGlyph('.document-body p[data-paragraph="word:para:BA000004"]',2);
  await until(async()=>(await d.cursor())?.id==='word:para:BA000004','collapsed before fresh drag');
  await drag();await current('reopen',true);
  await shot('cross-table-reopened');
  passed('DOCX-07-OUT-01');
}
