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
import {createHash} from 'node:crypto';
import {tool,owner,page,action} from './check-pdf-core-metrics-desktop.mjs';
import {source,targets,material} from './pdf-core-shaping-inputs.mjs';

export const pdfCoreShapingFixtures=[source];
const ribbon='.document-ribbon:not([hidden])';
const picker='.path-picker[open]';
const dialog='.pdf-embedded-font[open]';
const sha=data=>createHash('sha256').update(data).digest('hex');

export async function checkPdfCoreShapingDesktop(ctx){
  const {project,resize,openOffice,hit,until,ui,shot,evaluate,valueOf,saveDocument,reopenSavedOffice,activeDocument,
    host,workspace,firstChat,savedChecklistSamples}=ctx;
  const dest=savedChecklistSamples??project,path=join(project,source);
  await resize(1500,940);
  await owner(ctx);
  for(const t of targets)writeFileSync(join(project,t.file),material(t),{flag:'wx'});
  await openOffice(source,page(1));
  const read=async()=>(await tool(ctx,'document_read',{id:await activeDocument(),pdf:{scope:'text',page:1,glyphDetails:true}})).content.items[0];
  const selector='.pdf-stage[data-page="1"] .pdf-text span';
  const select=(text,start=0,end=text.length,modify=false)=>until(()=>evaluate(`(()=>{
    const span=[...document.querySelectorAll(${JSON.stringify(selector)})].find(s=>s.textContent===${JSON.stringify(text)});
    if(!span?.firstChild || (${modify}&&!span.hasAttribute('data-office-pdf-text')))return;
    const range=document.createRange();range.setStart(span.firstChild,${start});range.setEnd(span.firstChild,${end});
    const s=getSelection();s.removeAllRanges();s.addRange(range);
    const r=range.getBoundingClientRect();
    if(${modify}){
      span.dispatchEvent(new PointerEvent('pointerup',{bubbles:true,button:0,clientX:r.left+3,clientY:r.top+r.height/2}));
      return true;
    }
    const clipboardData=new DataTransfer();
    const event=new ClipboardEvent('copy',{bubbles:true,cancelable:true,clipboardData});
    span.dispatchEvent(event);
    s.removeAllRanges();
    return {text:clipboardData.getData('text/plain'),handled:event.defaultPrevented,dir:getComputedStyle(span).direction};
  })()`),'select live text '+text,16000);
  const results=[];
  for(const t of targets){
    const id=await activeDocument();
    const before=readFileSync(path);
    const old=await read();
    await hit('enter the native editor',action('编辑')+'.document-mode');
    await hit('edit text on the page',ribbon+' [role=tab][aria-label="编辑"]');
    await select(old.text,0,old.text.length,true);
    await hit('pick an editable typeface',ribbon+' '+action('用替换字体编辑')+':enabled');
    await until(()=>evaluate('Boolean('+ui(picker+' .path-picker-list[aria-busy=false]')+')'),'open font picker');
    const font=join(project,t.file);
    await evaluate(`(()=>{const form=${ui(picker+' .path-picker-toolbar')};form.querySelector('input').value=${JSON.stringify(font)};form.requestSubmit()})()`);
    await until(()=>evaluate('Boolean('+ui(picker+' .path-picker-row[aria-selected=true][data-path='+JSON.stringify(font)+']')+')'),'select '+t.file);
    await hit('verify embedding rights',picker+' '+action('确认')+':enabled');
    await until(()=>evaluate('Boolean('+ui(dialog+' textarea')+')'),'open text measurement preview');
    await valueOf(dialog+' textarea',t.text);
    await evaluate(ui(dialog+' textarea')+'.dispatchEvent(new InputEvent("input",{bubbles:true}))');
    const button=dialog+' '+action('应用替换字体')+':enabled';
    await until(()=>evaluate('Boolean('+ui(button)+')'),'replacement fits '+t.key,16000);
    assert.equal((await read()).text,old.text);
    await shot('pdf-shaping-preview-'+t.key);
    await hit('commit through the AST editor',button);
    await until(async()=>(await read()).text===t.text,'read new text before saving');
    const current=await read();
    assert.deepEqual(current.clusters.map(c=>[c.start,c.end]),t.ranges);
    assert.equal(sha(readFileSync(path)),sha(before));
    for(const direction of ['undo','redo']){
      await host.runtime.dispatch('document.command',{id,workspace:workspace.id,session:firstChat.id,direction});
      assert.equal((await read()).text,direction==='undo'?old.text:t.text);
    }
    await saveDocument();
    const bytes=readFileSync(path);
    assert.ok(bytes.subarray(0,before.length).equals(before));
    writeFileSync(join(dest,t.key+'.pdf'),bytes);
    await reopenSavedOffice(source,page(1));
    const reopened=await read();
    assert.equal(reopened.text,t.text);
    assert.deepEqual(reopened.clusters,current.clusters);
    const full=await select(t.text),[start,end,expected]=t.select,part=await select(t.text,start,end);
    assert.ok(full.handled&&part.handled);
    assert.equal(full.text,t.text);assert.equal(part.text,expected);
    assert.equal(full.dir,t.key==='arabic'?'rtl':'ltr');
    await shot('pdf-shaping-reopened-'+t.key);
    results.push({key:t.key,full,part,old:old.text,changed:current.text,clusters:current.clusters,before:sha(before),sha:sha(bytes),font:t.sha});
    writeFileSync(join(dest,'shaping.json'),JSON.stringify(results,null,2));
    console.log('PDF-K-098 verified desktop copy, partial cluster, AST and reopen',t.key);
  }
}
