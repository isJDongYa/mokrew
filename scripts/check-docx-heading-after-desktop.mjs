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
import {strFromU8} from 'fflate';
import {setup} from './check-docx-region-transfer-desktop.mjs';
import {paperHeadingTreeFixtures} from './check-docx-visual-desktop.mjs';
import {probe} from './check-docx-page-geometry-desktop.mjs';
export const afterFixtures=[paperHeadingTreeFixtures[0]];
const key=id=>'.word-heading-tree [data-word-heading="'+id+'"]';
const row=id=>'.word-heading-row:has([data-word-heading="'+id+'"])';
const texts=doc=>doc.blocks.map(p=>[p.type,p.text,p.styleId,p.outlineLevel]);
export async function checkHeadingAfter(context) {
  const {evaluate,mousePoint,call,mouseClick,until,shot,passed}=context;
  const name=afterFixtures[0],d=await setup(context,name,'heading-after');
  const {read}=probe(context,name);
  const child='Record the reading',left='Check the tide board',right='Issue access permit';
  const original=d.original,originalOrder=texts(original);
  const a=original.blocks.findIndex(p=>p.text===left),b=original.blocks.findIndex(p=>p.text===right);
  assert.ok(a>0&&b>a&&original.blocks[b].outlineLevel===original.blocks[a].outlineLevel);
  const after=originalOrder.slice(0,a).concat(originalOrder.slice(b),originalOrder.slice(a,b));
  const heading=(w,label)=>w.outline.find(h=>h.text===label).paragraphId;
  const source=heading(original,left),target=heading(original,right);
  await mouseClick('[role=tab][aria-label="视图"]');
  await mouseClick('.document-ribbon:not([hidden]) button[aria-label="导航窗格"]');
  await d.observe(key(source));
  const outline=()=>evaluate('Array.from(document.querySelectorAll(".word-heading-tree [data-word-heading]"),n=>n.dataset.wordHeading)');
  const verify=async (label,expected,live=true)=>{
    const w=await d.word();
    assert.deepEqual(texts(w),expected);
    const entries=w.outline.map(h=>h.paragraphId);
    const labels=original.outline.map(h=>h.text);
    assert.deepEqual(w.outline.map(h=>h.text),expected.map(p=>p[1]?.trim()).filter(t=>labels.includes(t)));
    assert.equal(entries.length,labels.length);
    if(live) await until(async()=>JSON.stringify(await outline())===JSON.stringify(entries),'navigation tree order matches all heading levels');
    const paragraph=w.blocks.find(p=>p.text===child);
    assert.equal((await read({scope:'paragraph',id:paragraph.id})).text,child);
    await d.step(label,{entries,order:w.blocks.slice(a).map(p=>p.text)});
  };
  await verify('before',originalOrder);
  const from=await mousePoint(row(source)+' .word-heading-grip');
  const to=await evaluate('('+function(selector){
    const r=document.querySelector(selector).getBoundingClientRect();
    return {x:r.left+r.width/2,y:r.bottom-3};
  }+')('+JSON.stringify(row(target))+')');
  const mouse=(type,point,buttons)=>call('Input.dispatchMouseEvent',{type,...point,button:'left',buttons,clickCount:1});
  await mouse('mousePressed',from,1);
  try {
    await mouse('mouseMoved',to,1);
    await d.observe(row(target)+'[data-word-heading-drop=after]');
    await shot('heading-after-target');
  } finally {await mouse('mouseReleased',to,0)}
  const confirm='.word-heading-move-dialog[open] button[aria-label="确认"]';
  await d.observe(confirm);
  await mouseClick(confirm);
  await d.count(1);
  await verify('after',after);
  const jump=async (w,suffix='')=>{
    const id=heading(w,child);
    await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)))');
    const hit=await evaluate('('+function(selector) {
      const button=document.querySelector(selector),r=button.getBoundingClientRect();
      const text=button.lastChild;
      const range=new Range();
      range.selectNodeContents(text);
      const box=range.getBoundingClientRect();
      return {w:r.width,h:r.height,x:r.x,y:r.y,owner:button.parentElement.className,display:getComputedStyle(button).display,
        width:Math.min(r.right,box.right)-Math.max(r.left,box.left),title:text.textContent,
        hidden:!!button.closest('[hidden]'),front:document.elementFromPoint(r.left+r.width/2,r.top+r.height/2)?.className};
    }+')('+JSON.stringify(key(id))+')');
    await d.step('target child',hit);
    assert.equal(hit.title,child);
    assert.ok(!hit.hidden&&hit.width>35&&hit.w>hit.width,'the heading label is visible beside its page number');
    await shot('heading-after-moved'+suffix);
    await mouseClick(key(id));
    const visible=()=>evaluate('('+function(id) {
      const p=document.querySelector('.office-page p[data-paragraph="'+id+'"]');
      const h=document.querySelector('.word-heading-tree [data-word-heading="'+id+'"]');
      if(!p||!h) return;
      const box=p.getBoundingClientRect(),view=p.closest('.document-body').getBoundingClientRect();
      return {active:h.getAttribute('aria-current'),text:p.innerText.trim(),visible:box.top>=view.top&&box.bottom<=view.bottom,
        page:Number(p.closest('[data-document-page]').dataset.documentPage)};
    }+')('+JSON.stringify(id)+')');
    await until(async()=>{const s=await visible();return s?.visible&&s.active==='location'&&s.text===child},'jump to moved child in the new chapter');
    await d.step('jump',await visible());
    await shot('heading-after-child'+suffix);
  };
  await jump(await d.word());
  await d.back('撤销',0);
  await verify('restored',originalOrder);
  await d.back('重做',1);
  await verify('moved again',after);
  await jump(await d.word(),'-redo');
  const zip=await d.save(/^word\/document\.xml$/u);
  const xml=strFromU8(zip['word/document.xml']);
  assert.ok(xml.indexOf(right)<xml.indexOf(left)&&xml.indexOf(left)<xml.indexOf(child));
  await verify('reopen',after,false);
  passed('UI-E062');
}

export const hiddenFixtures=['docx-42-northbank-inspection-reader.docx'];
export async function checkHeadingHidden(context) {
  const {evaluate,call,mouseClick,mousePoint,until,shot,passed}=context;
  const d=await setup(context,hiddenFixtures[0],'hidden-heading');
  const line=p=>'.document-body .office-page p[data-paragraph="'+p.id+'"]';
  const first=d.original.blocks.find(p=>p.text==='Northbank overview');
  const text=d.original.blocks.find(p=>p.text?.startsWith('The inspection lead records'));
  const control='[data-word-paper-heading-toggle="'+first.id+'"]';
  const press=async expand=>{
    const point=await mousePoint(line(first));
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...point});
    await until(()=>evaluate('getComputedStyle(document.querySelector('+JSON.stringify(control)+')).opacity==="1"'),'paper fold button');
    await mouseClick(control);
    await d.observe(control+'[aria-expanded="'+expand+'"]');
    await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)))');
    assert.equal(await evaluate('!!document.querySelector('+JSON.stringify(line(text))+')'),expand);
  };
  const original=await d.status();
  await d.clickGlyph(line(text),11);
  const before=await d.cursor();
  assert.equal(before.offset,11);
  assert.equal(before.id,text.id);
  await d.step('body');
  await press(false);
  const folded=await d.cursor();
  assert.notEqual(folded?.id,text.id);
  await d.step('collapsed');
  await shot('hidden-heading-folded');
  await d.typing('Z');
  await evaluate('new Promise(resolve=>setTimeout(resolve,400))');
  const end=await d.status(),after=await d.word();
  const block=w=>w.blocks.find(b=>b.id===text.id);
  assert.equal(block(after).text,text.text);
  await d.step('attempt',{body:block(after).text});
  if(end.cursor!==original.cursor) {
    assert.equal(end.cursor,original.cursor+1);
    const change=after.blocks.filter((p,i)=>p.text!==d.original.blocks[i].text);
    assert.deepEqual(change.map(p=>p.id),[first.id]);
    assert.ok(change[0].text.includes('Z'));
    await d.back('撤销',0);
    assert.deepEqual(texts(await d.word()),texts(d.original));
    await d.back('重做',1);
    assert.deepEqual(texts(await d.word()),texts(after));
    await d.back('撤销',0);
  }
  assert.deepEqual(texts(await d.word()),texts(d.original));
  if(!await evaluate('!!document.querySelector('+JSON.stringify(line(text))+')')) await press(true);
  await d.clickGlyph(line(text),11);
  assert.equal((await d.cursor()).id,text.id);
  assert.equal((await d.cursor()).offset,11);
  await d.step('body again');
  await shot('hidden-heading-expanded');
  await press(false);
  await mouseClick('button.document-mode[aria-label="退出编辑"],button.document-mode[aria-label="只读"]');
  const preview='.word-print-preview[open]';
  const print='.document-reading-controls button[aria-label="打印预览"]';
  await d.observe(print);
  await mouseClick(print);
  await d.observe(preview+' .word-print-paper');
  const result=await evaluate('('+function(selector) {
    const root=document.querySelector(selector);
    return {contents:root.textContent.includes('The inspection lead records'),pages:root.querySelectorAll('.word-print-paper').length,
      controls:root.querySelectorAll('[data-word-paper-heading-toggle]').length};
  }+')('+JSON.stringify(preview)+')');
  assert.ok(result.contents&&result.pages>0&&result.controls===0);
  assert.equal((await d.status()).dirty,false);
  await d.count(0);
  await d.step('print preview',result);
  await shot('hidden-heading-print');
  if(end.cursor!==original.cursor) {
    await mouseClick(preview+' button[aria-label="关闭"]');
    await mouseClick('button.document-mode[aria-label="编辑"]');
    await d.back('重做',1);
    assert.deepEqual(texts(await d.word()),texts(after));
    await d.save(/^word\/document\.xml$/u);
    assert.deepEqual(texts(await d.word()),texts(after));
    assert.equal(block(await d.word()).text,text.text);
  }
  passed('UI-E035');
}
