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
import { strFromU8 } from 'fflate';
import { installMemoryClipboard } from './docx-memory-clipboard.mjs';
import { setup } from './check-docx-paper-boundaries-desktop.mjs';

export const contextClipboardFixtures=['docx-01-operations-handbook.docx'];
const target=p=>'.document-body[data-word-paper-editor] p[data-paragraph="'+p.id+'"]';
const menu='.menu[role="menu"]';
const item=label=>menu+' button[role="menuitem"][aria-label="'+label+'"]';
const title='北湾观测站运行手册',part='观测站',cut='北湾运行手册',local='巡检点';
const attr=r=>[r.fontSize,r.eastAsiaFont,r.color,!!r.bold,!!r.italic];
const style=p=>p.runs.filter(r=>r.text).flatMap(r=>Array.from(r.text,()=>attr(r)));
const texts=w=>w.blocks.map(p=>p.text);

// Only override the permission for the isolated test double. All other
// permissions remain delegated to the renderer.
function permissions(){
  if(!window.__docxMemoryClipboard)throw new Error('The isolated clipboard is required');
  const original=Object.getOwnPropertyDescriptor(navigator.permissions,'query');
  const query=navigator.permissions.query.bind(navigator.permissions);
  const read=navigator.clipboard.read.bind(navigator.clipboard);
  Object.defineProperty(navigator.permissions,'query',{configurable:true,value:spec=>
    spec.name==='clipboard-read'?Promise.resolve({state:window.__pasteProbe.state}):query(spec)});
  window.__pasteProbe={state:'granted',reads:0,restore:()=>{
    if(original)Object.defineProperty(navigator.permissions,'query',original);
    else delete navigator.permissions.query;
    delete window.__pasteProbe;
  }};
  navigator.clipboard.read=async()=>{window.__pasteProbe.reads++;return read()};
  return true;
}

export async function checkContextClipboard(context){
  const {evaluate,call,until,mouseClick,shot,passed}=context;
  const clip=await installMemoryClipboard(context);
  try{
    await evaluate('('+permissions+')()');
    const d=await setup(context,contextClipboardFixtures,'context-history');
    const [heading,second]=d.original.blocks;
    assert.equal(heading.text,title);
    const original=style(heading), source=target(heading);
    const details={source:heading.text,style:original[2],menus:{}};
    const record=()=>d.record('context-checks',null,details);
    const edit=async()=>{
      await mouseClick('button.document-mode[aria-label="编辑"]');
      await d.observe(source); await d.idle();
    };
    const changed=async (n,step)=>{
      await until(async()=>(await d.status()).cursor===n+1,step);
      return d.capture(step);
    };
    const close=async()=>{
      await d.press('Escape','Escape',27);
      await until(()=>evaluate('!document.querySelector('+JSON.stringify(menu)+')'),'context dismissed');
    };
    const open=async(label,empty)=>{
      const point=await evaluate('('+function(empty){
        if(!window.__docxMemoryClipboard) throw new Error('Lost clipboard isolation');
        const range=getSelection().getRangeAt(0);
        const r=empty?document.querySelector(empty).getBoundingClientRect():range.getBoundingClientRect();
        return {x:r.left+(empty?3:r.width/2),y:r.top+r.height/2};
      }+')('+JSON.stringify(empty??null)+')');
      for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',{
        type,...point,button:'right',buttons:type==='mousePressed'?2:0,clickCount:1});
      await d.observe(item('粘贴'));await d.idle();
      const value=await evaluate('('+function(){
        const buttons=[...document.querySelectorAll('.menu[role=menu] button[role=menuitem]')];
        return {selection:getSelection().toString(),reads:window.__pasteProbe.reads,
          items:buttons.slice(0,6).map(n=>({label:n.getAttribute('aria-label'),disabled:n.disabled,
            icon:n.querySelector('.icon')?.getAttribute('style'),reason:n.getAttribute('aria-description')}))};
      }+')()');
      details.menus[label]=value;record();
      return value;
    };
    const select=async (from=2,to=5)=>{
      await d.observe(source);
      await d.clickGlyph(source,3);
      assert.equal(await d.select(source,source,from,to),title.slice(from,to));
    };
    const click=async label=>{
      await d.observe(item(label)+':enabled');
      await mouseClick(item(label)+':enabled');
      await until(()=>evaluate('!document.querySelector('+JSON.stringify(menu)+')'),'dismiss '+label);
    };
    const checkTitle=(doc,text)=>{
      const p=doc.blocks[0];
      assert.equal(p.text,text);
      assert.equal(p.styleId,heading.styleId);
      assert.deepEqual(style(p),Array.from(text,()=>original[2]));
    };
    const persist=async(code,doc)=>{
      const saved=await d.reopen(doc,'.document-body p[data-paragraph="'+heading.id+'"]',undefined,code);
      const xml=strFromU8(saved['word/document.xml']);
      assert.ok(xml.includes('w:val="Title"'));
      d.record('context-'+code+'-saved',null,{title:doc.blocks[0].text,style:style(doc.blocks[0]),
        text:[...xml.matchAll(/<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>/gu)].slice(0,3).map(m=>m[0])});
      return d.word();
    };
    await clip.clear();
    await select(0,title.length);
    const full=await open('title-empty');
    await shot('context-title-empty');
    assert.equal(full.selection,title);
    assert.deepEqual(full.items.slice(0,3).map(b=>b.label),['复制','剪切','粘贴']);
    for (const [i,icon] of ['copy','scissors','clipboard-paste'].entries())assert.ok(full.items[i].icon.includes(icon));
    assert.deepEqual(full.items.slice(0,3).map(b=>b.disabled),[false,false,true]);
    await close();
    await select();
    const beforeRead=await evaluate('window.__pasteProbe.state="denied"; window.__pasteProbe.reads');
    const denied=await open('denied');
    assert.equal(denied.reads,beforeRead);
    assert.equal(denied.items[2].disabled,false);
    await close();
    await evaluate('window.__pasteProbe.state="granted"');
    await clip.write({'image/png':{base64:'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M/wHwAF/gL+X9mXjAAAAABJRU5ErkJggg=='}});
    await select();
    const image=await open('image-only');
    assert.ok(image.reads>denied.reads);
    assert.equal(image.items[2].disabled,false);
    await close();
    await clip.clear();
    await select();
    const selected=await open('copy');
    assert.equal(selected.selection,part);
    await shot('context-f080-selection');
    await click('复制');
    const copied=await until(async()=>{const data=await clip.read();return data['text/html']&&data},'rich title copy');
    assert.equal(copied['text/plain'],part);
    assert.ok(copied['text/html'].includes(part));
    details.copied=copied; record();
    assert.equal((await d.status()).cursor,d.baseline);
    await d.clickGlyph(target(second),second.text.length);
    await d.press('Enter','Enter',13);
    const inserted=await changed(d.baseline,'empty paragraph');
    const blank=inserted.blocks[2];
    assert.equal(blank.text,'');
    const empty=target(blank);
    await d.observe(empty);
    await open('blank',empty);
    const n=(await d.status()).cursor;
    await click('粘贴');
    const pasted=await changed(n,'paste into empty paragraph');
    const checkCopy=doc=>{
      const expected=texts(inserted);
      expected[2]=part;
      assert.deepEqual(texts(doc),expected);
      checkTitle(doc,title);
      details.pasted=doc.blocks[2].runs.map(r=>[r.text,attr(r)]);record();
      assert.deepEqual(style(doc.blocks[2]),original.slice(2,5));
    };
    checkCopy(pasted);
    await shot('context-f080-pasted');
    await d.replay('撤销',inserted);
    await d.replay('重做',pasted);
    checkCopy(await persist('f080',pasted));
    passed('UI-F080');

    await edit();
    await clip.clear();
    await select();
    const cutting=await open('cut');
    assert.equal(cutting.selection,part);
    const preCut=(await d.status()).cursor;
    await click('剪切');
    const removed=await changed(preCut,'cut selection');
    checkTitle(removed,cut);
    assert.deepEqual(texts(removed).slice(1),texts(pasted).slice(1));
    assert.equal((await clip.read())['text/plain'],part);
    await shot('context-f081-cut');
    await d.replay('撤销',pasted);
    checkTitle(await d.word(),title);
    await until(()=>evaluate('getSelection().toString()==="观测站"'),'undo reselects cut text');
    await shot('context-f081-undo');
    await d.replay('重做',removed);
    checkTitle(await persist('f081',removed),cut);
    passed('UI-F081');

    await edit();
    await d.clickGlyph(source,2);
    assert.equal((await d.cursor()).offset,2);
    const preRestore=(await d.status()).cursor;
    await mouseClick('.document-ribbon:not([hidden]) button[aria-label="粘贴"]:enabled');
    const restored=await changed(preRestore,'restore three characters');
    checkTitle(restored,title);
    await clip.clear();
    await select();
    const beforePaste=await open('empty-again');
    assert.equal(beforePaste.items[2].disabled,true);
    assert.equal(beforePaste.selection,part);
    await close();
    await clip.write({'text/plain':local});
    await select();
    const ready=await open('text-ready');
    assert.equal(ready.selection,part);
    assert.equal(ready.items[2].disabled,false);
    await shot('context-f082-enabled');
    const prePaste=(await d.status()).cursor;
    await click('粘贴');
    const replaced=await changed(prePaste,'replace only three characters');
    checkTitle(replaced,'北湾'+local+'运行手册');
    assert.deepEqual(texts(replaced).slice(1),texts(pasted).slice(1));
    await shot('context-f082-replaced');
    await d.replay('撤销',restored);
    await d.replay('重做',replaced);
    checkTitle(await persist('f082',replaced),'北湾'+local+'运行手册');
    record();
    passed('UI-F082');
  }finally{
    await evaluate('window.__pasteProbe?.restore(); true');
    await clip.dispose();
  }
}
