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
// Exercise the DOCX-only dirty-tab prompt with real tree copies, DOM focus,
// native dialog modality, keyboard input and independently verified disk bytes.
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {strFromU8,unzipSync} from 'fflate';
import {setup} from './check-docx-region-transfer-desktop.mjs';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';
import {assertTestCopy,paragraphView} from './check-docx-t021-desktop.mjs';

export const fixtures=['docx-01-operations-handbook.docx','docx-04-multilingual-formatting.docx'];
const [name,sibling]=fixtures;
const dialog='.editor-close-dialog[data-word-close][open]';
const action=label=>dialog+' .actions button[aria-label="'+label+'"]';
const title=file=>'.tab button.title[aria-label="'+file+'"]',close=title(name)+' ~ .tab-close';
const dirty=title(name)+' ~ .tab-dirty:not([hidden])';
const paper='.document-body .office-page',node=id=>paper+' p[data-paragraph="'+id+'"]';
const textOf=w=>w.blocks.map(b=>b.text??b.type);

async function start(context,tag){
  const {project,activeDocument,toggleMax,mouseClick,evaluate,until,shot}=context;
  const sample=assertTestCopy(project,name),guard=assertTestCopy(project,sibling);
  let neighbor;
  if(tag==='f006'){
    const other=localDocxDriver(context);
    await other.scenario(sibling);
    neighbor={id:await activeDocument(),content:textOf(await other.word()),revision:(await other.status()).revision};
    await toggleMax(false);
  }
  const d=await setup(context,name,tag);
  const documentId=await activeDocument();
  const original=textOf(d.original),first=d.original.blocks[1];
  const checkBody=async expected=>{
    const w=await d.word(),p=w.blocks[1];
    assert.deepEqual(textOf(w),original.with(1,expected));
    await d.expect(node(p.id),expected);
    return p;
  };
  const append=async(label,continued=false)=>{
    const p=(await d.word()).blocks[1],target=node(p.id);
    if(!continued){
      await d.clickGlyph(target,p.text.length);
      await d.select(target,target,p.text.length,p.text.length);
    }
    const point=await d.cursor();assert.equal(point.id,p.id);assert.equal(point.offset,p.text.length);
    const n=(await d.status()).cursor-d.baseline;
    const expected=p.text+label;
    await d.typing(label);await d.count(n+1);await d.observe(dirty);
    await checkBody(expected);await d.step('paper input',{labelText:label,expected});
    await d.back('撤销',n);await checkBody(p.text);
    await d.back('重做',n+1);await checkBody(expected);
    await d.observe(dirty);
    return expected;
  };
  const focus=()=>evaluate('document.activeElement?.getAttribute("aria-label")');
  const open=async suffix=>{
    const point=await d.cursor(),status=await d.status(),p=(await d.word()).blocks[1];
    const state={point,revision:status.revision,cursor:status.cursor,hash:sample.check(),text:p.text};
    assert.ok(status.dirty&&point?.visible);
    await mouseClick(close);await d.observe(dialog);
    await until(async()=>await focus()==='保存','default focus on save');
    const details=await evaluate('('+function(selector){
      const root=document.querySelector(selector);
      const buttons=[...root.querySelectorAll('.actions button')];
      const dot=root.querySelector('button.word-close-cancel[aria-label=关闭]');
      const frame=root.getBoundingClientRect(),corner=dot.getBoundingClientRect();
      return {names:[...root.querySelectorAll('ul li')].map(li=>li.textContent),
        modal:root.matches(':modal'),action:getComputedStyle(root).getPropertyValue('--action').trim(),backdrop:getComputedStyle(root,'::backdrop').backgroundColor,
        choices:buttons.map(b=>({label:b.ariaLabel,x:b.getBoundingClientRect().x,color:getComputedStyle(b).backgroundColor})),
        corner:{x:corner.x-frame.x,y:corner.y-frame.y,color:getComputedStyle(dot).backgroundColor}};
    }+')('+JSON.stringify(dialog)+')');
    await d.step('close '+suffix,{state,details,focus:await focus()});await shot(tag+'-'+suffix);
    assert.deepEqual(details.names,[name]);assert.equal(details.modal,true);
    assert.deepEqual(details.choices.map(c=>c.label),['不保存','取消','保存']);
    const [left,middle,right]=details.choices;
    assert.ok(left.x<middle.x&&middle.x<right.x);
    assert.match(details.action,/^#[0-9a-f]{6}$/iu);
    const primary=details.action.slice(1).match(/../gu).map(v=>parseInt(v,16));
    assert.deepEqual(right.color.match(/\d+/gu).map(Number),primary);
    assert.notEqual(right.color,middle.color);
    return {...state,details};
  };
  const retained=async state=>{
    await until(()=>evaluate('!document.querySelector('+JSON.stringify(dialog)+')'),'cancel without closing');
    await d.observe(dirty);
    assert.equal(await activeDocument(),documentId);assert.equal(sample.check(),state.hash);
    assert.equal(guard.check(),guard.hash);
    const s=await d.status();assert.equal(s.dirty,true);assert.equal(s.revision,state.revision);assert.equal(s.cursor,state.cursor);
    await checkBody(state.text);
    await until(async()=>{const p=await d.cursor();return p?.id===state.point.id&&p.offset===state.point.offset&&p.visible},'restored caret');
    await d.step('cancel kept original tab',{text:state.text,hash:state.hash,active:await focus()});
  };
  const bytes=()=>unzipSync(readFileSync(join(project,name)));
  const disk=(kept,absent)=>{
    const files=bytes(),xml=strFromU8(files['word/document.xml']);
    assert.ok(xml.includes(kept));if(absent)assert.ok(!xml.includes(absent));
    const changes=Object.keys({...d.before,...files}).filter(path=>!files[path]||!d.before[path]||!Buffer.from(files[path]).equals(d.before[path]));
    assert.deepEqual(changes,['word/document.xml']);assert.equal(guard.check(),guard.hash);
    return {changes,hash:sample.check(),guard:guard.hash};
  };
  const reopen=async(expected,kept,absent)=>{
    await until(()=>evaluate('!document.querySelector('+JSON.stringify(title(name))+')'),'tab removed');
    const info=disk(kept,absent);assert.notEqual(info.hash,sample.hash);
    if(neighbor){
      await d.observe(title(sibling));assert.equal(await activeDocument(),neighbor.id);
      assert.deepEqual(textOf(await d.word()),neighbor.content);
      const status=await d.status();assert.equal(status.revision,neighbor.revision);assert.equal(status.dirty,false);
      await d.step('untouched second copy',{file:sibling,hash:guard.check(),unchanged:true});
    }
    // Closing a saved tab may keep a clean session cached. Mirror
    // reopenSavedOffice so the following tree click reads the actual bytes.
    if(tag!=='f006'){
      const saved=await context.host.runtime.dispatch('document.status',{id:documentId});
      assert.equal(saved.dirty,false);
      await context.host.runtime.dispatch('document.discard',{id:documentId});
    }
    await toggleMax(false);await context.openOffice(name,'.office-page');
    assert.notEqual(await activeDocument(),documentId);
    const p=await checkBody(expected);
    assert.equal((await d.status()).dirty,false);
    assert.equal(p.styleId,first.styleId);assert.equal(p.runs[0].fontSize,first.runs[0].fontSize);
    await d.step('cold file-tree open',{...info,kept,absent,paragraph:paragraphView(p)});
    await shot(tag+'-reopened');d.record(tag+'-disk',name,info);
    return info;
  };
  return {...d,sample,first,open,focus,retained,append,reopen,disk};
}

export async function checkDiscard(context){
  const {saveDocument,mouseClick,shot,passed}=context;
  const d=await start(context,'f006'),a='〔保存甲〕',b='〔草稿乙〕';
  const expected=await d.append(a);
  await saveDocument();assert.equal((await d.status()).dirty,false);
  const saved=d.disk(a,b);await d.step('saved first marker',saved);await shot('f006-saved');
  await d.append(b);
  const state=await d.open('discard');assert.equal(state.hash,saved.hash);
  await mouseClick(action('不保存'));
  const output=await d.reopen(expected,a,b);assert.deepEqual(output,saved);
  passed('UI-F006');
}

export async function checkKeys(context){
  const {until,shot,passed}=context;
  const d=await start(context,'f007'),mark='〔键盘保存〕';
  const expected=await d.append(mark);
  const one=await d.open('escape');assert.equal(one.hash,d.sample.hash);
  await d.press('Escape','Escape',27);await d.retained(one);
  const two=await d.open('space');
  await d.press('Tab','Tab',9,8);await until(async()=>await d.focus()==='取消','Shift+Tab selects cancel');
  await d.step('Shift+Tab',{focus:await d.focus()});await shot('f007-focus-cancel');
  await d.press(' ','Space',32);await d.retained(two);
  const three=await d.open('enter');assert.equal(three.hash,d.sample.hash);
  for(const type of ['keyDown','keyUp'])await context.call('Input.dispatchKeyEvent',{
    type,key:'Enter',code:'Enter',windowsVirtualKeyCode:13,...(type==='keyDown'?{text:'\r'}:{}),
  });
  await d.reopen(expected,mark);
  passed('UI-F007');
}

export async function checkBlock(context){
  const {evaluate,call,mouseClick,shot,passed}=context;
  const d=await start(context,'f008'),mark='〔保留草稿〕';
  await d.append(mark);const state=await d.open('modal');
  const {corner,backdrop}=state.details;
  assert.ok(corner.x>0&&corner.x<45&&corner.y>0&&corner.y<45);
  const [r,g,b]=corner.color.match(/\d+/gu)?.map(Number)??[];assert.ok(r>g&&r>b,corner.color);
  assert.ok(backdrop&&backdrop!=='rgba(0, 0, 0, 0)');
  const at=await evaluate('('+function(selector,paragraphSelector){
    const modal=document.querySelector(selector),rect=modal.getBoundingClientRect();
    for(const paragraph of document.querySelectorAll(paragraphSelector)){
      if(!paragraph.textContent.trim())continue;
      const box=paragraph.getBoundingClientRect(),x=box.x+10,y=box.y+box.height/2;
      if(y<160||y>=innerHeight-40||x<0||x>=innerWidth)continue;
      if(x>=rect.left&&x<=rect.right&&y>=rect.top&&y<=rect.bottom)continue;
      return {id:paragraph.dataset.paragraph,x,y,blocked:document.elementFromPoint(x,y)===modal};
    }
  }+')('+JSON.stringify(dialog)+','+JSON.stringify(node(state.point.id))+')');
  assert.equal(at.id,state.point.id);assert.equal(at.blocked,true);
  for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',{type,x:at.x,y:at.y,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1});
  await d.observe(dialog);await d.step('background click blocked',{at,backdrop});await shot('f008-blocked');
  assert.equal((await d.status()).revision,state.revision);assert.equal(d.sample.check(),d.sample.hash);
  await mouseClick(dialog+' button.word-close-cancel[aria-label=关闭]');await d.retained(state);
  await shot('f008-return');
  const expected=await d.append('续写',true);
  await d.open('save');await mouseClick(action('保存'));
  await d.reopen(expected,mark);
  passed('UI-F008');
}
