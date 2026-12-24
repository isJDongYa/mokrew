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
import {open,q,action,book,ribbon} from './check-docx-story-paper-desktop.mjs';
import {installMemoryClipboard} from './docx-memory-clipboard.mjs';

export const files=['docx-46-cedar-well-input-clipboard.docx'];
const menu='.menu[data-word-menu][role=menu]';
const item=label=>menu+' [role=menuitem][aria-label='+q(label)+']';
const inspect=(c,fn,...args)=>c.evaluate('('+fn+')(...'+q(args)+')');

export async function cornerMenu(c){
  const clip=await installMemoryClipboard(c);
  try{await clip.clear();await exercise(c);assert.deepEqual(await clip.read(),{})}
  finally{await clip.dispose()}
  c.passed('UI-E037');
}

async function exercise(c){
  const key='corner-menu',t=await open(c,files[0],key),{d}=t;
  assert.ok(t.report.source.startsWith('fd5a3a1e6307'));
  const last=d.line('00004614'),index=t.word.blocks.findIndex(b=>b.id==='word:para:00004614');
  const original=t.word.blocks[index].text,term='inspector',start=original.indexOf(term);
  assert.equal(original,'Closing gate signed by the evening inspector.');
  await c.resize(842,764);await c.until(()=>c.evaluate('innerWidth===842&&innerHeight===764'),'compact editor');
  const zoom='.word-zoom-controls input[data-zoom]';
  await c.valueOf(zoom,'260%');
  await c.until(()=>inspect(c,s=>Number(document.querySelector(s)?.closest('.office-page').style.getPropertyValue('--word-page-zoom'))===2.6,last),'reader zoom');
  await d.clickGlyph(last,start+1);
  assert.equal(await d.select(last,last,start,start+term.length,true),term);
  const retained=()=>inspect(c,()=>({text:getSelection().toString(),direction:getSelection().direction}));
  const edge=async adjust=>inspect(c,(s,adjust)=>{
    const body=document.querySelector(s).closest('.document-body'),b=body.getBoundingClientRect();
    const r=getSelection().getRangeAt(0).getBoundingClientRect();
    if(adjust){
      body.scrollBy({left:r.right-b.right+22,top:r.bottom-b.bottom+22,behavior:'instant'});return true;
    }
    const x=r.right-7,y=r.top+r.height/2;
    return {selection:r.toJSON(),width:innerWidth,height:innerHeight,right:b.right-r.right,bottom:b.bottom-r.bottom,
      hit:document.querySelector(s).contains(document.elementFromPoint(x,y)),x,y};
  },last,adjust);
  await edge(true);await t.idle();
  const point=await edge(false);t.log('bottom right',point);
  assert.ok(point.hit&&point.right>=0&&point.right<45&&point.bottom>=0&&point.bottom<45,q(point));
  assert.ok(point.width-point.x<95&&point.height-point.y<114);
  await c.shot(key+'-selection');
  const {x,y}=point;
  for(const type of ['mousePressed','mouseReleased'])await c.call('Input.dispatchMouseEvent',{
    type,x,y,button:'right',buttons:type==='mousePressed'?2:0,clickCount:1});
  const child=item('文字格式'),paste=item('选择性粘贴');
  await d.observe(child+'[aria-haspopup=menu]');await d.observe(paste+':disabled .menu-disabled-label small');
  const focus=()=>c.evaluate('document.activeElement.ariaLabel');
  const press=async(name,n)=>{await d.press(name,name,n);await t.idle()};
  const boxes=async(label,count)=>{
    await c.until(()=>inspect(c,(s,n)=>{
      const all=[...document.querySelectorAll(s)];
      return all.length===n&&all.every(p=>getComputedStyle(p).opacity==='1'&&Math.abs(p.offsetWidth-p.getBoundingClientRect().width)<.6);
    },menu,count),'settled '+label);
    const rects=await inspect(c,s=>[...document.querySelectorAll(s)].map(n=>n.getBoundingClientRect().toJSON()),menu);
    t.log(label,{rects,focus:await focus()});
    for(const r of rects){
      assert.ok(r.width>115&&r.height>92&&r.left>=5&&r.top>=5&&r.right<=point.width-5&&r.bottom<=point.height-5,q(r));
    }
    assert.ok(rects[0].bottom<=y-2&&rects[0].right<=x+1);
    if(count===2)assert.ok(rects[1].right<=rects[0].left+4,q(rects));
  };
  await boxes('first layer',1);
  const status=await inspect(c,s=>{
    const b=document.querySelector(s),p=b.closest('[role=menu]'),box=p.getBoundingClientRect();
    const visible=n=>{
      const r=n.getBoundingClientRect();
      return r.width>0&&r.height>0&&r.left>=box.left&&r.top>=box.top&&r.right<=box.right&&r.bottom<=box.bottom;
    };
    const why=b.querySelector('small'),kbd=b.querySelector('kbd');
    return {disabled:b.disabled,reason:why.textContent,description:b.getAttribute('aria-description'),
      visible:visible(why)&&visible(kbd),shortcut:kbd.textContent};
  },paste);
  t.log('paste unavailable',status);
  assert.ok(status.disabled&&status.visible);assert.equal(status.reason,'剪贴板中没有此处可用的内容。');
  assert.equal(status.reason,status.description);assert.equal(status.shortcut,process.platform==='darwin'?'⌃⌘V':'Ctrl+Alt+V');
  await c.shot(key+'-first');await press('Home',36);
  const path=[];
  for(let i=0;i<24;i++){
    path.push(await focus());
    if(path.at(-1)==='文字格式')break;
    await d.press('ArrowDown','ArrowDown',40);
  }
  t.log('focus path',{path});assert.equal(path.at(-1),'文字格式');assert.ok(!path.includes('选择性粘贴'));
  for(const [keyName,code] of [['ArrowLeft',37],['Escape',27]]){
    await press('ArrowRight',39);await d.observe(child+'[aria-expanded=true][data-word-submenu=left]');
    await boxes('submenu '+keyName,2);assert.equal(await focus(),'加粗');
    await press('ArrowDown',40);assert.equal(await focus(),'斜体');
    await c.shot(key+'-'+keyName);
    await press(keyName,code);await boxes('back '+keyName,1);
    await d.observe(child+'[aria-expanded=false]:focus');
  }
  await press('Escape',27);await c.until(()=>inspect(c,s=>!document.querySelector(s),menu),'close root menu');
  assert.deepEqual(await retained(),{text:term,direction:'backward'});
  const before=await d.status();assert.deepEqual([before.cursor,before.dirty],[0,false]);
  assert.deepEqual((await d.word()).blocks,t.word.blocks);
  const replacement='observer',check=async(stage,applied)=>{
    const blocks=structuredClone((await d.word()).blocks),expected=structuredClone(t.word.blocks);
    const text=applied?original.replace(term,replacement):original;
    assert.equal(blocks[index].text,text);
    assert.equal(blocks[index].runs.map(r=>r.text).join(''),text);
    if(applied){
      const [a]=blocks.splice(index,1),[b]=expected.splice(index,1);
      assert.equal(a.id,b.id);assert.deepEqual(a.paragraphFormat,b.paragraphFormat);
    }
    assert.deepEqual(blocks,expected);t.log(stage,{text,cursor:(await d.status()).cursor});
  };
  await t.edit(()=>d.typing(replacement));await check('replaced',true);await t.round(check);
  await d.expect(last,original.replace(term,replacement));await c.shot(key+'-replaced');
  const {changed}=await t.save();assert.deepEqual(changed,['word/document.xml']);await check('reopened',true);
  d.record(key,files[0],t.report);
}

export {book};
export async function ribbonContext(c){
  const t=await open(c,book[0],'ribbon-context'),{d}=t;
  const tab=id=>ribbon+' [data-office-tab="'+id+'"]';
  const option=name=>'.overlay-layer [role=menuitem][aria-label='+q(name)+']';
  const add=option('固定到快捷工具栏'),remove=option('从快捷工具栏移除');
  const pin='.office-pinned-actions [data-office-pinned][aria-label="加粗"]';
  const state=()=>inspect(c,s=>{
    const root=document.querySelector(s);
    return {tab:root.querySelector('[data-office-tab][aria-selected=true]').dataset.officeTab,
      active:root.querySelector('button:active')?.ariaLabel,
      pressed:root.querySelector('.office-ribbon-body button[aria-label="加粗"]')?.ariaPressed,
      menus:Array.from(document.querySelectorAll('.overlay-layer [role=menuitem]'),n=>n.ariaLabel),
      pins:Array.from(root.querySelectorAll('[data-office-pinned]'),n=>n.ariaLabel)};
  },ribbon);
  const context=async(stage,query,menu)=>{
    const point=query?await c.mousePoint(query):await inspect(c,s=>{
      const area=document.querySelector(s),box=area.getBoundingClientRect();
      for(let y=box.bottom-4;y>box.top+4;y-=4)for(let x=box.right-16;x>box.left+16;x-=8){
        const hit=document.elementFromPoint(x,y);
        if(hit?.matches('.office-ribbon-body,.office-ribbon-groups,.office-group-track,.office-ribbon-head')&&area.contains(hit))return {x,y};
      }
    },ribbon);
    assert.ok(point,stage);
    const fire=type=>c.call('Input.dispatchMouseEvent',{type,x:point.x,y:point.y,button:'right',buttons:type==='mousePressed'?2:0,clickCount:1});
    await fire('mousePressed');const pressed=await state();await fire('mouseReleased');
    if(menu)await d.observe(menu);
    await t.idle();const result=await state();
    t.log(stage,{point,pressed,result});
    assert.equal(result.tab,'home');assert.ok(!result.active);
    assert.equal(result.pressed,'false');assert.equal((await d.status()).cursor,0);
    if(!menu)assert.deepEqual(result.menus,[]);
    else assert.ok(result.menus.includes(menu===add?'固定到快捷工具栏':'从快捷工具栏移除'));
    await c.shot('ribbon-context-'+stage);
  };
  const p=d.line('E0000001'),base=t.word.blocks[1];
  await d.clickGlyph(p,1);await d.observe(action('加粗')+'[aria-pressed=false]');await t.idle();
  for(const id of ['home','insert'])await context(id,tab(id));
  await context('space');
  await t.click(tab('insert'));assert.equal((await state()).tab,'insert');
  await t.click(tab('home'));assert.equal((await state()).tab,'home');
  await context('secondary',action('斜体'),add);
  await d.press('Escape','Escape',27);await t.idle();assert.deepEqual((await state()).pins,[]);
  await context('bold',action('加粗'),add);
  await t.click(add);assert.deepEqual((await state()).pins,['加粗']);
  await context('pinned',pin,remove);
  await t.click(remove);assert.deepEqual((await state()).pins,[]);
  assert.deepEqual((await d.word()).blocks,t.word.blocks);
  await d.clickGlyph(p,1);assert.equal(await d.select(p,p,0,4),base.text.slice(0,4));
  await t.edit(()=>t.click(action('加粗')));
  const check=async(stage,on)=>{
    const w=await d.word(),bold=b=>b.runs.flatMap(r=>Array.from(r.text,()=>!!r.bold));
    assert.deepEqual(w.blocks.map(b=>b.text),t.word.blocks.map(b=>b.text));
    assert.deepEqual(bold(w.blocks[1]),bold(base).map((v,i)=>on&&i<4?true:v));
    t.log(stage,{bold:bold(w.blocks[1]).slice(0,6)});
  };
  assert.ok(!base.runs[0].bold);await check('left-click',true);
  await t.round(check);await t.save();await check('cold',true);
  c.passed('UI-F011');
}
