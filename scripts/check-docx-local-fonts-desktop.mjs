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
import {characters,handbook} from './check-docx-character-width-desktop.mjs';

export {handbook};
const picker='.word-font-picker';
const panel=picker+' .word-font-sets:not([hidden])';
const tip=picker+' .word-font-sets-tip:not([hidden])';
const list=picker+' .word-font-combo-options[data-word-font-ready]';
const query=picker+' input[aria-label="筛选字体"]';
const home='.document-ribbon:not([hidden]) ';
const field=home+'input[aria-label="字体"]';
const label=name=>' [aria-label="'+name+'"]';
const show=picker+label('字体集');

async function fonts(c,key){
  const tools=await characters(c,key);
  const {d,original,select,relax}=tools;
  const range=async()=>assert.equal(await select(0,4),original.text.slice(0,4));
  const open=async()=>{
    await range();await d.click(field);await d.observe(list);await relax();
    assert.ok(await d.node(query,'n===document.activeElement'));
  };
  const escape=async()=>{
    await d.press('Escape','Escape',27);await relax();assert.ok(await d.node(picker,'!n'));
  };
  const enter=()=>d.press('Enter','Enter',13);
  const selected=()=>d.node(list,"Array.from(n.querySelectorAll('[aria-selected=true]'),o=>o.ariaLabel)");
  const verify=(after,name)=>{
    assert.equal(after.text,original.text);
    assert.equal(after.runs[0].text,original.text.slice(0,4));
    assert.equal(after.runs[0].eastAsiaFont,name);
    assert.equal(after.runs[1].eastAsiaFont,original.runs[0].eastAsiaFont);
  };
  return {...tools,range,open,escape,enter,selected,verify};
}

export async function localFonts(c){
  const {d,action,open,note,read,original,escape,reopen,relax,verify}=await fonts(c,'collections');
  await open();await d.observe(tip);
  const depth=(await d.status()).cursor;
  await c.shot('collections-first');
  await d.click(tip+label('立即展开'));await d.observe(panel);
  const groups=await d.node(panel,`Array.from(n.querySelectorAll('fieldset'),g=>({name:g.querySelector('legend').textContent,
    faces:Array.from(g.querySelectorAll('button'),r=>({name:r.ariaLabel,sample:r.querySelector('span').textContent,
      font:r.querySelector('span').style.fontFamily,current:r.ariaPressed}))}))`);
  note('groups',{groups});assert.deepEqual(groups.map(g=>g.name),['公文','演讲','创意']);
  const installed=groups.flatMap(g=>g.faces);
  assert.ok(installed.some(f=>f.name==='Arial'));
  assert.ok(installed.every(f=>f.sample===original.text.slice(0,4)&&f.font.includes(f.name)));
  assert.ok(await d.node(list,'n.hidden'));
  await c.shot('collections-open');
  await d.click(panel+label('返回字体列表'));await relax();
  assert.ok(await d.node(show,'n===document.activeElement&&n.ariaExpanded==="false"'));
  assert.equal((await d.status()).cursor,depth);assert.deepEqual(await read(),original);
  await d.click(show);await d.observe(panel);
  const chosen=panel+label('Arial');
  await d.node(chosen,'n.scrollIntoView({block:"center"})');await relax();
  await c.call('Input.dispatchMouseEvent',{type:'mouseMoved',...await c.mousePoint(chosen)});
  await d.observe('.word-font-hover-preview');
  assert.ok(await d.node(picker+' .word-font-combo-preview','n.style.fontFamily.includes("Arial")'));
  await c.shot('collections-sample');
  const {after}=await action('apply',()=>d.click(chosen));verify(after,'Arial');
  await open();assert.ok(await d.node(tip,'!n'));
  await d.click(show);
  assert.ok(await d.node(chosen,'n.ariaPressed==="true" && n===document.activeElement'));
  await c.shot('collections-current');
  await d.press('ArrowLeft','ArrowLeft',37);await relax();
  assert.ok(await d.node(show,'n===document.activeElement'));
  await escape();
  verify((await reopen()).cold,'Arial');c.passed('UI-H111');
}

export async function localFontTip(c){
  const {d,action,open,note,read,original,enter,reopen,verify,selected,escape,relax}=await fonts(c,'font-tip');
  await open();await d.observe(tip);
  await c.shot('font-tip-new');
  const depth=(await d.status()).cursor;
  await d.click(tip+label('我知道了'));
  assert.ok(await d.node(tip,'!n'));
  assert.ok(await d.node(query,'n===document.activeElement'));
  await d.typing('Verdana');await relax();
  const candidate=await d.node(query,'document.getElementById(n.getAttribute("aria-activedescendant")).ariaLabel');
  assert.equal(candidate,'Verdana');
  assert.deepEqual(await read(),original);assert.equal((await d.status()).cursor,depth);
  await c.shot('font-tip-filter');
  const {after}=await action('apply',enter);verify(after,candidate);
  await open();assert.ok(await d.node(tip,'!n'));
  const chosen=await selected();
  note('again',{candidate,chosen});assert.deepEqual(chosen,[candidate]);
  await c.shot('font-tip-again');await escape();
  verify((await reopen()).cold,candidate);c.passed('UI-H112');
}

export async function longFontName(c){
  const {d,action,open,note,enter,reopen,verify,selected,escape,relax,range}=await fonts(c,'long-name');
  const controls=()=>d.node(field,`(()=>{
    const parent=n.closest('.word-home-font');
    return ['字体','字号','增大字号','减小字号'].map(name=>{
      const item=parent.querySelector('[aria-label="'+name+'"]'),box=item.getBoundingClientRect();
      return {name,x:box.left,y:box.top,width:box.width,end:box.right};
    })
  })()`);
  await range();const base=await controls();
  assert.ok(base.every((item,i)=>item.width>5 && (!i||item.x>=base[i-1].end-1)));
  await open();
  const name=await d.node(list,`Array.from(n.querySelectorAll('[role=option]'),a=>a.ariaLabel)
    .filter(s=>/^[A-Za-z ]{18,}$/u.test(s)).sort((a,b)=>b.length-a.length)[0]`);
  assert.ok(name);const prefix=name.slice(0,-2);
  await d.typing(prefix);await relax();
  const completion=await d.node(query,'({value:n.value,start:n.selectionStart,end:n.selectionEnd})');
  note('complete',{name,prefix,completion,base});
  assert.deepEqual(completion,{value:name,start:prefix.length,end:name.length});
  await c.shot('long-completion');
  const {after}=await action('latin',enter);verify(after,name);
  await range();assert.deepEqual(await controls(),base);
  const box=await d.node(field,'({title:n.title,value:n.value,overflow:getComputedStyle(n).textOverflow,visible:n.clientWidth,full:n.scrollWidth})');
  assert.ok(box.title.includes(name));assert.equal(box.value,name);assert.equal(box.overflow,'ellipsis');
  assert.ok(box.visible<box.full);
  await c.shot('long-ellipsis');
  await d.node(field,'(n.focus(),n.setSelectionRange(0,0))');
  await d.press('End','End',35);await relax();
  const scrolled=await d.node(field,'n.scrollLeft');
  note('overflow',{box,scrolled});assert.ok(scrolled>0);
  await d.press('Home','Home',36);await relax();
  assert.equal(await d.node(field,'n.scrollLeft'),0);
  await open();assert.deepEqual(await selected(),[name]);await c.shot('long-active');
  await d.typing('wryh');await relax();
  const chinese=await d.node(query,'document.getElementById(n.getAttribute("aria-activedescendant")).ariaLabel');
  assert.equal(chinese,'微软雅黑');verify((await action('chinese',enter)).after,chinese);
  await range();assert.deepEqual(await controls(),base);
  await open();assert.deepEqual(await selected(),[chinese]);await c.shot('long-chinese-active');await escape();
  verify((await reopen()).cold,chinese);c.passed('UI-G005');
}
