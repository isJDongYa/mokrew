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
import {q} from './check-docx-story-paper-desktop.mjs';

export async function verifyAccess(ctx,tools){
  const {d,click,log,idle,selection,visible,ids,folders,files,paragraph,marks}=tools;
  const {activeDocument,evaluate,shot,call,mousePoint,until}=ctx;
  const esc=()=>d.press('Escape','Escape',27);
  const enter=async()=>{
    for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'Enter',code:'Enter',windowsVirtualKeyCode:13,text:type==='keyDown'?'\r':''});
  };
  const down=()=>d.press('ArrowDown','ArrowDown',40);
  const area='.office-center > .document-body:not([data-word-secondary])';
  const tab=i=>'.tab[data-document-id='+q(ids[i])+']';
  const control='.tab[data-active=true] .word-tab-location';
  const access='button[aria-label="访问标签页"]';
  const query='.word-tab-list input';
  const picks='.word-tab-row:not([hidden]) .word-tab-pick';
  const options='.word-draft-options';
  const wordMenu='.menu[role=menu]';
  const picker=d.picker;
  const text=selector=>evaluate('document.querySelector('+q(selector)+')?.textContent');
  const focused=()=>evaluate('document.activeElement?.ariaLabel');
  const opened=async i=>{
    await until(async()=>await activeDocument()===ids[i] && await visible(area+' .office-page') &&
      (i===2||await visible(paragraph)),'tab '+i);
    await idle();
  };
  const scrolled=()=>evaluate('document.querySelector('+q(area)+').scrollTop');
  const over=async(selector,hint)=>{
    const point=await mousePoint(selector);
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',x:point.x,y:point.y});
    await until(async()=>await text('.workbench-hint')===hint,'hint for '+selector);
    log('tooltip',{selector,hint,point});
  };
  const loc=async i=>{
    const hint=i===2?'新稿尚未保存':files[i];
    await over(control,hint);
    assert.equal(await evaluate('document.querySelector('+q(control)+').ariaLabel'),'文稿位置');
    await shot('f003-hint-'+i);await click(control);
    const open=wordMenu+' button[aria-label="打开文件位置"]';
    await d.observe(open);
    assert.equal(await evaluate('document.querySelector('+q(open)+').disabled'),i===2);
    assert.ok((await text(wordMenu)).includes(hint));
    await shot('f003-menu-'+i);await esc();await idle();
    assert.equal(await activeDocument(),ids[i]);
    log('location',{i,hint,disabled:i===2});
  };
  const state=async()=>{
    const {id,cursor,revision,dirty,path}=await d.status();
    const range=await selection();
    return {id,cursor,revision,dirty,path,range,top:await scrolled()};
  };
  const start=await state();
  await loc(1);
  const total=()=>evaluate('document.querySelectorAll(".tab[data-document-id]").length');
  const draftMenu=async phase=>{
    await click(options);await d.observe(wordMenu);
    assert.equal(await focused(),'文字');
    await down();await idle();assert.equal(await focused(),'本机上的模板…');
    await shot('f004-template-'+phase);log('template focus',{label:await focused(),tabs:await total()});
  };
  await draftMenu('back');await esc();await idle();
  assert.equal(await total(),2);assert.equal(await activeDocument(),ids[1]);
  await draftMenu('pick');await enter();await d.observe(picker);await shot('f004-picker');
  await click(picker+' button[aria-label="取消"]');
  await until(async()=>!await visible(picker),'template cancelled');
  assert.equal(await total(),2);assert.equal(await activeDocument(),ids[1]);
  const recent='.word-file-recent';
  const refresh=recent+' .word-file-refresh';
  await click('.document-ribbon:not([hidden]) .office-file-menu');
  const rows=()=>evaluate('Array.from(document.querySelectorAll('+q(recent+' > button')+'),item=>item.title)');
  await d.observe(refresh);
  const before=await rows();
  await click(refresh);await click(refresh);
  const after=await rows();
  log('refresh',{before,after,active:await activeDocument()});
  assert.deepEqual(before,[files[1],files[0]]);assert.deepEqual(after,before);
  const foldersShown=await evaluate('Array.from(document.querySelectorAll('+q(recent+' > button small')+'),item=>item.textContent)');
  assert.ok(foldersShown.every((title,i)=>title.endsWith(folders[1-i])));
  await shot('f021-refreshed');await esc();await idle();
  assert.equal(await total(),2);assert.deepEqual(await state(),start);
  await click(options);await d.observe(wordMenu);await enter();
  await until(async()=>!!await activeDocument()&&!ids.includes(await activeDocument())&&
    await visible(area+' .office-page'),'blank draft');
  ids.push(await activeDocument());await opened(2);
  assert.equal((await d.word()).blocks[0].text,'');
  assert.equal(await total(),3);
  await loc(2);
  const list=async(index)=>{
    await click(access);await d.observe(query);await idle();
    const titles=await evaluate('Array.from(document.querySelectorAll('+q(picks)+'),n=>({name:n.title,active:n.ariaCurrent,dirty:!!n.querySelector(".tab-dirty")}))');
    log('tabs',{index,titles});assert.equal(titles.length,ids.length);
    assert.deepEqual(titles.map(x=>x.active==='true'),ids.map((_,i)=>i===index));
    assert.deepEqual(titles.map(x=>x.dirty),ids.map((_,i)=>i<2));
    assert.ok(titles[0].name.includes(files[0])&&titles[1].name.includes(files[1]));
    assert.equal(await focused(),'按名称或位置筛选');
  };
  const filter=async value=>{
    await call('Input.insertText',{text:value});await idle();
    const shown=await evaluate('Array.from(document.querySelectorAll('+q(picks)+'),n=>n.title)');
    log('filter',{value,shown});assert.equal(shown.length,1);assert.ok(shown[0].includes(value));
  };
  await over(access,'访问标签页');await shot('z001-hint');
  await list(2);await shot('z001-list');await filter(folders[0]);await esc();await idle();
  assert.equal(await total(),3);assert.equal(await activeDocument(),ids[2]);
  await list(2);await filter(folders[1]);await enter();await opened(1);
  const body=(await d.word()).blocks[1],expected=body.text;
  assert.ok(expected.endsWith(marks[1]));
  await d.clickGlyph(paragraph,1);await d.select(paragraph,paragraph,1,6,true);
  const point=await mousePoint(paragraph);
  await call('Input.dispatchMouseEvent',{type:'mouseWheel',...point,deltaX:0,deltaY:92});
  await until(async()=>await scrolled()>50,'independent view scrolled');
  await idle();
  const remembered=await state();
  assert.equal(remembered.range.text,expected.slice(1,6));
  await shot('f001-before');
  await list(1);await filter(folders[0]);await click(picks);await opened(0);
  assert.ok((await d.word()).blocks[1].text.endsWith(marks[0]));await loc(0);
  await list(0);await filter('文字文稿1');await shot('z001-close');
  await click('.word-tab-row:not([hidden]) button[aria-label^="关闭"]');
  await until(async()=>await total()===2,'only draft closed');ids.pop();
  assert.equal(await activeDocument(),ids[0]);
  await list(0);await filter(folders[1]);await enter();await opened(1);
  const fromList=await state();
  log('list restore',{remembered,fromList});await shot('z001-restore');
  assert.deepEqual(fromList,remembered);
  await click(tab(0)+' button.title');await opened(0);
  await click(tab(1)+' button.title');await opened(1);
  const returned=await state();
  log('tab restore',{remembered,returned});await shot('f001-return');
  assert.deepEqual(returned,remembered);
  await d.roundtrip(w=>w.blocks[1].text===expected.slice(0,-marks[1].length),w=>w.blocks[1].text===expected);
  log('undo returned',{id:await activeDocument(),expected,state:await state()});
}
