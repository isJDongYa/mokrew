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
import {probe} from './check-docx-page-geometry-desktop.mjs';
import {session} from './check-docx-shape-drawing-desktop.mjs';

export const samples=['docx-53-cedar-well-east-asian-typography.docx'];
const id='word:para:00005302';
const host='.document-body .office-page p[data-paragraph="'+id+'"]';
const frame=host+' .word-drop-cap',form='.form-popover ';
const submit=form+'button[type=submit]';
const story='(Example) 记录竖排甲乙交班。'+'交班前请核对设备状态和各岗位签到记录。'.repeat(10);
const seed=xml=>xml.replace('记录竖排甲乙交班',story);

export async function dropVariants(c){
  const key=process.env.MOKREW_DOCX_SCENARIO,name=samples[0],remove=key==='initialRestore';
  probe(c,name).prepare(seed);
  const {d,t,note,history,wait}=await session(c,key,name);
  await c.resize(1840,980);await d.idle();
  const read=async()=>{
    const rows=(await t.read({scope:'body',limit:5})).items.slice(0,4);
    const items=[];
    for(const row of rows){
      const {id,text,paragraphFormat,runs}=await t.read({scope:'paragraph',id:row.id});
      items.push({id,text,paragraphFormat,runs:runs.map(r=>[r.text,r.fontFamily,r.bold,r.color])});
    }
    return items;
  };
  let state=await read(),depth=(await d.status()).cursor;
  const before=state;note('source',{before});assert.equal(before[1].text,story);
  const open=async variant=>{
    await d.clickGlyph(host,5);await d.idle();
    await d.click('.document-ribbon:not([hidden]) [data-office-tab=insert]');await d.tool('首字下沉');
    await d.observe(submit);
    const draft=await d.node(form.trim(),'Array.from(n.querySelectorAll("input,select"),x=>[x.ariaLabel,x.value])');
    note('dialog-'+variant,{draft});
    const change=(label,value)=>d.change(form+'[aria-label="'+label+'"]',value);
    await change('首字放置',variant);
    if(variant==='none')assert.ok(await d.node(form+'input','n.disabled'));
    else {
      await change('首字字体',variant==='drop'?'Georgia':'Arial');
      await change('下沉行数',variant==='drop'?2:4);
      await change('距正文（pt）',variant==='drop'?3.5:7);
    }
  };
  const inspect=async(label,variant)=>{
    if(variant==='none'){
      assert.equal(await d.node(frame,'!!n'),false);assert.equal(state[1].id,id);
      assert.equal(state[1].text,story);assert.deepEqual(state[2],before[2]);await c.shot(label);return;
    }
    await d.observe(frame);
    const appearance=await d.node(frame,`(()=>{
      const b=n.getBoundingClientRect(),p=n.parentElement.getBoundingClientRect(),style=getComputedStyle(n);
      const letter=getComputedStyle(n.querySelector('.word-run')??n.querySelector('.word-drop-letter'));
      const iterator=document.createTreeWalker(n.parentElement,NodeFilter.SHOW_TEXT);
      while(iterator.nextNode())if(!n.contains(iterator.currentNode)&&iterator.currentNode.textContent.length)break;
      const range=document.createRange();range.setStart(iterator.currentNode,0);range.setEnd(iterator.currentNode,1);
      const first=range.getBoundingClientRect(),scale=p.width/n.parentElement.offsetWidth;
      return {letter:n.textContent,variant:n.dataset.wordDropCapVariant,position:style.position,font:letter.fontFamily,
        height:b.height/scale,x:(b.x-p.x)/scale,left:(first.x-p.x)/scale,gap:(first.x-b.right)*.75/scale,
        lines:style.getPropertyValue('--word-drop-lines'),distance:style.getPropertyValue('--word-drop-spacing')};
    })()`);
    note(label,{appearance});await c.shot(label);
    const margin=variant==='margin',lines=margin?4:2,spacing=margin?7:3.5;
    assert.equal(appearance.letter,'(');assert.equal(appearance.variant,variant);
    assert.equal(appearance.lines,String(lines));assert.equal(appearance.distance,spacing+'pt');
    assert.ok(appearance.height>lines*10);assert.match(appearance.font,margin?/Arial/u:/Georgia/u);
    assert.ok(Math.abs(appearance.gap-spacing)<1);
    assert.equal(appearance.x<0,margin);assert.equal(appearance.left>2,!margin);
    assert.deepEqual(state[1].paragraphFormat.dropCap,{variant,lines,spacing});
    assert.equal(state[2].id,id);assert.equal(state[1].text+state[2].text,story);
    assert.deepEqual(state[0],before[0]);assert.deepEqual(state[3],before[2]);
  };
  await open('drop');await d.press('Escape','Escape',27);await d.idle();
  assert.deepEqual(await read(),state);assert.equal((await d.status()).cursor,depth);
  for(const variant of remove?['drop','margin','none']:['drop','margin']){
    const old=state;
    await open(variant);await c.shot(variant+'-draft');await d.click(submit);
    await wait(depth+1);await d.idle();state=await read();note(variant,{state});
    await inspect('paper-'+variant,variant);
    if(variant==='margin')assert.equal(state[1].id,old[1].id);
    await history('撤销',depth);assert.deepEqual(await read(),old);
    await history('重做',++depth);assert.deepEqual(await read(),state);
  }
  await t.pages('live');await t.reopen();await t.pages('reopened');
  assert.deepEqual(await read(),state);await inspect('reopened',remove?'none':'margin');c.passed('UI-T152',key);
}
