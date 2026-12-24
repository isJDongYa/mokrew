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
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {layoutRibbonScenario} from './check-docx-ribbon-breaks-desktop.mjs';

export const book=['docx-01-operations-handbook.docx'];
const clean=x=>JSON.parse(JSON.stringify(x));
const read=(c,fn,...args)=>c.evaluate('('+fn+')('+args.map(a=>JSON.stringify(a)).join(',')+')');
const captions={off:'无行号',continuous:'连续',newPage:'每页重新开始',newSection:'每节重新开始',single:'禁止用于当前段落',blank:'空行不显示行号',options:'行编号选项…'};
const menu='.menu[role=menu] ';
const format=w=>clean({
  blocks:w.blocks.map(b=>[b.type,b.text,b.styleId,b.paragraphFormat?.suppressLineNumbers===true]),
  sections:w.sections.map(s=>[s.startBlockIndex,s.endBlockIndex,s.pageLayout]),
});
async function scene(c,name){
  const key='line-'+name,d=await layoutRibbonScenario(c,key,book[0],format);
  const marks=async tag=>{
    const state=await read(c,()=>[...document.querySelectorAll('.document-body .office-page[data-document-page]')].map(page=>{
      const box=page.getBoundingClientRect();
      const marks=[...page.querySelectorAll('[data-word-line-number]')].map(n=>{
        const b=n.getBoundingClientRect();
        return {line:+n.dataset.wordLineNumber,source:n.dataset.wordLineSource,x:b.left-box.left,y:b.top-box.top};
      });
      return {page:+page.dataset.documentPage,width:box.width,height:box.height,rails:page.querySelectorAll('.word-line-numbers').length,marks};
    }));
    d.note(tag+'-rails',{state});
    for(const p of state)for(const m of p.marks)assert.ok(m.x>0&&m.y>=0&&m.x<p.width&&m.y<p.height,JSON.stringify(m));
    return state;
  };
  const choose=async(tag,expected,click,checked)=>{
    if(c.nativeRail){
      const flags=Object.fromEntries(Object.entries(checked??{}).map(([id,on])=>[captions[id],on]));
      const expectedState={...flags,...Object.fromEntries(['off','continuous','newPage','newSection'].map(id=>[captions[id],id===expected]))};
      await c.nativeRail('行号',click?captions[click]:'dismiss',expectedState);
      d.note(tag+'-selected',{expectedState,action:click});await d.idle();return;
    }
    await d.open('layout','行号',tag);
    const items=await read(c,s=>[...document.querySelectorAll(s+'button')].map(b=>({label:b.ariaLabel,role:b.getAttribute('role'),
      checked:b.getAttribute('aria-checked'),disabled:b.disabled})),menu);
    d.note(tag+'-selected',{items});
    assert.deepEqual(items.filter(i=>i.role==='menuitemradio'&&i.checked==='true').map(i=>i.label),[captions[expected]]);
    for(const [id,v] of Object.entries(checked??{})){
      const entry=items.find(i=>i.label===captions[id]);
      assert.equal(entry.role,'menuitemcheckbox');assert.equal(entry.checked,String(v));
    }
    if(click)await d.click(menu+'button[aria-label="'+captions[click]+'"]:enabled');
    else {await d.press('Escape','Escape',27);await d.idle()}
  };
  const set=(tag,expected,next,checked)=>d.edit(tag,()=>choose(tag,expected,next,checked));
  const save=async(tag,more=false)=>{
    const before=await marks(tag),cold=await d.cold(tag,more);
    const snapshot=state=>state.map(({page,rails,marks})=>[page,rails,marks.map(m=>[m.line,m.source])]);
    assert.deepEqual(snapshot(await marks(tag+'-cold')),snapshot(before));
    const bytes=readFileSync(join(c.project,book[0])),file=key+'-'+tag+'.docx';
    writeFileSync(join(c.savedChecklistSamples,file),bytes);
    d.note(tag+'-file',{file,hash:createHash('sha256').update(bytes).digest('hex')});
    return cold;
  };
  return {...d,marks,chooseLine:choose,set,save};
}
const through=(state,n)=>state.slice(0,n).flatMap(p=>p.marks);
function sequential(ms,start=1){
  assert.ok(ms.length>1);ms.forEach((m,i)=>assert.equal(m.line,i+start));
}
export async function continuous(c){
  const d=await scene(c,'continuous');
  await d.choose(4,3);await d.set('continuous','off','continuous');
  const initial=await d.marks('active'),top=through(initial,2);
  assert.ok(initial[0].marks.length&&initial[1].marks.length);sequential(top);
  const tracked=d.original.blocks[8].id,begin=top.find(m=>m.source===tracked).line;
  await d.choose(5,0);
  const split=await d.edit('one-new-line',()=>d.press('Enter','Enter',13));
  assert.equal(split.after.blocks.length,d.original.blocks.length+1);
  const current=through(await d.marks('after-split'),2);sequential(current);
  assert.equal(current.find(m=>m.source===tracked).line,begin+1);
  if(c.nativeRail){
    await d.travel('撤销',split.depth,split.before);
    const restored=through(await d.marks('after-removal'),2);sequential(restored);
    assert.equal(restored.find(m=>m.source===tracked).line,begin);
    await d.travel('重做',split.depth+1,split.after);
  }
  await d.save('L052',true);
  await d.choose(4,3);
  const {after,before}=await d.set('off','continuous','off');
  assert.deepEqual(format(after).blocks,format(before).blocks);
  assert.equal(after.sections[0].pageLayout.lineNumbering,undefined);
  await d.choose(4,3);await d.chooseLine('off-confirmed','off');
  assert.ok((await d.marks('off')).every(p=>p.rails===0&&!p.marks.length));
  await d.save('L051');d.finish('L051','L052');
}
export async function exceptions(c){
  const d=await scene(c,'exceptions');
  await d.choose(4,3);await d.set('continuous','off','continuous');
  const selected=await d.choose(7,3),before=await d.marks('before');
  assert.ok(before[1].marks.some(m=>m.source===selected.id));
  const {after}=await d.set('single','continuous','single',{single:false});
  assert.deepEqual(after.blocks.filter(b=>b.paragraphFormat?.suppressLineNumbers).map(b=>b.id),[selected.id]);
  const one=await d.marks('after');
  assert.deepEqual(one.flatMap(p=>p.marks.map(m=>m.source)),before.flatMap(p=>p.marks.filter(m=>m.source!==selected.id).map(m=>m.source)));
  sequential(through(one,2));
  await d.choose(7,3);await d.chooseLine('one-checked','continuous',null,{single:true});
  await d.save('L055',true);await d.choose(5,0);
  const {after:split}=await d.edit('empty',()=>d.press('Enter','Enter',13));
  const blank=split.blocks[5],next=split.blocks[6];assert.equal(blank.text,'');
  const shown=through(await d.marks('empty-shown'),2);sequential(shown);
  const no=shown.find(m=>m.source===blank.id).line;assert.equal(shown.find(m=>m.source===next.id).line,no+1);
  await d.choose(6,1);const hidden=await d.set('blank','continuous','blank',{blank:false});
  assert.equal(hidden.after.blocks[5].paragraphFormat.suppressLineNumbers,true);
  const filtered=through(await d.marks('empty-hidden'),2);sequential(filtered);
  assert.ok(!filtered.some(m=>m.source===blank.id));assert.equal(filtered.find(m=>m.source===next.id).line,no);
  await d.choose(6,1);await d.chooseLine('blank-checked','continuous',null,{blank:true});
  await d.save('L056');d.finish('L055','L056');
}

async function options(c,d,tag,mode,values,apply){
  await d.chooseLine(tag,mode,'options');
  const form='.form-popover form';
  await d.observe(form);await d.idle();
  const status=await read(c,(selector,data)=>{
    const node=document.querySelector(selector),fields=[...node.querySelectorAll('input,select')];
    const current=Object.fromEntries(fields.map(e=>[e.ariaLabel,e.value]));
    for(const [label,value] of Object.entries(data)){
      const input=fields.find(f=>f.ariaLabel===label);if(!input||input.disabled)throw new Error(label);
      input.value=String(value);
      for(const type of ['input','change'])input.dispatchEvent(new Event(type,{bubbles:true}));
    }
    return {current,changed:Object.fromEntries(fields.map(e=>[e.ariaLabel,e.value])),valid:node.checkValidity()};
  },form,values);
  d.note(tag+'-form',status);assert.ok(status.valid);await c.shot('lines-'+tag+'-form');
  if(apply)return d.edit(tag,()=>d.click('.form-popover button[type=submit]'));
  const before=await d.word(),depth=(await d.status()).cursor;
  await d.press('Escape','Escape',27);await d.idle();
  assert.ok(await read(c,s=>!document.querySelector(s),form));assert.equal((await d.status()).cursor,depth);
  assert.deepEqual(format(await d.word()),format(before));
  return status;
}
export async function page(c){
  const d=await scene(c,'page');
  const p=await d.choose(4,3),prior=(await d.pieces(p))[0];
  const switched=await d.set('each','off','newPage');
  if(c.nativeRail){
    const rect=(await d.pieces(p))[0];
    const start=(await d.marks('new-page'))[1].marks.find(m=>m.source===p.id);
    d.note('selection-and-margin',{prior,rect,start,focus:switched.focus});
    assert.deepEqual([switched.focus.point?.id,switched.focus.point?.offset],[p.id,3]);
    assert.ok(start.x>0&&start.x<rect.x);assert.equal(prior.x,rect.x);
  }
  await d.choose(4,3);
  await options(c,d,'start','newPage',{'起始行号':8,'行号重启位置':'newPage'},true);
  async function check(tag){
    const state=await d.marks(tag);
    for(const [i,p] of state.entries()){
      const first=p.marks[0];assert.ok(first);
      assert.equal(first.line,8,'page '+(i+1));
    }
    return state;
  }
  const before=await check('initial');
  const input='临时观察数据用于复核新页行号及实际页数的变化。'.repeat(105);
  await d.choose(5,2);
  const grown=await d.edit('grow',()=>c.call('Input.insertText',{text:input}));
  assert.ok(grown.after.blocks[5].text.includes(input));
  const after=await check('new-content');assert.ok(after.length>before.length);
  await d.choose(5,3);
  const shrink=await d.edit('remove',()=>d.press('Backspace','Backspace',8));
  assert.equal(shrink.after.blocks[5].text.length,grown.after.blocks[5].text.length-1);
  await check('removed');await d.save('L053');d.finish('L053');
}
export async function section(c){
  const d=await scene(c,'section');
  await d.choose(4,2);await d.set('each','off','newSection');
  await d.choose(4);
  const split=await d.edit('split',()=>d.action('layout','分隔符','分节符（连续）','same'));
  assert.equal(split.after.sections.length,2);
  const [one,two]=split.after.sections;
  assert.equal(two.pageLayout.sectionStart,'continuous');assert.equal(one.pageLayout.lineNumbering.restart,'newSection');
  assert.equal(two.pageLayout.lineNumbering.restart,'newSection');
  const state=await d.marks('split');
  const first=split.after.blocks[two.startBlockIndex].id;
  const index=state[1].marks.findIndex(m=>m.source===first);
  assert.ok(index>0);assert.ok(state[1].marks[index-1].line>1);
  sequential([...state[1].marks.slice(index),...state[2].marks]);
  await d.save('L054',true);
  await d.choose(6,3);
  const opts={'起始行号':8,'行号显示间隔':2,'行号与正文间距（pt）':16,'行号重启位置':'newSection'};
  const entry=await options(c,d,'adjust','newSection',opts,true);
  assert.deepEqual(entry.after.sections[0].pageLayout,one.pageLayout);
  const numbering=entry.after.sections[1].pageLayout.lineNumbering;
  assert.deepEqual([numbering.start,numbering.countBy,numbering.distance,numbering.restart],[7,2,16,'newSection']);
  const expected=await d.marks('adjusted');
  const display=[...expected[1].marks.slice(index),...expected[2].marks];assert.ok(display.length>2);
  display.forEach((m,i)=>assert.equal(m.line,8+i*2));
  await d.choose(6,3);
  const cancelled=await options(c,d,'cancel','newSection',{'起始行号':27,'行号显示间隔':3,'行号重启位置':'continuous'},false);
  assert.deepEqual(cancelled.current,Object.fromEntries(Object.entries(opts).map(([k,v])=>[k,String(v)])));
  assert.deepEqual(await d.marks('cancelled'),expected);
  await d.save('L057');d.finish('L054','L057');
}
