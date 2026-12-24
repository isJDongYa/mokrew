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
import {layoutRibbonScenario} from './check-docx-ribbon-breaks-desktop.mjs';

export const flow=['docx-02-mixed-sections.docx'];
export const cells=['docx-01-operations-handbook.docx'];
export const boxes=['docx-71-spillway-textbox-dispatch.docx'];
const labels={
  lrTb:'横排',tbRl:'竖排',btLr:'将所有文字旋转 270°',tbRlV:'竖排（西文直立）',tbLrV:'竖排（从左向右）',lrTbV:'中文字符逆时针旋转 90°',
};
const dialog='dialog.word-settings[open][aria-label="文字方向选项"]';
const rib='.document-ribbon:not([hidden]) ';
const para=id=>'.document-body p[data-paragraph="'+id+'"]';
const text1='甲A1，乙W2。',text2='中B3、文C4！';
const clean=x=>JSON.parse(JSON.stringify(x));
const read=(c,fn,...args)=>c.evaluate('('+fn+')('+args.map(a=>JSON.stringify(a)).join(',')+')');
async function scenario(c,key,name){
  const projection=w=>clean({
    blocks:w.blocks.map(b=>b.type==='table'?b.rows.map(r=>r.cells.map(cell=>[cell.textDirection,cell.blocks.map(p=>p.text)])):
      [b.type,b.text,b.styleId,b.box?.direction,b.box?.paragraphs.map(p=>p.text)]),
    sections:w.sections.map(s=>[s.id,s.pageLayout]),
  });
  const d=await layoutRibbonScenario(c,key,name,projection);
  const save=async tag=>{
    await d.cold(tag,true);
    writeFileSync(join(c.savedChecklistSamples,key+'-'+tag+'.docx'),readFileSync(join(c.project,name)));
  };
  const preview=async(tag,value,scope,options)=>{
    await d.observe(dialog);
    await d.fill('direction',value);await d.idle();
    const draft=await read(c,s=>{
      const root=document.querySelector(s),panel=root.querySelector('.word-direction-example'),style=getComputedStyle(panel);
      return {scope:root.querySelector('.word-direction-scope').textContent,
        options:Array.from(root.querySelectorAll('select[name=direction] option'),n=>n.value),
        writing:style.writingMode,orientation:style.textOrientation,text:panel.textContent,tag:panel.dataset.direction};
    },dialog);
    d.note(tag+'-preview',{draft});assert.equal(draft.scope,scope);assert.equal(draft.tag,value);
    assert.equal(draft.options.length,options);assert.equal(draft.text,'甲 A1乙 B2');
    assert.equal(draft.writing,'vertical-rl');assert.equal(draft.orientation,'upright');
    await c.shot(key+'-'+tag+'-preview');
  };
  const cancel=async tag=>{
    const before=await d.status();
    await d.click(dialog+' button[aria-label=取消]');await c.until(()=>c.evaluate('!document.querySelector("dialog.word-settings[open]")'),'dialog closed');
    await d.idle();assert.equal((await d.status()).revision,before.revision);
    const focus=await d.focused();d.note(tag+'-cancelled',{focus});
    assert.deepEqual(projection(await d.word()),projection(d.original));return focus;
  };
  return {...d,save,preview,cancel};
}
function lineGeometry(id1,id2){
  const measure=id=>{
    const p=document.querySelector('.document-body p[data-paragraph="'+id+'"]'),s=getComputedStyle(p);
    const walk=document.createTreeWalker(p,NodeFilter.SHOW_TEXT),letters=[];
    while(walk.nextNode()){
      const n=walk.currentNode;
      for(let i=0;i<n.length;i++){
        const range=new Range();range.setStart(n,i);range.setEnd(n,i+1);
        const b=range.getBoundingClientRect();
        letters.push([n.data[i],b.left,b.top,b.width,b.height,getComputedStyle(n.parentElement).transform]);
      }
    }
    const b=p.getBoundingClientRect();
    return {text:p.textContent,mode:s.writingMode,orientation:s.textOrientation,x:b.left,y:b.top,letters};
  };
  return [measure(id1),measure(id2)];
}
async function flowTest(c,list,key){
  const d=await scenario(c,key,flow[0]);
  const [first,second]=d.original.blocks;
  await d.choose(0,1);
  await d.edit('mixed',async()=>{
    const id=await c.activeDocument(),revision=(await d.status()).revision;
    const command={kind:'document.batch',commands:[first,second].map((p,i)=>({kind:'word.setParagraph',paragraphId:p.id,runs:[{text:i?text2:text1}]}))};
    const r=await c.host.runtime.dispatch('tool.invoke',{workspace:c.workspace.id,name:'document_edit',input:{id,revision,command}});
    assert.ok(r.ok,r.text);
  });
  const report=[];
  for(const [code,mode]of list){
    const left=para(first.id),right=para(second.id);
    await d.select(left,right,1,5,true);
    const {after,focus}=await d.edit(code,()=>d.action('layout','文字方向',labels[mode],code));
    assert.equal(after.sections[0].pageLayout.textDirection??'lrTb',mode);
    assert.deepEqual(after.sections.slice(1),d.original.sections.slice(1));
    const pair=await read(c,lineGeometry,first.id,second.id);d.note(code+'-letters',{mode,pair,focus});
    const [a,b]=pair;assert.equal(a.text,text1);assert.equal(b.text,text2);
    if(mode==='lrTb'||mode==='lrTbV'){
      assert.equal(a.mode,'horizontal-tb');assert.ok(a.y<b.y);
      assert.ok(a.letters[0][1]<a.letters[1][1]&&a.letters[1][1]<a.letters[2][1]);
      for(const [ch,,,,,transform]of a.letters) {
        if(mode==='lrTbV'&&/[甲乙]/u.test(ch))assert.match(transform,/0, -1, 1, 0/u);
        else assert.equal(transform,'none');
      }
    }else{
      const rl=mode==='tbRlV'||mode==='tbRl',reverse=mode==='btLr';
      assert.equal(a.mode,rl?'vertical-rl':reverse?'sideways-lr':'vertical-lr');
      assert.equal(a.orientation,mode==='tbRl'||reverse?'sideways':'upright');
      assert.ok(rl?a.x>b.x:a.x<b.x);
      for(const [i,letter] of a.letters.entries())if(i)assert.ok(reverse?letter[2]<a.letters[i-1][2]:letter[2]>a.letters[i-1][2]);
    }
    const selection=await d.select(left,left,1,4,true);assert.equal(selection,text1.slice(1,4));
    await d.select(left,left,1,1);
    const cursor=async()=>{
      await d.idle();const point=await d.cursor();
      const xy=await c.evaluate('(()=>{const r=getSelection().getRangeAt(0).getBoundingClientRect();return [r.x,r.y,r.width,r.height]})()');
      return {point,xy};
    };
    const initial=await cursor(),horizontal=mode==='lrTb'||mode==='lrTbV';
    const [next,prev]=horizontal?[['ArrowRight',39],['ArrowLeft',37]]:mode==='btLr'?[['ArrowUp',38],['ArrowDown',40]]:[['ArrowDown',40],['ArrowUp',38]];
    await d.press(next[0],next[0],next[1]);const forward=await cursor();
    await d.press(prev[0],prev[0],prev[1]);const backward=await cursor();
    d.note(code+'-caret',{selection,initial,forward,backward});
    assert.deepEqual([initial,forward,backward].map(x=>x.point?.offset),[1,2,1]);
    assert.equal(initial.point.id,first.id);assert.equal(backward.point.id,first.id);
    const axis=horizontal?0:1;
    assert.ok(mode==='btLr'?forward.xy[axis]<initial.xy[axis]:forward.xy[axis]>initial.xy[axis]);
    assert.deepEqual(backward.xy,initial.xy);
    await d.save(code);report.push(code);
  }
  d.finish(...report);
}
export const upright=c=>flowTest(c,[['L026','tbRlV'],['L027','tbLrV'],['L025','lrTb']],'flow-upright');
export const sideways=c=>flowTest(c,[['L028','tbRl'],['L029','btLr'],['L030','lrTbV']],'flow-turned');
export async function section(c){
  const d=await scenario(c,'direction-section',flow[0]);
  await d.choose(0,2);
  const open=phase=>d.action('layout','文字方向','文字方向选项',phase+'-options');
  await open('cancel');await d.preview('section','tbRlV','当前节',6);
  const focus=await d.cancel('section');assert.equal(focus.point?.id,d.original.blocks[0].id);assert.equal(focus.point.offset,2);
  await open('confirm');await d.preview('apply','tbRlV','当前节',6);
  const {after}=await d.edit('section',d.submit);
  assert.equal(after.sections[0].pageLayout.textDirection,'tbRlV');assert.deepEqual(after.sections.slice(1),d.original.sections.slice(1));
  await d.save('section');d.finish('L031');
}
export async function cell(c){
  const d=await scenario(c,'direction-cell',cells[0]);
  const table=w=>w.blocks.find(b=>b.type==='table');
  const a=table(d.original).rows[0].cells[0],target=para(a.blocks[0].id);
  const select=async()=>{
    await d.clickGlyph(target,1);await d.idle();await d.tab('layout');
    await d.observe(rib+'button[aria-label=文字方向]:disabled');
    await d.tab('table');await d.button('文字方向选项');
  };
  await select();await d.preview('cell','tbRlV','所选单元格',5);
  const focus=await d.cancel('cell');assert.equal(focus.point?.id,a.blocks[0].id);assert.equal(focus.point.offset,1);
  await select();await d.preview('apply','tbRlV','所选单元格',5);
  const {after}=await d.edit('cell',d.submit);
  const changed=table(after).rows[0].cells[0];assert.equal(changed.textDirection,'tbRlV');
  assert.deepEqual(changed.blocks.map(p=>p.text),a.blocks.map(p=>p.text));
  assert.deepEqual(table(after).rows[0].cells[1],table(d.original).rows[0].cells[1]);
  assert.deepEqual(after.sections,d.original.sections);
  await d.save('cell');d.finish('L031');
}
export async function box(c){
  const d=await scenario(c,'direction-box',boxes[0]);
  const box=id=>'.document-body [data-word-text-box="'+id+'"]';
  const choose=async id=>{
    const s=box(id);
    await d.observe(s);
    const p=await read(c,s=>{
      const n=document.querySelector(s);n.scrollIntoView({block:'center'});
      const b=n.getBoundingClientRect();
      return [1,2,4].map(y=>({x:b.left+b.width/3,y:b.top+y})).find(p=>document.elementFromPoint(p.x,p.y)?.closest('.word-text-box')===n);
    },s);assert.ok(p);
    for(const type of ['mousePressed','mouseReleased'])await c.call('Input.dispatchMouseEvent',{type,...p,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1});
    await d.observe(s+'[data-selected]');await d.tab('word-text-box');
  };
  assert.equal(d.original.blocks.find(b=>b.drawingId==='73').box.direction,'vert270');
  await choose('71');await d.observe(rib+'button[aria-label=文字方向选项]:disabled');
  await choose('73');await d.tab('layout');await d.observe(rib+'button[aria-label=文字方向]:disabled');await d.tab('word-text-box');
  await d.button('文字方向选项');await d.preview('box','eaVert','当前文本框',3);
  await d.cancel('box');await d.observe(box('73')+'[data-selected]');
  await d.button('文字方向选项');await d.preview('apply','eaVert','当前文本框',3);
  const {after}=await d.edit('box',d.submit);
  const drawing=(w,id)=>w.blocks.find(b=>b.drawingId===id);
  assert.equal(drawing(after,'73').box.direction,'eaVert');
  const assigned=new Set();
  for(const id of ['71','72']){
    const actual=drawing(after,id),expected=structuredClone(drawing(d.original,id));
    for(const [i,p] of expected.box.paragraphs.entries()){
      const nativeId=actual.box.paragraphs[i].nativeId;
      if(nativeId!==undefined&&p.nativeId===undefined){
        assert.match(nativeId,/^[A-F0-9]{8}$/u);assert.ok(!assigned.has(nativeId));assigned.add(nativeId);
        p.nativeId=nativeId;
      }
    }
    assert.deepEqual(actual,expected);
  }
  d.note('assigned',{ids:[...assigned]});
  assert.deepEqual(after.sections,d.original.sections);
  await d.save('box');
  const value=await read(c,s=>{
    const node=document.querySelector(s+' .word-text-box-story'),style=getComputedStyle(node);
    return {text:node.textContent,mode:style.writingMode,orientation:style.textOrientation};
  },box('73'));
  assert.deepEqual(value,{text:'Watcher',mode:'vertical-rl',orientation:'upright'});d.note('vertical',{value});d.finish('L031');
}
