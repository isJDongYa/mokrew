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
import {open,q,book,action,ribbon} from './check-docx-story-paper-desktop.mjs';
import {clickWordRibbon} from './docx-ribbon-controls.mjs';
export {book};

const mac=process.platform==='darwin';
const panel='.office-command-search',dialog='dialog.word-settings[open]';
const tab=id=>ribbon+' [data-office-tab="'+id+'"]';
const button=label=>' button[aria-label='+q(label)+']';
const btn=(scope,label)=>scope+button(label)+':enabled';
const menu='.word-watermark-menu';
const fields=()=>Object.fromEntries([...document.querySelectorAll('dialog.word-settings[open] [name]')].map(n=>[n.name,n.type==='checkbox'?n.checked:n.value]));
const labels=['段落…','插入水印…','插入目录'];
const selected=()=>{
  const s=getSelection();
  const at=(node,n)=>{
    const el=(node.nodeType===1?node:node.parentElement)?.closest('[data-paragraph]');
    if(!el)return null;
    const prefix=new Range();prefix.selectNodeContents(el);prefix.setEnd(node,n);
    return {id:el.dataset.paragraph,offset:prefix.toString().length+Number(el.dataset.wordFragmentStart??0)};
  };
  return {text:s.toString(),direction:s.direction,anchor:at(s.anchorNode,s.anchorOffset),focus:at(s.focusNode,s.focusOffset)};
};
async function setup(c,i,prepare){
  const key='q00'+(i+1),t=await open(c,book[0],key,prepare),{d}=t;
  const read=fn=>c.evaluate('('+fn+')()');
  const status=await d.status();
  const original=t.word.blocks[4],line=d.line(original.id.split(':').at(-1));
  const select=async()=>{
    await d.clickGlyph(line,2);
    await d.select(line,line,i===0?2:0,i===0?6:0,i===0);
    const pos=await read(selected);t.log('selected',{pos,original:original.text,format:original.paragraphFormat});
    assert.deepEqual(pos.focus,{id:original.id,offset:i===0?2:0});
    if(i===0){assert.equal(pos.text,original.text.slice(2,6));assert.equal(pos.direction,'backward')}
    return pos;
  };
  const search=async tag=>{
    await t.button('查找命令');await d.observe(panel+' input:focus');
    const list=await read(()=>{
      const el=document.querySelector('.office-command-search');
      return {value:el.querySelector('input').value,heading:el.querySelector('strong')?.innerText,
        buttons:[...el.querySelectorAll('button')].map(b=>({title:b.ariaLabel,enabled:!b.disabled,
          detail:b.querySelector('small')?.textContent,shortcut:b.getAttribute('aria-keyshortcuts')}))};
    });
    t.log(tag,{list});
    assert.equal(list.value,'');assert.equal(list.heading,'推荐的操作');
    assert.deepEqual(list.buttons.map(b=>b.title),labels);
    assert.equal(list.buttons[0].detail,mac?'⌥⌘M':'Ctrl+Alt+M');assert.equal(list.buttons[0].shortcut,mac?'Alt+Meta+M':'Control+Alt+M');
    assert.ok(list.buttons[i].enabled);
    await c.shot(key+'-'+tag);
    await t.click(btn(panel,labels[i]));
    await d.observe(tab(['home','layout','reference'][i])+'[aria-selected=true]');
    await c.until(()=>c.evaluate('!document.querySelector(".office-command-search")'),'search dismissed');
  };
  const cancel=async()=>{
    await t.click(btn(dialog,'取消'));
    await c.until(()=>c.evaluate('!document.querySelector(".word-watermark-menu,.word-settings,.office-command-search,.office-group-popup")'),'no remaining overlays');
    const after=await d.status();
    assert.deepEqual([after.cursor,after.revision,after.dirty],[status.cursor,status.revision,status.dirty]);
    t.log('cancel',{cursor:after.cursor,revision:after.revision,selection:await read(selected)});
  };
  return {...t,search,select,cancel,read,original,line};
}

export async function paragraph(c){
  const t=await setup(c,0),{d}=t;
  const pos=await t.select();
  const initial=async stage=>{
    await d.observe(dialog+'[aria-label="段落设置"]');
    const values=await t.read(fields);t.log(stage,{values});
    assert.equal(values.alignment,'left');
    assert.equal(Number(values.spaceAfter),t.original.paragraphFormat.spaceAfter);
    assert.equal(values.lineSpacing,'1.18');
    return values;
  };
  await t.click(action('段落设置')+'.word-settings-launcher');
  const home=await initial('launcher');await t.cancel();
  assert.deepEqual(await t.read(selected),pos);
  await t.search('recommended');
  assert.deepEqual(await initial('from search'),home);
  await d.fill('alignment','center');await c.shot('q001-draft');await t.cancel();
  assert.deepEqual(await t.read(selected),pos);
  await d.press('m','KeyM',77,mac?5:3);
  assert.deepEqual(await initial('shortcut'),home);await t.cancel();
  assert.deepEqual(await t.read(selected),pos);
  await d.clickGlyph(t.line,3);await t.idle();
  const caret=await t.read(selected);assert.equal(caret.focus.offset,3);
  await d.press('m','KeyM',77,mac?5:3);
  assert.deepEqual(await initial('shortcut at caret'),home);await t.cancel();
  assert.deepEqual(await t.read(selected),caret);
  await t.select();await t.search('confirm');await d.fill('alignment','right');await t.edit(d.submit);
  const check=async(stage,on)=>{
    const w=await d.word(),target=w.blocks[4];
    t.log(stage,{id:target.id,alignment:target.paragraphFormat.alignment});
    assert.equal(target.paragraphFormat.alignment,on?'right':t.original.paragraphFormat.alignment);
    assert.deepEqual(w.blocks.map(p=>p.text),t.word.blocks.map(p=>p.text));
    assert.deepEqual(w.blocks[5].paragraphFormat,t.word.blocks[5].paragraphFormat);
  };
  await check('applied',true);await t.round(stage=>check(stage,stage==='redo'));
  await t.save();await check('reopened',true);await c.shot('q001-reopened');c.passed('UI-Q001');
}
export async function watermark(c){
  const t=await setup(c,1),{d}=t;
  const customize=async stage=>{
    await t.click(btn(menu,'点击添加'));
    await d.observe(dialog+'[aria-label="文字水印"]');
    for(const [name,value]of Object.entries({text:'北湾核准',scope:'section',opacity:37,rotation:-22,color:'#234567'}))await d.fill(name,value);
    const mark=await t.read(()=>{
      const el=document.querySelector('.word-watermark-text-sample'),page=el.parentElement.getBoundingClientRect(),r=el.getBoundingClientRect();
      return {text:el.textContent,opacity:el.style.opacity,rotation:el.style.transform,color:el.style.color,
        x:Math.round(100*(r.left+r.width/2-page.left)/page.width),y:Math.round(100*(r.top+r.height/2-page.top)/page.height)};
    });
    const state=await t.read(fields);t.log(stage,{mark,state});await c.shot('q002-'+stage);
    assert.equal(state.scope,'section');assert.equal(mark.text,'北湾核准');assert.equal(mark.opacity,'0.37');assert.equal(mark.rotation,'rotate(-22deg)');
    return {mark,state};
  };
  await t.select();
  const openPage=async()=>{
    await t.click(tab('layout'));
    await clickWordRibbon(c,'button.office-action[aria-label="水印"]:enabled');
    await d.observe(menu);
  };
  await openPage();const fromPage=await customize('page');await t.cancel();
  const marks=w=>w.sections.flatMap((s,index)=>s.headers.flatMap(h=>(h.watermarks??[]).map(m=>[index,m.text,m.rotation,m.opacity])));
  assert.equal(marks(await d.word()).length,0);
  await t.select();await t.search('recommended');
  assert.deepEqual(await customize('draft'),fromPage);await t.cancel();
  await t.select();await t.search('confirm');
  assert.deepEqual(await customize('preview'),fromPage);
  await t.edit(d.submit);
  const check=async(stage,on)=>{
    const word=await d.word(),values=marks(word);
    const centers=await t.read(()=>Array.from(document.querySelectorAll('.document-body .office-page [data-word-watermark]'),el=>{
      const page=el.closest('.office-page').getBoundingClientRect(),r=el.getBoundingClientRect();
      return {text:el.textContent,opacity:getComputedStyle(el).opacity,rotate:el.style.transform,
        x:(r.left+r.width/2-page.left)/page.width,y:(r.top+r.height/2-page.top)/page.height};
    }));
    t.log(stage,{values,centers});
    assert.equal(centers.length>0,on);assert.equal(values.length>0,on);
    for(const [index,text] of values){assert.equal(index,0);assert.equal(text,'北湾核准')}
    for(const x of centers){
      assert.ok(Math.abs(x.x-.5)<.003 && Math.abs(x.y-.5)<.003);
      assert.equal(x.text,'北湾核准');assert.equal(x.opacity,'0.37');assert.ok(x.rotate.includes('rotate(-22deg)'));
    }
    assert.deepEqual(word.blocks.map(p=>p.text),t.word.blocks.map(p=>p.text));
  };
  await check('applied',true);await t.round(stage=>check(stage,stage==='redo'));
  await t.save();await check('reopened',true);await c.shot('q002-reopened');c.passed('UI-Q002');
}

export const contents=c=>insert(c,0);
export const contentsMiddle=c=>insert(c,6);
async function insert(c,offset){
  const levels=xml=>xml
    .replace('w:val="Heading1"/></w:pPr><w:r><w:t>数据核对<','w:val="Heading2"/></w:pPr><w:r><w:t>数据核对<')
    .replace('w:val="Heading1"/></w:pPr><w:r><w:t>巡检路线<','w:val="Heading3"/></w:pPr><w:r><w:t>巡检路线<');
  const t=await setup(c,2,offset?levels:undefined),{d}=t;
  if(offset)assert.deepEqual(t.word.blocks.filter(p=>p.outlineLevel<3).map(p=>p.outlineLevel),[0,1,2,0,0]);
  const original=t.original.text;
  await t.select();
  if(offset)await d.select(t.line,t.line,offset,offset);
  await t.search('recommended');await d.observe(dialog+'[aria-label="目录设置"]');
  const initial=await t.read(fields);
  assert.equal(initial.depth,'3');assert.equal(initial.leader,'dot');assert.ok(initial.right&&initial.pages);
  await d.fill('depth','2');await d.fill('leader','hyphen');
  const preview=await t.read(()=>Array.from(document.querySelector('.word-contents-preview').children,n=>
    [n.firstElementChild?.innerText,n.style.paddingInlineStart,n.querySelector('i')?.style.borderBottomStyle]));
  const headings=t.word.blocks.filter(b=>b.type==='paragraph'&&b.outlineLevel<2&&b.text?.trim());
  t.log('options',{offset,initial,preview,headings:headings.map(p=>[p.id,p.text,p.outlineLevel])});
  assert.ok(headings.length);assert.deepEqual(preview.map(r=>r[0]),headings.map(p=>p.text.trim()));
  assert.ok(preview.every(row=>row[2]==='dashed'));
  await c.shot('q003-options');
  await t.edit(d.submit);
  const projection=async(stage,inserted,typed=false)=>{
    const w=await d.word(),tables=w.contentsTables??[],table=tables[0];
    assert.equal(tables.length,inserted?1:0);
    if(!inserted){
      assert.deepEqual(w.blocks.map(p=>p.text),t.word.blocks.map(p=>p.text));t.log(stage,{removed:true});return;
    }
    const group=w.blocks.filter(b=>table.paragraphIds.includes(b.id));
    // The generated closing field delimiter has its own empty paragraph.
    assert.equal(group.at(-1).text,'');assert.ok(!group.at(-1).styleId);
    const rows=group.slice(0,-1);
    const start=w.blocks.findIndex(b=>table.ownerParagraphIds.includes(b.id));
    const end=w.blocks.findLastIndex(b=>table.ownerParagraphIds.includes(b.id));
    const next=w.blocks[end+1];
    t.log(stage,{start,end,rows:rows.map(r=>[r.text,r.styleId,r.paragraphFormat.tabStops]),next:[next.id,next.text],cursor:await d.cursor()});
    assert.equal(start,4+Number(offset>0));assert.equal(next.text,(typed?'续':'')+original.slice(offset));
    if(offset)assert.equal(w.blocks[4].text,original.slice(0,offset));
    assert.equal(rows.length,headings.length);assert.equal(end-start,rows.length);
    for(const [i,row] of rows.entries()){
      const b=headings[i],tab=row.paragraphFormat.tabStops.at(-1);
      assert.equal(row.styleId,'TOC'+(b.outlineLevel+1));
      assert.equal(row.text.split('\t')[0],b.text.trim());assert.match(row.text,/\t\d+$/u);
      assert.equal(tab.alignment,'right');assert.equal(tab.leader,'hyphen');
    }
    return next;
  };
  const next=await projection('inserted',true);
  const point=await d.cursor();
  assert.equal(point?.id,next.id);assert.equal(point.offset,0);
  await t.edit(()=>d.typing('续'));await projection('typed',true,true);
  await t.round(stage=>projection('typing '+stage,true,stage==='redo'));
  await d.history('撤销');await t.wait(1);
  await t.round(stage=>projection('contents '+stage,stage==='redo'));
  await d.history('重做');await t.wait(2);
  await t.save();await projection('reopened',true,true);await c.shot('q003-reopened');c.passed('UI-Q003');
}
