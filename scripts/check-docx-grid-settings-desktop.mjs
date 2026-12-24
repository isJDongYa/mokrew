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
import {gridFiles} from './check-docx-flow-metrics-desktop.mjs';
import {open,q,ribbon,values} from './check-docx-story-paper-desktop.mjs';
import {gridDocument,gridId} from './docx-grid-samples.mjs';
import {clickWordRibbon} from './docx-ribbon-controls.mjs';

export {gridFiles};
const ids=[1,7,8,9,10].map(gridId);
const popup='.form-popover form';
const field=label=>popup+' [aria-label='+q(label)+']';
const compact={type:field('网格类型'),pitch:field('网格行距（pt）'),space:field('附加字距（pt）')};
const dialog='dialog.word-settings[open][aria-label="页面设置"]';
const full={type:dialog+' [name=grid]',pitch:dialog+' [name=pitch]',space:dialog+' [name=charSpace]'};
const source=[
  [24.05,6144],[23,undefined],[23,0],[22.5,8192],[20.5,-2048],
];

function view(ids){
  return ids.map(id=>{
    const p=document.querySelector('.document-body .office-page p[data-paragraph="'+id+'"]');
    const run=p?.querySelector('.word-run');
    if(!run)return null;
    return {id,pitch:Number(p.dataset.wordGridPitch),space:(parseFloat(getComputedStyle(run).letterSpacing)||0)*.75};
  });
}

function archive(parts,state){
  const tags=strFromU8(parts['word/document.xml']).match(/<w:docGrid\b[^>]*>/gu);
  assert.equal(tags.length,state.length);
  for(const [i,tag] of tags.entries()){
    const [pitch,space]=state[i];
    assert.match(tag,/w:type="linesAndChars"/u);
    assert.equal(tag.match(/w:linePitch="(\d+)"/u)?.[1],String(Math.round(pitch*20)));
    assert.equal(tag.match(/w:charSpace="(-?\d+)"/u)?.[1],space===undefined?undefined:String(space));
  }
  return tags;
}

export async function gridSettings(c){
  const t=await open(c,gridFiles[0],'grid-settings',(xml,parts)=>gridDocument(xml,parts,false));
  const {d}=t;
  const inspect=async(stage,want)=>{
    const w=await d.word(),grids=w.sections.map(s=>s.pageLayout.grid);
    t.log(stage,{grids,cursor:(await d.status()).cursor});
    assert.deepEqual(values(w),values(t.word));
    assert.deepEqual(grids,want.map(([linePitch,space])=>({type:'linesAndChars',linePitch,
      ...(space===undefined?{}:{characterSpace:space})})));
    let rows;
    try{
      await c.until(async()=>{
        rows=await c.evaluate('('+view+')('+q(ids)+')');
        return rows.every((p,i)=>p && p.pitch===want[i][0] && Math.abs(p.space-(want[i][1]??0)/4096)<.01);
      },'paint all five grid sections for '+stage);
    }finally{t.log(stage+' display',{rows})}
  };
  const read=query=>c.evaluate('document.querySelector('+q(query)+').value');
  const launch=async(i,quick,state)=>{
    const paragraph='.document-body .office-page p[data-paragraph='+q(ids[i])+']';
    await d.observe(paragraph);
    await d.clickGlyph(paragraph,2);
    await c.until(async()=>(await d.cursor())?.id===ids[i],'select grid in section '+(i+1));
    await t.click(ribbon+' [data-office-tab=layout]');
    if(quick)await clickWordRibbon(c,'button[aria-label="稿纸与网格"]:enabled');
    else{
      await clickWordRibbon(c,'.word-settings-launcher[aria-label="页面设置"]:enabled');
      await d.observe(dialog+' [name=scope]');
      assert.equal(await read(dialog+' [name=scope]'),'one');
      await t.click(dialog+' [role=tab][aria-label="文档网格"]');
    }
    const fields=quick?compact:full;
    await d.observe(fields.pitch+':enabled');await d.observe(fields.space+':enabled');
    assert.equal(await read(fields.type),'linesAndChars');
    assert.equal(Number(await read(fields.pitch)),state[i][0]);
    assert.equal(Number(await read(fields.space)),(state[i][1]??0)/4096);
  };
  await inspect('initial',source);
  await launch(1,true,source);
  const cursor=(await d.status()).cursor;
  await c.valueOf(compact.space,'1.75');
  await c.shot('grid-settings-cancel');
  await d.press('Escape','Escape',27);
  await c.until(()=>c.evaluate('!document.querySelector(".form-popover")'),'cancel spacing draft');
  assert.equal((await d.status()).cursor,cursor);
  await inspect('cancelled',source);

  let before=source;
  const change=async(label,i,quick,{pitch,space,all=false})=>{
    await launch(i,quick,before);
    if(all){
      await t.click(dialog+' [role=tab][aria-label="页边距"]');
      await d.fill('scope','all');
      await t.click(dialog+' [role=tab][aria-label="文档网格"]');
      assert.equal(await read(dialog+' [name=scope]'),'all');
    }
    if(quick){
      if(pitch!==undefined)await c.valueOf(compact.pitch,String(pitch));
      if(space!==undefined)await c.valueOf(compact.space,String(space));
    }else{
      if(pitch!==undefined)await d.fill('pitch',pitch);
      if(space!==undefined)await d.fill('charSpace',space);
    }
    const after=before.map(([linePitch,increment],j)=>i===j||all
      ?[pitch??linePitch,space===undefined?increment:Math.round(space*4096)]:[linePitch,increment]);
    await c.shot('grid-settings-'+label);
    await t.edit(()=>quick?t.click(popup+' button[type=submit]'):d.submit());
    await inspect(label,after);
    await t.round(action=>inspect(label+' '+action,action==='undo'?before:after));
    before=after;
  };
  await change('quick-omitted',1,true,{pitch:21.05});
  await change('quick-zero',2,true,{pitch:21.05});
  await change('dialog-omitted',1,false,{pitch:22.05});
  await change('dialog-zero',2,false,{pitch:22.05});
  await change('whole-document',1,false,{pitch:20.05,all:true});
  await change('explicit-zero',0,true,{space:0});
  await change('fraction',0,false,{space:1.500244140625});
  const {a,b,changed}=await t.save();
  assert.deepEqual(changed,['word/document.xml']);
  t.log('stored grids',{initial:archive(a,source),saved:archive(b,before)});
  await inspect('reopened',before);
  await c.shot('grid-settings-reopened');
  c.passed('WM-14','FL-06');
}
