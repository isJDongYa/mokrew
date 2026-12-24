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
import {homeTools} from './check-xlsx-home-tools-desktop.mjs';
export const axisFixtures=['xlsx-57-localized-selection-conversions.xlsx'];

async function axes(ctx,name){
  const t=await homeTools(ctx,name,axisFixtures[0]);
  const {select,click,tool,menu,wait,evaluate,ui,painted,read,preview}=t;
  const branch='.sheet-axes-menu[role=menu]';
  const ops=['行高…','最适合的行高','列宽…','最适合列宽','标准列宽…','插入单元格','删除单元格','隐藏与取消隐藏'];
  const choices=()=>evaluate('Array.from(Array.from(document.querySelectorAll("'+branch+'")).at(-1).querySelectorAll("[role=menuitem]"),b=>b.ariaLabel)');
  const open=async(ref,sub)=>{
    await select(ref);await painted();await click(tool('行和列'));await wait(menu(ops[0]));
    assert.deepEqual(await choices(),ops);
    if(sub){
      await click(menu(sub));
      await wait(menu(sub==='隐藏与取消隐藏'?'隐藏行':sub+'…'));
    }
    return choices();
  };
  const dialog='.sheet-axes-dialog[open]';
  const layout=async()=>(await preview('workbench')).workbook.sheets[0].layout;
  const row=async i=>(await layout()).rows.find(r=>r.row===i);
  const column=async i=>(await layout()).columns.find(c=>c.min<=i&&c.max>=i);
  const cell=async ref=>(await read({rowCount:16}))[ref]?.value??'';
  return {...t,open,dialog,layout,row,column,cell,ops};
}

export async function checkAxisSizing(ctx){
  const {open,ops,dialog,shot,click,menu,button,type,wait,gone,status,row,column,layout,roundtrip,prove,finish,until,cell,esc}=await axes(ctx,'axis-sizing');
  const ref='A2';
  const first=await status();
  await open(ref);await shot('axes-choices');await esc();assert.equal((await status()).revision,first.revision);
  await prove('U-C35',{ops});
  const changes=[];
  const set=async(name,n,metric)=>{
    const before=await metric(),revision=(await status()).revision;
    for(const action of ['取消','确定']){
      await open(ref);await click(menu(name+'…'));await wait(dialog);
      await click(dialog+' input[aria-label="'+name+'"]');await type(String(n));
      if(action==='确定')await shot('size-'+changes.length);
      await click(dialog+' '+button(action));await gone(dialog);
      if(action==='取消'){assert.equal(await metric(),before);assert.equal((await status()).revision,revision)}
    }
    await roundtrip(before,n,metric);changes.push({name,before,after:await metric()});
  };
  const height=async()=>(await row(2))?.height;
  const width=async()=>(await column(1))?.width;
  const standard=async()=>(await layout()).defaultColumnWidth;
  await set('行高',42,height);
  await set('列宽',35,width);
  await set('标准列宽',14,standard);
  await prove('U-C36',{changes});
  const fitted=[];
  const auto=async(name,get)=>{
    const before=await get();
    await open(ref);await click(menu(name));
    await until(async()=>await get()!==before,name);
    const next=await get();
    assert.ok(next>0&&next<before);
    await roundtrip(before,next,get);
    fitted.push({name,before,after:next});
  };
  await auto('最适合的行高',height);await auto('最适合列宽',width);
  await shot('auto-size');
  await prove('U-C37',{fitted});
  await finish(async()=>{
    const current=[await height(),await width(),await standard()];
    assert.deepEqual(current,[fitted[0].after,fitted[1].after,14]);
    assert.equal(await cell('A2'),'Water intake');
    return {sizes:current,cell:await cell('A2')};
  });
}

export async function checkAxisInsert(ctx){
  const {open,value,click,type,cell,menu,button,shot,key,roundtrip,prove,finish}=await axes(ctx,'axis-insert');
  const labels=['在上方插入行','在下方插入行','在左侧插入列','在右侧插入列'];
  const attempts=[];
  const position=async()=>{
    for(const ref of ['A8','A10','A11','C11','D11'])if(await cell(ref)==='Batch entry below')return ref;
    return '';
  };
  const insert=async(index,ref,after)=>{
    const before=await position(),label=labels[index];
    const rows=index<2;
    assert.deepEqual(await open(ref,'插入单元格'),['插入单元格…',...labels]);
    const field='.sheet-axis-count input[aria-label="'+label+' · 数量"]';
    assert.equal(await value(field),'2');
    if(index%2===1){
      await click(field);await key('ArrowDown','ArrowDown',40);assert.equal(await value(field),'1');
    }
    const n=await value(field);await shot('axis-insert-'+index);
    if(index%2===1)await click('.sheet-axis-count '+button('确定 · '+label));
    else await click(menu(label));
    await roundtrip(before,after,position);
    attempts.push({ref,label,n,before,after});
  };
  await insert(0,'A8:A9','A10');await insert(1,'A8:A9','A11');
  await insert(2,'A8:B9','C11');await insert(3,'A8:B9','D11');
  await prove('U-C38',{attempts});
  await finish(async()=>{
    assert.equal(await position(),'D11');
    assert.equal(await cell('D12'),'Morning');assert.equal(await cell('E13'),'Review needed');
    assert.equal(await cell('A8'),'');
    return {batch:await position(),morning:await cell('D12'),neighbor:await cell('E13')};
  });
}

export async function checkAxisRemove(ctx){
  const {open,cell,menu,click,shot,roundtrip,prove,finish}=await axes(ctx,'axis-remove');
  const choices=await open('B8:B9','删除单元格');
  assert.deepEqual(choices,['删除单元格…','删除行','删除列','删除空行']);
  await shot('axis-delete');await click(menu('删除行'));
  await roundtrip('Batch entry below','Evening',()=>cell('A8'));
  assert.equal(await cell('B8'),'Review needed');
  await open('B8:C8','删除单元格');await click(menu('删除列'));
  await roundtrip('Imported amount','Recorded date',()=>cell('B1'));
  assert.equal(await cell('C1'),'Inspection note');
  await prove('U-C40',{choices,rows:['A10','A8'],columns:['D1','B1']});
  await finish(async()=>{
    assert.deepEqual([await cell('A8'),await cell('B1'),await cell('C1')],['Evening','Recorded date','Inspection note']);
    return {A8:await cell('A8'),B1:await cell('B1'),C1:await cell('C1')};
  });
}

export async function checkAxisShift(ctx){
  const {open,cell,dialog,click,button,menu,wait,gone,roundtrip,prove,finish,shot,status,evaluate,ui}=await axes(ctx,'axis-shift');
  const actions=[];
  const move=async(ref,insert,direction,coordinate,before,after)=>{
    const title=insert?'插入单元格':'删除单元格';
    const revision=(await status()).revision;
    await open(ref,title);await click(menu(title+'…'));await wait(dialog);
    const initial=await evaluate(ui(dialog+' input[type=radio]:checked')+'.value');
    assert.equal(initial,insert?'down':'left');
    await click(dialog+' input[type=radio][value='+direction+']');
    assert.equal((await status()).revision,revision);
    await shot('axis-shift-'+direction);
    await click(dialog+' '+button('确定'));await gone(dialog);
    await roundtrip(before,after,()=>cell(coordinate));
    assert.equal(await cell('A2'),'Water intake');
    actions.push({ref,title,direction,coordinate,before,after});
  };
  await move('A8',true,'down','A9','Morning','Batch entry below');
  await move('B8',true,'right','C8','','Review status');
  await prove('U-C39',{actions:actions.slice()});
  await move('A9',false,'up','A9','Batch entry below','Morning');
  await move('A8',false,'left','B8','','Review status');
  await prove('U-C41',{actions:actions.slice(2)});
  await finish(async()=>{
    const values=await Promise.all(['A8','B8','A9','A10','B10'].map(cell));
    assert.deepEqual(values,['','Review status','Morning','Evening','Review needed']);
    return {values};
  });
}

export async function checkAxisVisible(ctx){
  const {open,row,column,click,menu,roundtrip,shot,prove,finish,cell}=await axes(ctx,'axis-visible');
  const order=['隐藏行','隐藏列','取消隐藏行','取消隐藏列'];
  const hidden=async()=>Boolean((await row(8))?.hidden);
  const hiddenColumn=async()=>Boolean((await column(2))?.hidden);
  const changes=[];
  for(const [index,ref,metric] of [[0,'B8',hidden],[2,'B7:B9',hidden],[1,'B9',hiddenColumn],[3,'A9:C9',hiddenColumn]]){
    assert.deepEqual(await open(ref,'隐藏与取消隐藏'),order);
    await shot('axis-visible-'+index);await click(menu(order[index]));
    await roundtrip(index>=2,index<2,metric);
    changes.push({ref,operation:order[index],hidden:await metric()});
  }
  assert.equal((await row(4)).hidden,true);
  await prove('U-C42',{changes});
  await finish(async()=>{
    assert.equal(await hidden(),false);assert.equal(await hiddenColumn(),false);assert.equal((await row(4)).hidden,true);
    assert.equal(await cell('B8'),'Review status');
    return {row8:await hidden(),column2:await hiddenColumn(),priorRow4:(await row(4)).hidden,text:await cell('B8')};
  });
}
