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
import {homeTools,homeFixtures} from './check-xlsx-home-tools-desktop.mjs';
export const mergeActionFixtures=homeFixtures;
const alert='.sheet-merge-confirm',prefs='.sheet-merge-settings[open]';
const choice=key=>alert+' [data-choice='+key+']';
const single=['合并居中','合并单元格','合并相同单元格','合并内容','设置默认合并方式…'];
const multiple=['合并居中','合并单元格','合并内容','按行合并','跨列居中','设置默认合并方式…'];
async function controls(ctx,base){
  const test=await homeTools(ctx,base);
  const {status,preview,read,wait,esc,click,gone,painted,tool,menu,grid,bar,field,frame,value,evaluate,ui,shot,prove,until}=test;
  const item=tool('合并单元格'),dropdown=tool('合并选项');
  const cell=ref=>grid+' td[data-cell="'+ref+'"]';
  const names=async()=>(await preview('workbench')).workbook.sheets[0].merges.map(m=>m.reference);
  const merged=async ref=>(await names()).includes(ref);
  const present=ref=>()=>merged(ref);
  const table=async ref=>String((await read())[ref]?.value??'');
  const choose=async(ref,anchor=ref.split(':')[0])=>{
    if(!await test.shown(field)){await click('.document-mode[aria-label="编辑"]');await wait(field)}
    await ctx.pressEnter(field,ref);
    await wait(cell(anchor)+'.worksheet-active-cell');await frame();await frame();
  };
  const options=async(expected)=>{
    await click(dropdown);await wait(menu('设置默认合并方式…'));
    const labels=await evaluate('Array.from(document.querySelectorAll("[role=menu] button"),b=>b.ariaLabel)');
    assert.deepEqual(labels,expected);
    return labels;
  };
  const put=async(ref,input)=>{
    const before=(await status()).revision;
    await choose(ref);await ctx.pressEnter(bar,input);
    await until(async()=>(await status()).revision>before,'commit '+ref);
    await painted();assert.equal(await table(ref),input);
  };
  const matrix=async()=>{
    for(const [ref,input] of Object.entries({H4:'11',I4:'15',H5:'11',I5:'16',H6:'22',I6:'18'}))await put(ref,input);
  };
  const settings=async()=>{
    await click(dropdown);await click(menu('设置默认合并方式…'));
    await wait(prefs);
  };
  const set=async key=>{
    await click(choice(key));await wait(choice(key)+'[aria-pressed=true]');
    await click(menu('确定'));await gone(alert);
  };
  const heading=axis=>evaluate('Array.from(document.querySelectorAll('+JSON.stringify(grid+' .worksheet-'+axis+'-heads [data-active-heading]')+'),x=>Number(x.dataset.index))');
  return {...test,item,dropdown,cell,merged,present,table,choose,put,matrix,options,settings,set,heading};
}
export async function checkMergeArea(ctx){
  const {choose,painted,options,item,menu,click,value,field,bar,cell,roundtrip,finish,table,heading,present,wait,prove,shot,status,until,evaluate,ui,esc,frame}=await controls(ctx,'merge-area');
  const span=present('H4:J6');
  const headings=async()=>{
    const rows=await heading('row'),columns=await heading('column');
    const dims=await evaluate('(()=>{const n='+ui(cell('H4'))+';return [n.rowSpan,n.colSpan]})()');
    assert.deepEqual(dims,[3,3]);assert.deepEqual(rows,[4,5,6]);assert.deepEqual(columns,[8,9,10]);
    return {rows,columns,dims};
  };
  await choose('H4:H6');await options(single);await shot('merge-single');await esc();
  await choose('H4:J6');await options(multiple);await shot('merge-columns');await esc();
  await click(item);await roundtrip(false,true,span);
  await until(async()=>await value(field)==='H4','name shows merge anchor');
  await shot('merged-cell');
  const highlighted=await headings();
  await prove('U-C11',{single,multiple});
  await prove('U-C14',highlighted);
  await choose('I5','H4');assert.equal(await value(field),'H4');
  const before=(await status()).revision;
  await ctx.pressEnter(bar,'same area');await until(async()=>(await status()).revision>before,'input in merged cell');
  await painted();await roundtrip('','same area',()=>table('H4'));
  await choose('F5');await click(cell('H4'));
  await until(async()=>await value(field)==='H4','click merged cell');
  assert.equal(await value(bar),'same area');await headings();
  await prove('U-C13',{name:await value(field),value:await value(bar),highlighted});
  await options(['取消合并','设置默认合并方式…']);await esc();
  await wait(item+'[aria-pressed=true]');await click(item);await roundtrip(true,false,span);
  assert.equal(await table('H4'),'same area');
  await choose('H4:J6');await options(multiple);await click(menu('合并单元格'));await roundtrip(false,true,span);
  await choose('I5','H4');await headings();
  await prove('U-C19',{restored:await span(),preserved:await table('H4')});
  await finish(async()=>{
    await choose('I5','H4');await frame();
    assert.equal(await value(field),'H4');assert.equal(await value(bar),'same area');assert.ok(await span());
    const selection=await headings();await shot('merged-reopened');
    return {selection,name:await value(field),value:await table('H4')};
  });
}
export async function checkMergeConflict(ctx){
  const {matrix,choose,item,options,set,menu,click,wait,gone,esc,value,field,bar,cell,roundtrip,finish,table,present,prove,shot,status,until,evaluate,ui,history,painted}=await controls(ctx,'merge-conflict');
  await matrix();
  const selected='H4:I6',span=present(selected);
  const cells=async()=>Promise.all(['H4','I4','H5','I5','H6','I6'].map(k=>table(k)));
  const original=await cells();
  const joined=original.join('\n');
  assert.equal(joined,'11\n15\n11\n16\n22\n18');
  await choose(selected);const stable=(await status()).revision;
  await click(item);await wait(alert);await wait(choice('alternate')+'[aria-pressed=true]');
  const caption=await evaluate(ui(alert+' .menu-label')+'.textContent');
  assert.match(caption,/I4 15.*I6 18/);
  assert.equal(await evaluate(ui(alert)+'.querySelectorAll(".sheet-merge-example").length'),2);
  await shot('merge-conflict');await click(menu('取消'));await gone(alert);
  assert.equal((await status()).revision,stable);assert.deepEqual(await cells(),original);
  await click(item);await wait(alert);await set('normal');
  await roundtrip(false,true,span);
  assert.equal(await table('H4'),'11');assert.equal(await table('I6'),'');
  await history('撤销');await until(async()=>!await span(),'restore six values');await painted();
  assert.deepEqual(await cells(),original);
  await choose(selected);await click(item);await wait(alert);
  await click(alert+' input[type=checkbox]');await set('alternate');await roundtrip(false,true,span);
  assert.equal(await table('H4'),joined);
  await history('撤销');await until(async()=>!await span(),'retry remembered choice');await painted();
  await choose(selected);await click(item);await until(span,'remembered merge');
  assert.equal(await table('H4'),joined);await gone(alert);
  await prove('U-C15',{caption,original,joined,stable});
  await history('撤销');await until(async()=>!await span(),'test the explicit menu');await painted();
  await choose(selected);await options(multiple);await click(menu('合并内容'));await roundtrip(false,true,span);
  await choose('I6','H4');
  assert.equal(await table('H4'),joined);
  assert.equal(await value(field),'H4');assert.equal(await value(bar),joined);
  await shot('cells-joined');await prove('U-C17',{source:original,joined});
  await finish(async native=>{
    await choose('I6','H4');
    assert.ok(await span());assert.equal(await table('H4'),joined);
    assert.equal(await value(bar),joined);
    const alignment=native.cellPresentations.get('H4').resolvedStyle.alignment;
    assert.equal(alignment.wrapText,true);
    return {name:await value(field),joined,alignment};
  });
}
export async function checkMergeSettings(ctx){
  const {choose,put,item,click,menu,wait,gone,esc,roundtrip,finish,table,present,options,set,settings,prove,shot,status,until,evaluate,ui,history,painted,frame}=await controls(ctx,'merge-settings');
  const select=async(key,value)=>evaluate('(()=>{const c='+ui(prefs+' [data-merge-setting='+key+']')+';c.value='+JSON.stringify(value)+';c.dispatchEvent(new Event("change",{bubbles:true}));return c.value})()');
  const state=()=>evaluate('Array.from(document.querySelectorAll(".sheet-merge-settings select"),s=>[s.dataset.mergeSetting,s.value,s.options.length])');
  const defaults=[['column','ask',3],['columns','ask',3],['split','ask',3],['continue','ask',2]];
  const saved=[['column','equal',3],['columns','join',3],['split','fill',3],['continue','stop',2]];
  const apply=async()=>{
    await click(prefs+' button[type=submit]');await gone(prefs);
  };
  await put('H4','11');await put('H5','11');await put('H6','22');
  const first=present('H4:H5');
  await choose('H4:H6');await options(single);await click(menu('合并相同单元格'));await roundtrip(false,true,first);
  assert.equal(await table('H6'),'22');
  await choose('H4');await click(item);await wait(alert);await shot('split-choices');await set('alternate');
  await roundtrip(true,false,first);assert.equal(await table('H5'),'11');
  await choose('H4:H6');await click(item);await wait(alert);
  assert.equal(await evaluate(ui(choice('alternate'))+'.ariaLabel'),'合并相同单元格');
  await set('alternate');await roundtrip(false,true,first);
  await history('撤销');await until(async()=>!await first(),'restore column');await painted();
  await put('H6','11');
  await choose('H4:H5');await options(single);await click(menu('合并相同单元格'));
  await wait(alert);await wait(menu('一并合并'));await shot('merge-extend');await set('alternate');
  const extended=present('H4:H6');await roundtrip(false,true,extended);
  await history('撤销');await until(async()=>!await extended(),'restore following values');await painted();
  await choose('H4:H5');
  const base=(await status()).revision;
  await settings();assert.deepEqual(await state(),defaults);
  await select('column','normal');await esc();await gone(prefs);
  await settings();assert.deepEqual(await state(),defaults);
  for(const [key,value] of saved)assert.equal(await select(key,value),value);
  await shot('merge-preferences');await apply();await settings();assert.deepEqual(await state(),saved);await esc();await gone(prefs);
  assert.equal((await status()).revision,base);
  await click(item);await roundtrip(false,true,first);assert.equal(await table('H6'),'11');
  await choose('H4');await click(item);await roundtrip(true,false,first);assert.equal(await table('H5'),'11');
  await choose('H4:H6');await options(single);await click(menu('合并相同单元格'));await roundtrip(false,true,extended);
  await put('I4','15');await put('J4','16');
  await choose('I4:J4');await options(multiple);await esc();await click(item);await roundtrip(false,true,present('I4:J4'));
  assert.equal(await table('I4'),'15\n16');
  await prove('U-C16',{single,multiple,extended:await extended(),anchor:await table('H4')});
  await prove('U-C18',{defaults,saved,unchanged:base,splitFilled:true,joined:await table('I4')});
  await finish(async()=>{
    await choose('H4');await settings();const values=await state();assert.deepEqual(values,saved);
    for(const [key,value] of defaults)await select(key,value);
    await apply();await frame();
    assert.equal(await table('H4'),'11');assert.equal(await table('I4'),'15\n16');
    assert.ok(await extended()&&await present('I4:J4')());
    return {values,anchor:await table('H4'),joined:await table('I4')};
  });
}
export async function checkMergeRows(ctx){
  const {choose,put,options,click,menu,wait,esc,roundtrip,finish,table,read,present,prove,shot,status,item}=await controls(ctx,'merge-rows');
  await put('H4','First');await put('H5','Second');await put('H6','Third');
  await choose('H4:J6');
  const before=(await status()).revision;
  await options(multiple);await esc();assert.equal((await status()).revision,before);
  await options(multiple);await click(menu('按行合并'));
  const references=['H4:J4','H5:J5','H6:J6'];
  const rows=async()=>(await Promise.all(references.map(range=>present(range)()))).filter(Boolean).length;
  await roundtrip(0,3,rows);await shot('merge-across-rows');
  await put('H8','Across');
  await choose('H8:J8');
  const states=async()=>{const cells=await read();return ['H8','I8','J8'].map(k=>cells[k]?.style?.horizontalMode||'').join(',')};
  const old=await states();
  await options(multiple);await click(menu('跨列居中'));await roundtrip(old,'centerContinuous,centerContinuous,centerContinuous',states);
  assert.equal(await present('H8:J8')(),false);assert.equal(await table('I8'),'');
  await shot('across-selection');
  await prove('U-C11',{references,states:await states()});
  await put('H10','Leave separate');
  await choose('H10:J10');await click(item);await roundtrip(false,true,present('H10:J10'));
  await choose('H10');await wait(item+'[aria-pressed=true]');await click(item);await roundtrip(true,false,present('H10:J10'));
  await prove('U-C19',{removed:'H10:J10',value:await table('H10')});
  await finish(async()=>{
    assert.equal(await rows(),3);
    assert.equal(await states(),'centerContinuous,centerContinuous,centerContinuous');
    const data=await Promise.all(['H4','H5','H6','H8'].map(table));
    assert.deepEqual(data,['First','Second','Third','Across']);
    assert.equal(await table('H10'),'Leave separate');assert.equal(await present('H10:J10')(),false);
    return {references,states:await states(),data,separate:await table('H10')};
  });
}
