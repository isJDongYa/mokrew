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
import {homeTools,homeFixtures as styleFixtures} from './check-xlsx-home-tools-desktop.mjs';
export {styleFixtures};

export async function checkStylesTables(ctx){
  const {select,shot,click,tool,button,evaluate,preview,ui,wait,gone,roundtrip,finish,prove,read,painted,status}=await homeTools(ctx,'styles-tables');
  const table=async()=>(await preview('workbench')).workbook.sheets[0].tables[0];
  const name=async()=>(await table()).style.name;
  const gallery='.sheet-table-gallery[role=dialog]';
  const open=async()=>{
    await select('C5');await painted();
    await click(tool('表格样式'));await wait(gallery);
    return evaluate('Array.from('+ui(gallery)+'.querySelectorAll("[role=group]"),g=>({name:g.ariaLabel,count:g.children.length,cells:[...g.children].every(tile=>tile.querySelectorAll("i").length===20)}))');
  };
  const original=await table();
  assert.equal(original.style.name,'TableStyleMedium2');
  const fields=await open();
  assert.deepEqual(fields,[{name:'浅色',count:21,cells:true},{name:'中等深浅',count:28,cells:true},{name:'深色',count:11,cells:true}]);
  assert.equal(await evaluate(ui(gallery+' [aria-pressed=true]')+'.ariaLabel'),original.style.name);
  await shot('style-families');
  const steps=[];
  for(const next of ['TableStyleLight19','TableStyleMedium27','TableStyleDark11']){
    const before=await name();const old=(await status()).revision;
    if(steps.length)await open();
    const selector=gallery+' '+button(next);
    await evaluate(ui(selector)+'.scrollIntoView({block:"center"})');await shot('style-'+next);
    assert.equal((await status()).revision,old);
    await click(selector);await gone(gallery);
    await roundtrip(before,next,name);
    const current=await table();
    assert.deepEqual(current.style,{...original.style,name:next});assert.equal(current.range,original.range);
    steps.push({before,next,visible:current.style});
  }
  await prove('U-C56',{fields,steps,original:original.style});
  await finish(async()=>{
    const current=await table();assert.equal(current.style.name,'TableStyleDark11');
    assert.equal(current.range,'A3:F21');assert.equal((await read()).C5.rawValue,'17.6');return {style:current.style,area:current.range};
  });
}
export async function checkStylesNamed(ctx){
  const {select,shot,click,tool,button,evaluate,ui,wait,gone,roundtrip,finish,prove,read,painted,status,grid,hover,esc}=await homeTools(ctx,'styles-named');
  const sample=async ref=>{
    const c=(await read())[ref],s=c.style;
    return {ref,display:c.value,raw:c.rawValue,name:s.namedStyle,font:s.fontSize,weight:s.fontWeight,format:s.numberFormat,
      background:s.backgroundColor,border:s.borderBottom};
  };
  const pair=async()=>Promise.all(['C5','C6'].map(sample));
  const number=async()=>(await pair()).map(v=>v.format).join('|');
  const selector='.sheet-ribbon select[aria-label="数字格式"]';
  const numbers='.sheet-numeric-options[role=listbox]';
  await select('C5:C6');await painted();await click(selector);await click(numbers+' '+button('百分比'));
  await roundtrip('General|General','0.00%|0.00%',number);
  const initial=await pair();
  console.log('numeric base',JSON.stringify(initial));
  const gallery='.sheet-style-gallery';
  const steps=[];
  for(const [index,name] of ['Title','Total'].entries()){
    const ref=initial[index].ref;
    const before=(await status()).revision;
    await select(ref);await painted();await click(tool('单元格样式'));await wait(gallery);
    const samples=await evaluate('Array.from('+ui(gallery)+'.querySelectorAll("[data-style-choice] .sheet-gallery-sample"),n=>[n.parentElement.dataset.styleChoice,getComputedStyle(n).fontSize])');
    assert.equal(samples.length,12);assert.equal(samples.find(s=>s[0]===name)[1],index===0?'18px':'11px');
    const option=gallery+' [data-style-choice="'+name+'"]';
    await hover(option);await shot('style-preview-'+name);
    await wait(grid+' td[data-cell='+ref+'] .worksheet-style-preview');
    assert.deepEqual(await evaluate('Array.from(document.querySelectorAll(".worksheet-style-preview"),n=>n.parentElement.dataset.cell)'),[ref]);
    await esc();await gone(gallery);assert.equal((await status()).revision,before);
    await click(tool('单元格样式'));await click(option);await gone(gallery);
    await roundtrip('Normal',name,async()=>(await sample(ref)).name);
    const actual=await sample(ref);console.log('named',JSON.stringify(actual));
    assert.equal(actual.weight,700);assert.equal(actual.font,index===0?18:11);
    assert.equal(actual.background,initial[index].background);assert.equal(actual.format,'0.00%');
    assert.equal(actual.raw,initial[index].raw);assert.equal(actual.display,initial[index].display);
    if(index)assert.match(actual.border,/double/u);
    steps.push(actual);
  }
  await shot('styles-applied');await prove('U-C57',{initial,steps});
  await finish(async()=>{
    const fresh=await pair();assert.deepEqual(fresh,steps);return {cells:fresh};
  });
}
