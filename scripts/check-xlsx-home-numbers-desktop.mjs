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

export const numberFixtures=homeFixtures;
const labels=['常规','数值','货币','会计专用','短日期','长日期','时间','百分比','分数','科学记数','文本'];
const samples=['无特定格式','17.60','¥17.60','¥17.60','1900/1/17','1900年1月17日','14:24:00','1760.00%','17 3/5','1.76E+01','17.6'];

async function controls(ctx,record){
  const test=await homeTools(ctx,record);
  const {click,tool,menu,button,grid,ui,evaluate,select,wait,gone,read,until,value,field,bar,roundtrip,frame,painted,shot}=test;
  const popup='.sheet-numeric-options[role=listbox]';
  const selector='.sheet-ribbon select[aria-label="数字格式"]';
  const cell=ref=>grid+' td[data-cell="'+ref+'"]';
  const code=async ref=>(await read())[ref]?.style?.numberFormat??'General';
  const choose=async ref=>{
    if(!await test.shown(field))await click('.document-mode[aria-label="编辑"]');
    await select(ref);await painted();
  };
  const open=async()=>{
    await click(selector);await wait(popup);
    await until(()=>evaluate('Array.from('+ui(popup)+'.querySelectorAll("small")).filter(t=>t.textContent).length===11'),'live numeric previews');
    return evaluate(`(()=>{
      const n=${ui(popup)},r=n.getBoundingClientRect();
      return {dimensions:[r.width,r.height],layout:[n.offsetWidth,n.offsetHeight],items:Array.from(n.querySelectorAll('button[role=option]'),b=>({
        label:b.ariaLabel,caption:b.querySelector('span:not(.icon)').textContent,sample:b.querySelector('small').textContent,
        code:b.dataset.numberFormat,icon:b.querySelector('.icon').style.getPropertyValue('--icon'),
      }))};
    })()`);
  };
  const apply=async(index,formula='17.6')=>{
    await choose('C5');
    const before=await code('C5');
    const {items}=await open();
    const item=items[index];
    assert.equal(item.sample,samples[index]);
    await click(popup+' '+button(labels[index]));await gone(popup);
    await roundtrip(before,item.code,()=>code('C5'));
    await choose('C5');
    await until(async()=>await value(bar)===formula,'formula bar '+formula);
    const c=(await read()).C5;
    assert.equal(c.value,samples[index]);
    assert.equal(c.rawValue,'17.6');
    const visible=await evaluate(ui(cell('C5'))+'.textContent.trim()');
    assert.equal(visible,samples[index]);
    return {label:item.label,display:visible,edit:await value(bar),raw:c.rawValue,format:c.style.numberFormat};
  };
  return {...test,popup,selector,cell,code,choose,open,apply};
}

export async function checkNumberPalette(ctx) {
  const {choose,open,apply,esc,shot,status,prove,finish,read,evaluate,ui,cell,menu,tool,click,wait,roundtrip,code,painted}=await controls(ctx,'number-palette');
  const initial=await status();
  await choose('C5');
  const a=await open();
  assert.deepEqual(a.items.map(x=>x.label),labels);
  assert.deepEqual(a.items.map(x=>x.caption),labels);
  assert.deepEqual(a.items.map(x=>x.sample),samples);
  assert.ok(a.dimensions[0]>=224 && a.dimensions[0]<=231 && a.dimensions[1]>=511 && a.dimensions[1]<=530);
  assert.ok(a.items.every(x=>x.icon));
  assert.ok(await evaluate('Promise.all(Array.from(document.querySelectorAll(".sheet-numeric-options .icon"),i=>{const image=new Image();image.src=i.style.getPropertyValue("--icon").split(String.fromCharCode(34))[1];return image.decode().then(()=>true,()=>false)})).then(arr=>arr.every(Boolean))'));
  await shot('palette-c5');await esc();
  await choose('C4');const b=await open();
  assert.equal(b.items[1].sample,'17.00');assert.equal(b.items[6].sample,'00:00:00');
  await shot('palette-c4');await esc();assert.equal((await status()).revision,initial.revision);
  await prove('U-C20',{dimensions:a.dimensions,values:a.items.map(x=>x.sample),next:b.items.map(x=>x.sample)});
  const amounts=[];
  for(const index of [1,2,3])amounts.push(await apply(index));
  const locations=async()=>evaluate(`(()=>{
    const cell=${ui(cell('C5'))},r=cell.getBoundingClientRect();
    return Array.from(cell.querySelectorAll('.worksheet-cell-text'),n=>{
      const b=n.getBoundingClientRect();return [n.textContent.trim(),Math.round(b.left-r.left),Math.round(r.right-b.right)];
    });
  })()`);
  const money=await locations();
  assert.deepEqual(money.map(r=>r[0]),['¥','17.60']);assert.ok(money[0][1]<6&&money[1][2]<6);
  await shot('accounting-amount');
  await prove('U-C21',{amounts,money});
  const arrow=tool('货币和会计格式');
  const options=async()=>{
    await click(arrow);await wait(menu('会计专用'));
    const choices=await evaluate('Array.from(document.querySelectorAll("[role=menu] button"),b=>b.ariaLabel)');
    assert.deepEqual(choices,['货币','会计专用']);return choices;
  };
  await choose('C4');const choices=await options();await shot('money-options');await click(menu('会计专用'));
  await roundtrip('General',amounts[2].format,()=>code('C4'));
  await choose('C6');
  const main=mode=>'.sheet-ribbon [data-money-mode='+mode+']';
  await click(main('accounting'));
  await roundtrip('General',amounts[2].format,()=>code('C6'));
  assert.equal((await read()).C6.value,'¥18.20');
  await choose('C6');await options();await click(menu('货币'));
  await roundtrip(amounts[2].format,amounts[1].format,()=>code('C6'));
  await choose('C7');await click(main('currency'));await roundtrip('General',amounts[1].format,()=>code('C7'));
  await prove('U-C29',{choices,used:[await code('C4'),await code('C5'),await code('C6'),await code('C7')]});
  await finish(async()=>{
    await choose('C5');
    assert.deepEqual(await locations(),money);
    const formats=await Promise.all(['C4','C5','C6','C7'].map(code));
    assert.deepEqual(formats,[amounts[2].format,amounts[2].format,amounts[1].format,amounts[1].format]);
    return {formats,money,active:(await read()).C5.rawValue};
  });
}

export async function checkNumberDates(ctx) {
  const {choose,apply,shot,prove,read,value,bar,roundtrip,finish}=await controls(ctx,'number-dates');
  const formats=[];
  const formula='1900/1/17 14:24:00';
  for(const index of [4,5,6]){
    formats.push(await apply(index,formula));await shot('date-format-'+index);
  }
  const raw=async()=>(await read()).C5.rawValue;
  await ctx.pressEnter(bar,'1900/1/17 12:00:00');
  await roundtrip('17.6','17.5',raw);
  await choose('C5');assert.equal(await value(bar),'1900/1/17 12:00:00');
  await ctx.pressEnter(bar,formula);await roundtrip('17.5','17.6',raw);
  await prove('U-C22',{formats,dateEdit:[17.6,17.5,17.6]});
  await finish(async()=>{
    await choose('C5');
    const c=(await read()).C5;
    assert.equal(c.rawValue,'17.6');assert.equal(c.value,'14:24:00');assert.equal(await value(bar),formula);
    return {display:c.value,edit:await value(bar),raw:c.rawValue,format:c.style.numberFormat};
  });
}
export async function checkNumberKinds(ctx) {
  const {apply,choose,shot,prove,read,value,bar,finish}=await controls(ctx,'number-kinds');
  const formats=[];
  for (const index of [7,8,9,10]){
    formats.push(await apply(index,index===7?'1760%':'17.6'));
    await shot('numeric-format-'+index);
  }
  await prove('U-C23',{formats});
  await finish(async()=>{
    await choose('C5');
    const c=(await read()).C5;
    assert.equal(c.rawValue,'17.6');assert.equal(c.value,'17.6');assert.equal(c.style.numberFormat,'@');assert.equal(await value(bar),'17.6');
    return {display:c.value,edit:await value(bar),raw:c.rawValue,format:c.style.numberFormat};
  });
}
