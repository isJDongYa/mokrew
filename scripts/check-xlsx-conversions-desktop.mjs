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
import {writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {pathToFileURL} from 'node:url';
import {homeTools,homeFixtures} from './check-xlsx-home-tools-desktop.mjs';
export const conversionFixtures=homeFixtures;

async function conversions(ctx,name){
  const t=await homeTools(ctx,name);
  const {tool,click,menu,read,evaluate,select,until,painted,bar,status,wait}=t;
  const convert=async ref=>{
    await select(ref);await painted();
    await click(tool('数据类型转换'));await wait(menu('文本转超链接'));
    const choices=await evaluate('Array.from(document.querySelectorAll("[role=menu] button"),b=>b.ariaLabel)');
    assert.deepEqual(choices.slice(0,3),['数字转为文本型数字','文本型数字转为数字','文本转超链接']);
    return choices;
  };
  const put=async(ref,input,expected=input)=>{
    await select(ref);const before=await status();
    await ctx.pressEnter(bar,input);
    await until(async()=>(await status()).revision>before.revision,'entry '+ref);
    await painted();assert.equal((await read())[ref].value,expected);
  };
  return {...t,put,convert};
}
export async function checkConversionMenu(ctx){
  const {convert,put,read,bar,field,value,select,menu,click,grid,wait,shown,until,esc,roundtrip,shot,prove,finish,ui,evaluate,key}=await conversions(ctx,'conversion-menu');
  const file=join(ctx.savedChecklistSamples||ctx.project,'conversion-target.txt');
  writeFileSync(file,'local document reference');
  const href=pathToFileURL(file).href;
  await put('H4',"'0017",'0017');await select('H4');
  const indicator=grid+' td[data-cell=H4] .worksheet-error-check[data-error-code=numberStoredAsText]';
  await wait(indicator);assert.equal(await value(bar),"'0017");
  await key('F2','F2',113);
  const editor='.worksheet-editing .worksheet-cell-input[data-cell=H4]';
  await wait(editor);assert.equal(await value(editor),'0017');await esc();
  const state=async()=>{
    const {textKind,value}=(await read()).H4;
    return textKind+':'+value;
  };
  const choices=await convert('H4');await shot('convert-options');
  await click(menu(choices[1]));await roundtrip('text:0017','number:17',state);
  await select('H4');assert.equal(await value(bar),'17');assert.equal(await shown(indicator),false);
  const x=()=>evaluate('(()=>{const c='+ui(grid+' td[data-cell=H4]')+';return c.querySelector(".worksheet-cell-text").getBoundingClientRect().x-c.getBoundingClientRect().x})()');
  const right=await x();
  await convert('H4');await click(menu(choices[0]));await roundtrip('number:17','text:17',state);
  await select('H4');await wait(indicator);assert.equal(await value(bar),"'17");
  const left=await x();assert.ok(right-left>8);
  await click(indicator);await wait(menu('转换为数字'));await shot('text-warning');await esc();
  await put('H5',href);
  const actual=async()=>(await read()).H5.hyperlink?.target??'';
  assert.equal(await actual(),'');
  await convert('H5');await click(menu(choices[2]));await roundtrip('',href,actual);
  const marker=grid+' td[data-cell=H5] .worksheet-link';
  const verify=async()=>{
    const c=(await read()).H5;
    assert.equal(c.value,href);assert.equal(c.hyperlink?.activation,'confirmation-required');
    assert.equal(c.hyperlink?.target,href);assert.match(c.style?.textDecoration??'',/underline/u);
    await wait(marker);assert.equal(await evaluate(ui(marker)+'.dataset.hyperlinkTarget'),href);
    return c.hyperlink;
  };
  const link=await verify();
  await shot('local-marker');
  assert.equal(link.localPath,file);
  await click(marker);await wait(menu('打开本地文件 '+file));await shot('local-link');await esc();
  await prove('U-C33',{choices,link,right,left,number:17,text:await state(),retainedLeadingZeroesOnUndo:true});
  await finish(async()=>{
    if(!await shown(field))await click('.document-mode[aria-label="编辑"]');
    await select('H4');await wait(indicator);assert.equal(await value(bar),"'17");
    assert.equal(await state(),'text:17');
    return {type:await state(),link:await verify()};
  });
}

export async function checkCaseMenu(ctx){
  const {convert,put,read,click,menu,wait,gone,evaluate,roundtrip,shot,prove,finish,ui,status,field,select}=await conversions(ctx,'case-menu');
  const dialog='.sheet-text-dialog[role=dialog]';
  const sample=async ref=>(await read())[ref].value;
  const cases=[];
  const change=async(ref,group,caption,result,range=ref)=>{
    const before=await sample(ref);
    const start=await status();
    await convert(range);await click(menu(group));await wait(menu(caption));
    const entries=await evaluate('Array.from('+ui(menu(caption))+'.closest("[role=menu]").querySelectorAll("button"),n=>n.ariaLabel)');
    assert.deepEqual(entries,group==='转英文大小写'?['全部大写','全部小写','单词首字母大写','句首字母大写','大小写反转']:['中文标点转英文标点','英文标点转中文标点']);
    await click(menu(caption));await wait(dialog);
    const preview=await evaluate('Array.from('+ui(dialog)+'.querySelectorAll("tr[data-changed=true]"),r=>Array.from(r.cells,c=>c.textContent))');
    assert.ok(preview.some(row=>row[0]===ref&&row[2]===before&&row[3]===result));
    assert.equal((await status()).revision,start.revision);
    await shot('convert-preview-'+(cases.length+1));
    await click(dialog+' [type=submit]');await gone(dialog);
    await roundtrip(before,result,()=>sample(ref));
    assert.equal(await sample('C5'),'17.6');
    cases.push({ref,caption,before,result,cells:preview.length});
  };
  for(const [label,expected] of [
    ['全部大写','TIDE BEACON'],['全部小写','tide beacon'],['单词首字母大写','Tide Beacon'],['句首字母大写','Tide beacon'],['大小写反转','tIDE BEACON'],
  ])await change('B9','转英文大小写',label,expected,'B4:B9');
  await put('H9','A,B.');
  await change('H9','转换中英文符号','英文标点转中文标点','A，B。');
  await change('H9','转换中英文符号','中文标点转英文标点','A,B.');
  await prove('U-C34',{cases});
  await finish(async()=>{
    const cells=await read();
    assert.deepEqual([cells.B4.value,cells.B9.value,cells.C5.value,cells.H9.value],['nORTH PIER','tIDE BEACON','17.6','A,B.']);
    return {B4:cells.B4.value,B9:cells.B9.value,H9:cells.H9.value,neighbor:cells.C5.value};
  });
}
