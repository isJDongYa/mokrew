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
import {homeTools,homeFixtures as searchFixtures} from './check-xlsx-home-tools-desktop.mjs';
export {searchFixtures};
const pane='.sheet-find-dialog[open]';
const query=pane+' input[aria-label="查找内容"]';
const replacement=pane+' input[aria-label="替换为"]';
const active=label=>pane+' button[role=tab][aria-label="'+label+'"][aria-selected=true]';
const input=label=>pane+' input[aria-label="'+label+'"]';
const hits=ref=>pane+' [data-sheet-find-cell="'+ref+'"]';
const action=title=>pane+' button[aria-label="'+title+'"]';
async function keyboard(t,key){
  const modifiers=key==='h'?2:process.platform==='darwin'?4:2;
  for(const type of ['rawKeyDown','keyUp'])await t.call('Input.dispatchKeyEvent',{type,key,code:'Key'+key.toUpperCase(),
    windowsVirtualKeyCode:key.toUpperCase().charCodeAt(0),modifiers});
  await t.frame();
}
export async function checkSearchControls(ctx){
  const t=await homeTools(ctx,'search-controls');
  const {status,click,wait,gone,menu,tool,select,type,esc,grid,roundtrip,read,finish,prove,value,shot,ui,evaluate}=t;
  const cell=ref=>grid+' td[data-cell='+ref+']';
  const before=(await status()).revision;
  await select('B4');await click(tool('查找与选择'));await wait(menu('定位'));
  const entries=await evaluate('Array.from('+ui(menu('定位'))+'.closest("[role=menu]").querySelectorAll("button"),n=>[n.ariaLabel,n.querySelector("kbd")?.textContent||""])');
  assert.deepEqual(entries,[['查找','⌘F'],['替换','⌃H'],['定位','⌘G'],['选择对象',''],['选择窗格','']]);
  await shot('five-find-commands');
  for(const [i,[title]] of entries.slice(0,3).entries()){
    if(i)await click(tool('查找与选择'));
    await click(menu(title));await wait(active(i===2?'定位条件':title));await esc();await gone(pane);
  }
  for(const [key,title] of [['h','替换'],['g','定位条件'],['f','查找']]){
    await click(cell('B4'));await keyboard(t,key);await wait(active(title));
    if(key!=='f'){await esc();await gone(pane)}
  }
  await click(query);await type('Outer Bay');
  await wait(action('查找全部'));await click(action('查找下一个'));
  await wait(hits('B5')+'[aria-selected=true]');await wait(cell('B5')+'.worksheet-active-cell');
  await click(action('查找下一个'));await wait(hits('B8')+'[aria-selected=true]');
  await click(action('上一个'));await wait(hits('B5')+'[aria-selected=true]');
  await click(action('查找全部'));await wait(pane+' [data-sheet-find-count="6"]');
  const refs=await evaluate('Array.from('+ui(pane)+'.querySelectorAll("[data-sheet-find-cell]"),n=>n.dataset.sheetFindCell)');
  assert.deepEqual(refs,['B5','B8','B11','B14','B17','B20']);
  await click(hits('B14'));await wait(cell('B14')+'.worksheet-active-cell');
  await shot('find-all');
  await click(action('替换'));await wait(active('替换'));assert.equal(await value(query),'Outer Bay');
  await wait(pane+' select[aria-label="查找对象"]');await wait(pane+' select[aria-label="范围"]');
  const settings=await evaluate('Array.from('+ui(pane)+'.querySelectorAll("select"),n=>[n.ariaLabel,Array.from(n.options,o=>o.value)])');
  assert.deepEqual(settings.slice(0,2),[['查找对象',['value','formula']],['范围',['workbook','sheet','selection']]]);
  assert.equal((await status()).revision,before);
  const order=async()=>{
    const cells=await read({rowCount:21});return refs.map(ref=>cells[ref].value).join('|');
  };
  const expected=n=>refs.map((_,i)=>i<n?'Cedar Bay':'Outer Bay').join('|');
  const plan=async n=>{
    await click(replacement);await type('Cedar Bay');
    await click(action('预览替换'));await wait(pane+' [data-sheet-replaceable-count="'+n+'"]');
  };
  assert.equal(await order(),expected(0));await plan(6);await click(hits('B5'));await shot('replace-one');
  await click(action('替换所选'));await wait(pane+' [data-sheet-replaceable-count="5"]');await click(action('关闭'));await gone(pane);
  await roundtrip(expected(0),expected(1),order);
  await select('B4');await keyboard(t,'h');await wait(active('替换'));await click(query);await type('Outer Bay');
  await plan(5);await shot('replace-all');
  await click(action('全部替换'));await wait(pane+' [data-sheet-replaceable-count="0"]');await click(action('关闭'));await gone(pane);
  await roundtrip(expected(1),expected(6),order);
  await prove('U-C58',{entries,shortcuts:['⌘F','⌃H','⌘G'],before});
  await prove('U-C59',{refs,traversal:['B5','B8','B5'],picked:'B14',before});
  await prove('U-C60',{settings,first:expected(1),all:expected(6)});
  await finish(async()=>{
    const after=await order();assert.equal(after,expected(6));
    const cells=await read();assert.equal(cells.B4.value,'North Pier');assert.equal(cells.B6.value,'Tide Beacon');
    return {after,untouched:[cells.B4.value,cells.B6.value]};
  });
}
export async function checkSearchScope(ctx){
  const t=await homeTools(ctx,'search-scope');
  const {grid,select,click,bar,status,wait,gone,tool,menu,read,shot,painted,roundtrip,finish,prove,ui,evaluate,until}=t;
  const inputs=[['J4','8'],['J5','Sample'],['J6','=2+3'],['J7','="Example"'],['J8','=1=1'],['J9','=1/0']];
  const values=async()=>{
    const cells=await read();return inputs.map(([ref])=>[ref,cells[ref]?.textKind,String(cells[ref]?.value)]);
  };
  for(const [ref,raw] of inputs){
    const before=(await status()).revision;
    await select(ref);await ctx.pressEnter(bar,raw);
    await until(async()=>(await status()).revision>before,'enter '+ref);
    await painted();
  }
  const valuesNow=await values();
  console.log('scope values',JSON.stringify(valuesNow));
  assert.deepEqual(valuesNow.map(r=>r[1]),['number','text','number','text','boolean','error']);
  await roundtrip(false,true,async()=>(await read()).J9?.textKind==='error');
  const before=(await status()).revision;
  const conditions=[];
  for (const [off,rows] of [
    [[],[4,5,6,7,8,9]],[['公式'],[4,5]],[['常量'],[6,7,8,9]],
    [['文本','逻辑值'],[4,6,9]],[['常量','数字','错误'],[7,8]],
  ]){
    await select('J4:J9');await click(tool('查找与选择'));await click(menu('定位'));await wait(active('定位条件'));
    const centers=await evaluate('Array.from('+ui(pane)+'.querySelectorAll(".sheet-find-data input"),n=>[n.ariaLabel,Math.round(n.getBoundingClientRect().y)])');
    assert.deepEqual(centers.map(row=>row[0]),['常量','公式','数字','文本','逻辑值','错误']);
    assert.equal(new Set(centers.slice(2).map(row=>row[1])).size,1);
    if(!off.length){
      await click(input('常量'));await click(input('公式'));await wait(action('定位')+':disabled');
      await click(input('公式'));await click(input('常量'));
    }
    for(const name of off)await click(input(name));
    await shot('go-condition-'+conditions.length);await click(action('定位'));await gone(pane);
    const actual=()=>evaluate('Array.from('+ui(grid)+'.querySelectorAll("td[data-cell][aria-selected=true]"),n=>n.dataset.cell)');
    const expected=rows.map(r=>'J'+r);
    console.log('matched',JSON.stringify(await actual()));
    await until(async()=>JSON.stringify(await actual())===JSON.stringify(expected),'select '+expected);
    conditions.push({off,expected,centers});
  }
  assert.equal((await status()).revision,before);
  await prove('U-C61',{valuesNow,conditions,before});
  await finish(async()=>{const cells=await values();assert.deepEqual(cells,valuesNow);return {cells}});
}
