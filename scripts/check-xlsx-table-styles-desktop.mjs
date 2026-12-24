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
import {copyFileSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {strFromU8,unzipSync} from 'fflate';

const file='xlsx-04-tables-validation-review.xlsx';
export const tableStylesFixtures=[file];
const grid='.worksheet-grid:not([hidden])';
const cell=ref=>grid+' td[data-cell="'+ref+'"]';
const button=label=>'.document-ribbon button[aria-label="'+label+'"]';
const name='.worksheet-formula-editing>input:first-child';
const tab=id=>'.document-ribbon [data-office-tab="'+id+'"]';
const flags=['标题行','汇总行','第一列','最后一列','镶边行','镶边列'];
const initial=[true,false,false,false,true,false];

async function openTable(ctx,prefix){
  const {resize,openOffice,activeDocument,host,ui,evaluate,call,until,pressEnter,mouseClick,shot,
    saveDocument,savedChecklistSamples:folder,project}=ctx;
  const filename=join(project,file);
  const events=[];
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const visible=s=>evaluate('Boolean('+ui(s)+'?.getClientRects().length && !'+ui(s)+'.closest("[inert]"))');
  const wait=s=>until(()=>visible(s),'visible '+s);
  const gone=s=>until(async()=>!await visible(s),'closed '+s);
  const frames=()=>evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))');
  const tap=async s=>{
    await wait(s);
    await until(()=>evaluate('!'+ui(s)+'.disabled'),'enabled '+s);
    await frames();await mouseClick(s);await frames();
  };
  const select=async ref=>{await pressEnter(name,ref);await wait(cell(ref)+'.worksheet-active-cell');await frames()};
  const escape=async()=>{
    for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
    await frames();
  };
  const change=async(label,s,delta=1)=>{
    const before=await status();
    await tap(s);
    const after=await until(async()=>{const next=await status();return before.revision!==next.revision&&next},'revision '+label);
    assert.equal(after.cursor-before.cursor,delta);
    await until(()=>evaluate(ui(grid)+'?.dataset.documentRevision==='+JSON.stringify(String(after.revision))),'paint '+label);
    await frames();
  };
  const undo=()=>change('undo','.office-quick-actions button[aria-label="撤销"]:not(:disabled)',-1);
  const capture=async(label,details={})=>{
    const {revision,cursor,dirty}=await status();
    const active=await evaluate(ui(grid+' td.worksheet-active-cell')+'?.dataset.cell');
    events.push({label,revision,cursor,dirty,active,...details});
    if(folder)writeFileSync(join(folder,prefix+'.json'),JSON.stringify(events,null,2)+'\n');
    console.log('table',prefix,label,revision,cursor,active);
    await shot(prefix+'-'+label);
  };
  const save=async label=>{
    await saveDocument();
    if(folder)copyFileSync(filename,join(folder,label+'.xlsx'));
    return unzipSync(readFileSync(filename));
  };
  const table=async()=>{
    await tap(tab('table'));
    await wait(button('标题行'));
  };
  await resize(1830,998);
  await openOffice(file,grid);
  if(!await visible(name))await tap('.document-mode[aria-label="编辑"]');
  await wait(name);await select('C5');await table();
  return {tap,wait,gone,visible,status,frames,select,escape,change,undo,capture,save,table};
}

export async function checkTableRecommendations(ctx){
  const {ui,until,evaluate,passed,gridValue,shot}=ctx;
  const {tap,wait,gone,status,change,undo,capture,save,table,escape}=await openTable(ctx,'table-reports');
  const modal='dialog.sheet-pivot-recommend[open]';
  const tile=modal+' .sheet-recommend-tile';
  const submit=modal+' .sheet-recommend-footer .primary-button';
  const buttonAt=i=>tile+':nth-child('+i+') button:first-child';
  const launch=async()=>{await tap(button('一键生成透视表'));await wait(buttonAt(1))};
  try{
    const original=await status();
    await launch();
    assert.ok(await evaluate(ui(submit)+'.disabled'));
    const contents=await evaluate('Array.from(document.querySelectorAll('+JSON.stringify(tile)+')).map(t=>({title:t.querySelector("strong").textContent,rows:Array.from(t.querySelectorAll("tr")).map(r=>Array.from(r.cells).map(c=>c.textContent))}))');
    assert.equal(contents.length,4);
    assert.deepEqual(contents[0].rows,[['Station','计数项:Reading'],['North Pier','6'],['Outer Bay','6'],['Tide Beacon','6'],['总计','18']]);
    assert.deepEqual(contents[1].rows.slice(1),[['Pending','12'],['Reviewed','6'],['总计','18']]);
    assert.deepEqual(contents[2].rows,[['Severity','计数项:Reading'],['1','4'],['2','4'],['3','4'],['4','3'],['5','3'],['总计','18']]);
    assert.deepEqual(contents[3].rows.at(-1),['总计','12','6','18']);
    await capture('cards',{contents});
    await tap(buttonAt(1));
    await tap(tile+':first-child .sheet-recommend-expand');
    await tap(modal+' [aria-label="下一项"]');
    await capture('detail');
    await escape();
    await tap(modal+' [aria-label="换一组"]');
    await capture('more');
    await tap(modal+' [aria-label="取消"]');
    await gone(modal);
    assert.equal((await status()).revision,original.revision);
    await capture('cancel');
    await table();await launch();await tap(buttonAt(1));
    await capture('chosen');
    await change('add report',submit);
    await gone(modal);
    await wait('.worksheet-tab[aria-label="Sheet1"][aria-selected="true"]');
    await wait(cell('A1')+'.worksheet-active-cell');
    await gridValue('Sheet1','B7','18');
    await capture('created');
    await tap(cell('B4'));
    const dock='.sheet-pivot-dock';
    await wait(dock+' [data-pivot-field]');
    const fields=await evaluate('Array.from(document.querySelectorAll(".sheet-pivot-dock [data-pivot-field]")).map(e=>e.innerText.trim())');
    assert.equal(fields.length,6);
    await capture('fields',{fields});
    const parts=await save('table-report');
    assert.match(strFromU8(parts['xl/pivotCache/mokrewCache1.xml']),/worksheetSource[^>]+name="ReviewRecords"/);
    assert.match(strFromU8(parts['xl/pivotTables/mokrewPivot1.xml']),/ref="A3:B7"/);
    await undo();
    await gone('.worksheet-tab[aria-label="Sheet1"]');
    await gridValue('Review','C5','17.6');
    await capture('undo');
    passed('U-K12');
  }catch(error){
    await shot('table-reports-failure');
    console.error(await evaluate('document.querySelector(".sheet-recommend-status")?.textContent??document.querySelector(".sheet-pivot-dock")?.innerText??document.querySelector("#notice")?.innerText'));
    throw error;
  }
}
export async function checkTableStyles(ctx){
  const {ui,until,evaluate,call,mousePoint,passed,gridValue,shot}=ctx;
  const {tap,wait,visible,gone,status,change,undo,capture,save,table,escape,frames,select}=await openTable(ctx,'table-styles');
  const box=ref=>cell(ref)+' button.worksheet-filter-button';
  const menu='.sheet-table-catalog';
  const checked=async(expected=initial)=>{
    const actual=await evaluate('['+flags.map(label=>ui(button(label))).join(',')+'].map(c=>c.getAttribute("aria-checked")==="true")');
    assert.deepEqual(actual,expected);
    return {checked:actual};
  };
  const painted=selector=>evaluate('Array.from(document.querySelectorAll('+JSON.stringify(selector)+')).map(n=>({name:n.ariaLabel,pressed:n.ariaPressed,width:n.clientWidth}))');
  try{
    const start=await status();
    assert.equal(await visible(button('自动筛选')),false);
    assert.equal(await visible(button('筛选选项')),false);
    const controls=['表名称','调整表格大小','删除重复项','转换为区域','插入表格切片器','一键生成透视表',...flags,'表格样式'];
    const layout=await evaluate('['+controls.map(title=>ui('.document-ribbon [aria-label="'+title+'"]')).join(',')+'].map(n=>{const r=n?.getBoundingClientRect();return r&&[n.ariaLabel,r.x,r.y,r.width,r.height]})');
    await capture('ribbon',{layout,...await checked()});
    assert.ok(layout.every(r=>r&&r[3]>0),JSON.stringify(layout));
    const x=i=>layout[i][1], y=i=>layout[i][2];
    assert.ok(x(0)<x(1)&&x(1)<x(2)&&x(2)===x(3)&&y(2)<y(3)&&x(3)<x(4)&&x(4)<x(5)&&x(5)<x(6)&&x(6)<x(7)&&x(7)<x(10)&&x(10)<x(12));
    assert.equal(y(6),y(7));assert.equal(y(8),y(9));assert.ok(y(6)<y(8));
    const strip=await painted('.sheet-table-strip-tools .sheet-table-sample');
    assert.equal(strip.length,9);
    assert.ok(strip.some(t=>t.name==='TableStyleMedium2'&&t.pressed==='true'));
    await tap(button('表格样式'));
    await wait(menu+' caption');
    const all=await painted(menu+' .sheet-table-sample');
    assert.equal(all.length,61);
    assert.equal(all.filter(t=>t.pressed==='true').length,1);
    const sizes=await evaluate('['+ui(menu)+','+ui(menu+' .sheet-table-swatches')+'].map(n=>[n.clientWidth,n.scrollWidth,n.clientHeight,n.scrollHeight])');
    assert.ok(sizes.every(([width,scroll])=>width>=scroll));
    assert.ok(sizes[1][3]>sizes[1][2]);
    await until(()=>evaluate(ui(menu+' tbody')+'?.innerText.includes("North Pier")'),'current table sample');
    await capture('gallery',{strip,sizes,all});
    await tap(menu+' [aria-label="强调色 2"]');
    const orange=menu+' [aria-label="TableStyleLight3"]';
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...await mousePoint(orange)});
    await until(()=>evaluate(ui(menu+' caption')+'?.innerText==="TableStyleLight3"'),'accent 2 preview');
    await capture('theme');
    const dark=menu+' [aria-label="TableStyleDark5"]';
    await evaluate(ui(dark)+'.scrollIntoView({block:"center"})');
    await frames();
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...await mousePoint(dark)});
    await until(()=>evaluate(ui(menu+' caption')+'?.innerText==="TableStyleDark5"'),'scrolled preview');
    await capture('scrolled');
    await escape();await gone(menu);
    assert.equal((await status()).revision,start.revision);
    await tap(button('表格样式'));
    await tap(menu+' .sheet-table-more button:last-child');
    await wait('.sheet-beautify-pane');
    await capture('more');
    await tap('.sheet-beautify-pane button[aria-label="关闭"]');await gone('.sheet-beautify-pane');
    assert.equal((await status()).revision,start.revision);
    await table();await tap(button('表格样式'));await tap(menu+' [aria-label="强调色 2"]');
    await change('orange',orange);
    await table();
    await wait('.sheet-table-strip-tools [aria-label="TableStyleLight3"][aria-pressed=true]');
    await capture('applied',await checked());
    const styled=await save('table-style');
    assert.match(strFromU8(styled['xl/tables/table1.xml']),/TableStyleLight3/);
    await table();await tap(button('表格样式'));
    await change('clear table style',menu+' .sheet-table-more button:first-child');
    await table();await checked();
    const cleared='.sheet-table-strip-tools [data-variant=clear][aria-pressed=true]';
    await wait(cleared);
    await change('first column without style name',button('第一列'));
    await table();await wait(cleared);
    await capture('unnamed',await checked([true,false,true,false,true,false]));
    const unnamed=await save('table-unnamed');
    const flagsOnly=strFromU8(unnamed['xl/tables/table1.xml']).match(/<[^<>]*tableStyleInfo\b[^>]*>/u)?.[0];
    assert.ok(flagsOnly);
    assert.doesNotMatch(flagsOnly,/\sname=/u);
    assert.match(flagsOnly,/\sshowFirstColumn="1"/u);
    assert.match(flagsOnly,/\sshowRowStripes="1"/u);
    await undo();await table();await wait(cleared);await checked();
    await undo();await table();
    await wait('.sheet-table-strip-tools [aria-label="TableStyleLight3"][aria-pressed=true]');
    await undo();
    for(const i of [2,3,5,4,0]){
      await table();
      await checked();
      await change(flags[i],button(flags[i]));
      await table();
      await capture('flag'+i,await checked(initial.map((v,j)=>i===j?!v:v)));
      if(i===0){
        assert.equal(await evaluate(ui(cell('A3'))+'?.textContent.trim()??""'),'');
        assert.equal(await visible(box('C3')),false);
        await gridValue('Review','A4','RV-1');
      }
      await undo();
    }
    await gridValue('Review','A3','Record');
    await table();
    await change('totals',button('汇总行'));
    await table();
    await capture('total',await checked([true,true,false,false,true,false]));
    await gridValue('Review','F22','18');
    assert.equal(await evaluate(ui(cell('C22'))+'?.textContent.trim()??""'),'');
    await select('C22');await tap(box('C22'));
    const names=await evaluate('Array.from(document.querySelectorAll("[role=menuitemradio]")).map(n=>n.ariaLabel)');
    assert.deepEqual(names,['无','平均值','计数','数值计数','最大值','最小值','求和','标准差','方差']);
    await capture('choices',{names});
    await change('sum','[role=menuitemradio][aria-label="求和"]');
    await gridValue('Review','C22','397.8');
    await capture('sum');
    const total=await save('table-total');
    assert.match(strFromU8(total['xl/tables/table1.xml']),/totalsRowFunction="sum"/);
    await undo();await undo();
    await select('C5');await table();await checked();
    await tap(tab('data'));
    await change('filter',button('自动筛选'));await wait(box('D3'));
    await capture('filter');
    await tap(box('D3'));
    await tap('.worksheet-filter-values .worksheet-filter-choice[title="Pending"] input');
    await change('Reviewed','.worksheet-filter-values button[aria-label="确定"]');
    await wait('.worksheet-filter-summary[data-visible="6"]');
    await capture('filtered');
    await select('C4');await tap(tab('data'));
    await change('show all',button('全部显示'));
    await wait('.worksheet-filter-summary[data-visible="18"]');await wait(box('D3'));
    await capture('cleared');
    await change('off',button('自动筛选'));
    assert.equal(await visible(box('D3')),false);
    await gridValue('Review','D5','Pending');
    await capture('filteroff');
    passed('U-K06','U-K07','U-K08','U-K09','U-K10');
  }catch(error){
    await shot('table-styles-failure');
    console.error(await evaluate('document.querySelector("#notice")?.innerText'));
    throw error;
  }
}
