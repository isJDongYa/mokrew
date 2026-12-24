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
export const reportFixtures=['xlsx-117-shared-harbor-pivot.xlsx'];
const sheet='workbook:sheet:2',tab=name=>'.worksheet-tab[aria-label="'+name+'"]';
const field=label=>'.form-popover [aria-label="'+label+'"]',submit='.form-popover button[type=submit]';
const ribbon=key=>'.document-ribbon [data-office-tab="'+key+'"]',analysis=ribbon('pivot'),design=ribbon('pivotDesign');
const cell=ref=>'.worksheet-grid:not([hidden]) td[data-cell="'+ref+'"]';
const dock='.sheet-pivot-dock';
async function reportTools(ctx,record){
 const t=await homeTools(ctx,record,reportFixtures[0]);
 const {click,wait,menu,tool,select}=t;
 const book=async()=>(await t.preview('workbench')).workbook.sheets;
 const report=async()=> (await book()).find(s=>s.id===sheet)?.pivotReports[0];
 const settings=async()=> (await report())?.presentation;
 const cells=async(id=sheet)=>t.read({sheet:id,rowCount:16,columnCount:12});
 const value=async(ref,id)=>String((await cells(id))[ref]?.value??'');
 const choose=async(key,...names)=>{await click(tool(key));for(const n of names)await click(menu(n))};
 const set=async(key,v)=>{await wait(field(key));await ctx.valueOf(field(key),String(v))};
 const save=async()=>{await click(submit);await t.gone(submit)};
 const chart=async()=> (await book()).find(s=>s.id===sheet)?.drawings;
 const show=async(ref='B5',page=analysis)=>{await select(ref);await wait(analysis);await click(page)};
 const menuList=async(key)=>{
   await click(tool(key));await t.wait('[role=menu]');
   return t.evaluate('[...document.querySelectorAll("[role=menu] button")].filter(n=>n.getClientRects().length).map(n=>[n.ariaLabel,n.disabled,n.getAttribute("aria-checked")])');
 };
 await ctx.resize(2030,992);await click(tab('Port summary'));await wait(cell('B5'));assert.equal(await value('B5'),'130');
 return {...t,book,report,settings,cells,value,choose,set,save,show,menuList,chart};
}
export async function checkPivotMain(ctx){
 const t=await reportTools(ctx,'pivot-main');
 const {click,select,wait,gone,tool,shot,ui,evaluate,prove,report,roundtrip,show,value}=t;
 await select('A1');await gone(analysis);await gone(design);await gone(dock);
 await click(ribbon('home'));await select('B5');await wait(analysis);await wait(design);await wait(dock+' [data-pivot-field="3"]');
 await wait(ribbon('home')+'[aria-selected=true]');await shot('xlsx-pivot-home');
 await select('D4');await gone(analysis);await gone(design);await gone(dock);
 const outside=await t.shown(dock);await show();
 await prove('U-M01',{during:['pivot','pivotDesign','fields'],outside});
 const output='output[data-active-pivot-field]',name='output[data-pivot-name]';
 await wait(output+'[data-active-pivot-field=Amount]');assert.equal(await t.text(output),'Sum of Amount');assert.equal(await t.text(name),'PortTotals');
 await shot('xlsx-pivot-names');await select('A4');await wait(output+'[data-active-pivot-field=Port]');assert.equal(await t.text(output),'Port');
 await click(tool('透视表名称'));await t.set('报表名称','PortDelta');await t.save();await roundtrip('PortTotals','PortDelta',async()=>(await report()).name);
 await wait(name+'[data-pivot-name=PortDelta]');await shot('xlsx-pivot-renamed');await prove('U-M02',{value:'Sum of Amount',row:'Port',newName:'PortDelta'});
 const preview=async(ref,enabled)=>{
   await select(ref);await t.call('Input.insertText',{text:'='});await wait('.worksheet-editing .worksheet-cell-input');
   await click(cell('B5'));await t.frame();
   const expression=await evaluate(ui(t.bar)+'.value');
   assert.equal(expression,enabled?'=GETPIVOTDATA("Amount",$A$3,"Port","South")':'=B5');
   await shot('xlsx-pivot-reference-'+ref);await t.enter();
   const formula=async()=>(await t.cells())[ref]?.formula??'';
   await roundtrip('',expression.slice(1),formula);assert.equal(await value(ref),'130');
   return expression;
 };
 const toggle=async current=>{
   await show();
   const rows=await t.menuList('透视表选项菜单');
   assert.deepEqual(rows.map(r=>r[0]),['选项','显示报表筛选页','生成 GetPivotData']);
   assert.equal(rows[1][1],true);assert.equal(rows[2][2],String(current));
   await click(t.menu('生成 GetPivotData'));
 };
 const on=await preview('D4',true);await toggle(true);const off=await preview('D5',false);await toggle(false);
 await t.prove('U-M03',{on,off});
 await t.finish(async()=>{
   assert.equal((await report()).name,'PortDelta');const data=await t.cells();
   assert.equal(data.D4.formula,on.slice(1));assert.equal(data.D5.formula,off.slice(1));
   assert.equal(await value('D4'),'130');assert.equal(await value('D5'),'130');return {one:data.D4.formula,two:data.D5.formula,name:(await report()).name};
 });
}
export async function checkPivotValues(ctx){
 const t=await reportTools(ctx,'pivot-values');
 const {show,click,tool,wait,set,save,roundtrip,shot,report,settings,value}=t;
 await show();
 const original=await t.status();await click(tool('值字段设置'));await wait(submit);
 assert.equal(await t.evaluate(t.ui(field('源名称'))+'.value'),'Amount');assert.equal(await t.evaluate(t.ui(field('自定义名称'))+'.value'),'Sum of Amount');
 await set('自定义名称','Declined');await t.esc();await t.gone(submit);assert.equal((await t.status()).revision,original.revision);
 const measure=async()=>{const r=await report(),s=await settings();return [r.valueCaption,r.subtotal,s.showDataAs,s.numberFormatId].join('/')};
 await click(tool('值字段设置'));await set('自定义名称','Port share');await set('汇总方式','average');
 await set('值显示方式','percentOfTotal');await set('数字格式','10');await shot('xlsx-pivot-measure');await save();
 const result='Port share/average/percentOfTotal/10';
 await roundtrip('Sum of Amount/sum/normal/0',result,measure);
 assert.equal(await value('B3'),'Port share');await shot('xlsx-pivot-percent');
 const amount=await value('B5');assert.notEqual(amount,'130');assert.ok((await t.text(cell('B5'))).includes('%'),amount);
 await t.prove('U-M04',{result,amount});
 await t.finish(async()=>{
   assert.equal(await measure(),result);assert.equal(await value('B5'),amount);assert.equal(await value('B3'),'Port share');return {result,amount};
 });
}
export async function checkPivotDisplay(ctx){
 const t=await reportTools(ctx,'pivot-display');
 const {wait,click,tool,report,roundtrip,prove,show,shot,choose,menuList,value}=t;
 await show('B4');
 const enabled=async(label,wanted)=>wait(tool(label)+(wanted?':not(:disabled)':':disabled'));
 await enabled('组合选择',false);await enabled('取消组合',false);
 await show('B5');await enabled('隐藏当前项',true);await enabled('展开字段',false);await enabled('折叠字段',false);
 const rev=(await t.status()).revision;await click(tool('隐藏当前项'));
 await t.until(()=>t.evaluate('document.querySelector("#notice")?.textContent.includes("不能隐藏")'),'value cannot be hidden');
 assert.equal((await t.status()).revision,rev);assert.equal(await value('B5'),'130');await shot('xlsx-pivot-hide-value');
 await show('A4:A5');await enabled('组合选择',true);await click(tool('组合选择'));await t.set('组名称','All ports');await t.save();
 await roundtrip('North','All ports',()=>value('A4'));assert.equal(await value('B4'),'210');
 await shot('xlsx-pivot-group');await show('A4');await enabled('取消组合',true);await click(tool('取消组合'));
 await roundtrip('All ports','North',()=>value('A4'));assert.equal(await value('B5'),'130');
 await prove('U-M06',{members:['North','South'],group:'All ports',total:210});
 await show('B5');const rows=await menuList('清除');assert.deepEqual(rows.map(r=>r.slice(0,2)),[['全部清除',false],['清除筛选',true]]);await t.esc();
 await show('A4');await enabled('隐藏当前项',true);await click(tool('隐藏当前项'));await roundtrip('North','South',()=>value('A4'));
 assert.equal(await value('B4'),'130');assert.equal((await report()).filtered,true);await shot('xlsx-pivot-hidden');
 await prove('U-M05',{value:'blocked',hidden:'North',remaining:'South',amount:'130'});
 await show('B4');await choose('清除','清除筛选');await roundtrip('South','North',()=>value('A4'));
 assert.equal((await report()).filtered,false);assert.equal(await value('B6'),'210');
 await show('B4');await choose('清除','全部清除');await wait(submit);await t.save();
 await roundtrip('North','',()=>value('A4'));assert.ok(await report());assert.equal(await value('B6'),'');
 await shot('xlsx-pivot-cleared');await prove('U-M09',{menu:rows,report:(await report()).name,retained:true});
 await t.finish(async()=>{assert.equal(await value('A4'),'');assert.equal((await report()).name,'PortTotals');return {retained:true,contents:await value('B6')}});
}
export async function checkPivotChart(ctx){
 const t=await reportTools(ctx,'pivot-chart');
 const {click,tool,wait,shot,show,roundtrip,chart,prove}=t;await show();
 const button=tool('数据透视图');await click(button);await wait(submit);
 const types=await t.evaluate('[...'+t.ui(field('图表类型'))+'.options].map(o=>o.value)');assert.ok(types.includes('line'));
 assert.equal(await t.shown(field('行字段')),false);
 await t.set('放置位置','E4');await t.esc();await t.gone(submit);assert.equal((await chart()).length,0);
 await click(button);await t.set('图表类型','line');await t.set('标题','Ports');await t.set('放置位置','E4');await shot('xlsx-pivot-chart-form');await t.save();
 await roundtrip(0,1,async()=> (await chart()).length);
 const check=async()=>{
   const {anchor,chart:content}=(await chart())[0];
   assert.deepEqual([anchor.from.column,anchor.from.row],[5,4]);
   const series=content.plots[0].series[0];assert.deepEqual(series.values,[80,130]);assert.ok(content.pivotSource);
   await wait('.worksheet-drawing .office-chart');return {anchor,values:series.values,pivotSource:content.pivotSource};
 };
 const applied=await check();await shot('xlsx-pivot-chart');await prove('U-M12',{types,...applied});await t.finish(check);
}
const slot=name=>dock+' [data-pivot-axis="'+name+'"] select';
const applyFields=dock+' button[aria-label="应用透视字段"]';
export async function checkPivotTotals(ctx){
 const t=await reportTools(ctx,'pivot-totals');
 const {wait,click,tool,show,report,value,shot,roundtrip,choose}=t;
 const ref=async()=> (await report()).reference;
 await show('B5',design);await wait(slot('column'));await ctx.valueOf(slot('column'),'2');await click(applyFields);
 await roundtrip('A3:B6','A3:D7',ref);
 const measures=[];
 for(const [label,before,range,row,column] of [['对行和列禁用','A3:D7','A3:C6',false,false],['仅对行启用','A3:C6','A3:D6',true,false],
   ['仅对列启用','A3:D6','A3:C7',false,true],['对行和列启用','A3:C7','A3:D7',true,true]]){
   await show('B5',design);
   const menu=await t.menuList('总计');assert.deepEqual(menu.map(v=>v[0]),['对行和列启用','对行和列禁用','仅对行启用','仅对列启用']);
   await click(t.menu(label));await roundtrip(before,range,ref);
   const samples=[await value('D5'),await value('B7'),await value('D7')];
   assert.deepEqual(samples,[row?'80':'',column?'50':'',row&&column?'210':'']);
   await shot('xlsx-pivot-totals-'+range.slice(3));measures.push({label,range,samples});
 }
 await t.prove('U-M16',{measures});
 await t.finish(async()=>{assert.equal(await ref(),'A3:D7');assert.equal(await value('D7'),'210');return {ref:await ref(),total:await value('D7')}});
}
export async function checkPivotDesign(ctx){
 const t=await reportTools(ctx,'pivot-design');
 const {settings,evaluate,ui,click,tool,show,report,value,shot,roundtrip,choose,wait}=t;
 const states=[];
 const labels=async()=>Promise.all(['A4','A5','A6'].map(r=>value(r)));
 const sample=async()=>{
   const p=await settings();
   const geometry=await evaluate(`['A4','A5','A6'].map(ref=>{
     const a=document.querySelector('td[data-cell="'+ref+'"]'),b=a.getBoundingClientRect(),c=a.querySelector('.worksheet-cell-text').getBoundingClientRect();
     return [ref,b.width,b.height,b.top,c.left-b.left];
   })`);
   assert.deepEqual(await labels(),['North','South','Grand Total']);
   states.push({layout:p.layout,repeat:p.repeatLabels,blank:p.insertBlankRow,geometry});
 };
 const change=async(key,menu,label,before,after)=>{
   await show('B5',design);await choose(menu,label);await roundtrip(before,after,async()=> (await settings())[key]);
   await sample();await shot('xlsx-pivot-design-'+states.length);
 };
 await change('layout','报表布局','以压缩形式显示','tabular','compact');
 await change('layout','报表布局','以大纲形式显示','compact','outline');
 await change('repeatLabels','报表布局','重复所有项目标签',false,true);
 await change('repeatLabels','报表布局','不显示重复项目标签',true,false);
 await change('layout','报表布局','以表格形式显示','outline','tabular');
 await t.prove('U-M17',{layouts:states.slice()});
 await change('insertBlankRow','空行','在每个项目后插入空行',false,true);
 await change('insertBlankRow','空行','删除每个项目后的空行',true,false);
 assert.equal(await t.evaluate(ui(t.field)+'.value'),'B5');
 await t.prove('U-M18',{changes:states.slice(-2),active:'B5'});
 const tile=name=>'.sheet-pivot-styles .pivot-style-tile[aria-label="'+name+'"]';
 const style=async()=> (await settings()).style.name;
 await show('B5',design);await wait(tile('PivotStyleLight16')+'[aria-pressed=true]');
 await click(tool('透视表样式'));await wait('.pivot-style-gallery');
 const count=await evaluate('document.querySelectorAll(".pivot-style-gallery table").length');assert.equal(count,84);
 await t.hover('.pivot-style-gallery '+tile('PivotStyleMedium8'));await shot('xlsx-pivot-styles');await t.esc();assert.equal(await style(),'PivotStyleLight16');
 await click(tool('透视表样式'));await click('.pivot-style-gallery '+tile('PivotStyleMedium8'));
 await roundtrip('PivotStyleLight16','PivotStyleMedium8',style);
 await wait(tile('PivotStyleMedium8')+'[aria-pressed=true]');await shot('xlsx-pivot-medium');
 await t.prove('U-M20',{count,current:await style()});
 await t.finish(async()=>{
   const p=await settings();assert.deepEqual([p.layout,p.repeatLabels,p.insertBlankRow,p.style.name],['tabular',false,false,'PivotStyleMedium8']);
   assert.deepEqual(await labels(),['North','South','Grand Total']);return p;
 });
}
export async function checkPivotFields(ctx){
 const t=await reportTools(ctx,'pivot-fields');
 const {wait,click,tool,show,report,value,shot,roundtrip,select,ui,evaluate}=t;
 await show();const pin=dock+' button[aria-label="固定字段列表"]';
 await wait(slot('row'));await click(pin);await select('D4');await wait(pin+'[aria-pressed=true]');
 await click(dock+' button[aria-label="关闭"]');await t.gone(dock);await show();
 await wait(slot('row'));await shot('xlsx-pivot-dock');
 const check=index=>dock+' [data-pivot-field="'+index+'"] input[type=checkbox]';
 const selected=async key=>evaluate(ui(slot(key))+'.value');
 await click(check(1));assert.equal(await selected('column'),'1');await click(check(1));assert.equal(await selected('column'),'');
 const {cdpEvent,call,mousePoint,until}=ctx,popup=dock;
 const enabled=(s,v)=>until(()=>evaluate(ui(s)+'.value==='+JSON.stringify(v)),'assigned '+s);
  async function drag(index,axis){
    const field=popup+' [data-pivot-field='+JSON.stringify(String(index))+']';
    const drop=popup+' [data-pivot-axis='+JSON.stringify(axis)+']';
    const from=await mousePoint(field);
    const to=await until(()=>evaluate(`(() => {
      const zone=${ui(drop)};
      for(const target of [...zone.children,zone]){
        const box=target.getBoundingClientRect(), x=box.x+box.width/2, y=box.y+box.height/2;
        if(zone.contains(document.elementFromPoint(x,y))) return {x,y};
      }
    })()`),'a visible part of the '+axis+' field slot accepts the pointer');
    let data;
    await call('Input.setInterceptDrags',{enabled:true});
    try {
      await call('Input.dispatchMouseEvent',{type:'mouseMoved',...from});
      await call('Input.dispatchMouseEvent',{type:'mousePressed',...from,button:'left',buttons:1,clickCount:1});
      const [drag]=await Promise.all([cdpEvent('Input.dragIntercepted'),
        call('Input.dispatchMouseEvent',{type:'mouseMoved',x:from.x,y:from.y+12,button:'left',buttons:1})]);
      data=drag.data;
      assert.ok(data.items.some(item=>item.mimeType==='text/x-mokrew-pivot-field'&&item.data===String(index)));
      for(const type of ['dragEnter','dragOver']) await call('Input.dispatchDragEvent',{type,...to,data});
      await until(()=>evaluate(`(() => {
        const zone=${ui(drop+'[data-drop-target]')};
        return zone && getComputedStyle(zone).boxShadow!=='none';
      })()`),'the real drag displays the insertion line on the '+axis+' slot');
      await call('Input.dispatchDragEvent',{type:'drop',...to,data});
      data=undefined;
    } finally {
      if(data)await call('Input.dispatchDragEvent',{type:'dragCancel',...to,data});
      await call('Input.dispatchMouseEvent',{type:'mouseReleased',...to,button:'left',clickCount:1});
      await call('Input.setInterceptDrags',{enabled:false});
    }
    await enabled(drop+' select',String(index));
  }
 await drag(2,'column');await drag(4,'filter');await drag(1,'row');await drag(0,'value');await drag(3,'value');await drag(0,'row');
 assert.deepEqual(await Promise.all(['row','column','value','filter'].map(selected)),['0','2','3','4']);
 await shot('xlsx-pivot-dragged');await click(check(4));assert.equal(await selected('filter'),'');
 await click(applyFields);await roundtrip('A3:B6','A3:D7',async()=> (await report()).reference);
 await t.prove('U-M13',{rows:'Port',columns:'Shift',value:'Amount',removed:'Inspected',total:await value('D7')});
 for(const [key,caption] of [['showDrill','加减按钮'],['showHeaders','字段标题']]){
   await show();await wait(tool(caption)+'[aria-pressed=true]');await click(tool(caption));await roundtrip(true,false,async()=> (await report())[key]);
   await wait(tool(caption)+'[aria-pressed=false]');await shot('xlsx-pivot-'+key);
   if(key==='showHeaders')await wait(cell('A4')+'[data-pivot-hidden-caption]');
 }
 assert.equal(await value('D7'),'210');await t.prove('U-M14',{headers:false,drill:false,total:await value('D7')});
 await t.finish(async()=>{
   const r=await report();assert.deepEqual([r.showDrill,r.showHeaders,r.columnField],[false,false,2]);
   assert.equal(await value('D7'),'210');return {reference:r.reference,headers:false,drill:false,total:'210'};
 });
}
const sibling='workbook:sheet:3',origin='workbook:sheet:1';
export async function checkPivotCalculation(ctx){
 const t=await reportTools(ctx,'pivot-calculation');
 const {show,click,tool,menu,wait,gone,set,shot,report,value,roundtrip,book}=t;
 const panel='.pivot-calculations',apply=panel+' .primary-button',name='字段、项目和集';
 const open=async title=>{await show();await t.choose(name,title);await wait(panel)};
 const state=async()=>[(await report()).cacheId,await value('B4'),await value('B5'),await value('B6'),await value('B6',sibling)].join('/');
 await show();const commands=await t.menuList(name);
 assert.deepEqual(commands.map(c=>c.slice(0,2)),[['计算字段',false],['计算项',true],['求解次序',false],['列出公式',false]]);
 await shot('xlsx-pivot-formulas');await click(menu('求解次序'));await wait(panel);
 for(const b of ['上移','下移'])await wait(panel+' '+t.button(b)+':disabled');
 await wait(apply+':disabled');await t.esc();await gone(panel);
 await open('列出公式');assert.ok((await t.text(panel)).includes('没有计算公式'));await t.esc();await gone(panel);
 await open('计算字段');assert.ok((await t.text(panel)).includes('共享缓存'));
 await set('名称','Amount');await set('公式','=Amount*2');await click(apply);
 await t.until(()=>t.evaluate('document.querySelector("#notice")?.textContent.includes("已被使用")'),'reject repeated field name');
 assert.equal(await state(),'1/80/130/210/210');assert.equal((await t.status()).cursor,0);
 await shot('xlsx-pivot-formula-duplicate');
 await set('名称','Twice');await set('公式','=Amount/0');await click(apply);
 await t.until(()=>t.evaluate('document.querySelector("#notice")?.textContent.includes("除数")'),'refused calculation');
 assert.equal(await state(),'1/80/130/210/210');assert.equal((await t.status()).cursor,0);
 await shot('xlsx-pivot-formula-invalid');await set('公式','=Amount*2');await click(apply);await gone(panel);
 await roundtrip('1/80/130/210/210','2/160/260/420/210',state);await open('列出公式');
 assert.ok((await t.text(panel)).includes('Twice = Amount*2'));await shot('xlsx-pivot-formula-list');await t.esc();await gone(panel);
 await t.prove('U-M11',{commands,state:await state(),formula:(await report()).calculations.fields[0]});
 await t.finish(async()=>{assert.equal(await state(),'2/160/260/420/210');const calc=(await report()).calculations;
   assert.equal(calc.fields[0].name,'Twice');assert.equal((await book()).find(s=>s.id===sibling).pivotReports[0].cacheId,1);
   return {calculation:calc.fields[0],state:await state()}});
}
export async function checkPivotRefresh(ctx){
 const t=await reportTools(ctx,'pivot-refresh');
 const {click,wait,tool,menu,show,report,value,shot,roundtrip,evaluate,ui}=t;
 const totals=async()=>[await value('B6'),await value('B6',sibling)].join('/');
 const modify=async(before,after,old)=>{
   await click(tab('Source data'));await t.select('D2');await ctx.pressEnter(t.bar,after);
   await roundtrip(before,after,()=>value('D2',origin));
   await click(tab('Port summary'));await show();assert.equal(await totals(),old);
 };
 await modify('10','70','210/210');
 const commands=await t.menuList('刷新选项');assert.deepEqual(commands.map(c=>c.slice(0,2)),[['刷新数据',false],['全部刷新',false]]);
 await shot('xlsx-pivot-refresh');await click(menu('刷新数据'));await roundtrip('210/210','270/270',totals);
 await show();await click(tool('更改数据源'));await wait(submit);
 const source=async()=>evaluate(ui(field('源区域'))+'.value');
 assert.equal(await source(),"'Source data'!$A$1:$E$7");
 await t.set('源区域','A1:D6');await click(submit);
 await t.until(()=>evaluate('document.querySelector("#notice")?.textContent.includes("全部字段")'),'require full header');
 assert.equal((await report()).cacheId,1);assert.equal(await totals(),'270/270');
 await shot('xlsx-pivot-refresh-partial-source');
 await t.set('源区域','A1:E6');await t.esc();await t.gone(submit);assert.equal((await report()).cacheId,1);
 assert.equal(await evaluate(ui(t.field)+'.value'),'B5');
 await show();await t.frame();await click(tool('更改数据源'));await wait(submit);await t.frame();await click('.form-popover '+t.button('从工作表选择'));await wait('.sheet-setup-picker');
 await click(tab('Source data'));await wait(cell('E6'));
 const first=await ctx.mousePoint(cell('A1')),last=await ctx.mousePoint(cell('E6'));
 for(const type of ['mousePressed','mouseMoved','mouseReleased'])await ctx.call('Input.dispatchMouseEvent',{
   type,...(type==='mousePressed'?first:last),button:'left',buttons:type==='mouseReleased'?0:1,clickCount:1,
 });
 await t.frame();await shot('xlsx-pivot-refresh-source');await click('.sheet-setup-picker '+t.button('确定'));
 await wait(submit);assert.equal(await source(),"'Source data'!A1:E6");await t.save();await roundtrip('270/270','210/270',totals);
 assert.equal((await report()).cacheId,2);await modify('70','80','210/270');
 await t.choose('刷新选项','全部刷新');await roundtrip('210/270','220/280',totals);
 await shot('xlsx-pivot-refresh-all');await t.prove('U-M08',{commands,source:(await report()).source,totals:await totals()});
 await t.finish(async()=>{assert.equal(await totals(),'220/280');assert.equal((await report()).source.reference,'A1:E6');
   assert.equal(await value('D2',origin),'80');return {source:(await report()).source,totals:await totals()}});
}
export async function checkPivotActions(ctx){
 const t=await reportTools(ctx,'pivot-actions');
 const {show,wait,click,tool,menu,report,roundtrip,shot,value,book,evaluate,ui}=t;
 await show();
 const rows=async disabled=>{
   const list=await t.menuList('选择');assert.deepEqual(list.map(r=>r[1]),[disabled,disabled,disabled,false,false]);return list;
 };
 const labels=async()=>evaluate(ui(t.field)+'.getAttribute("aria-description")');
 const initial=await rows(true);await shot('xlsx-pivot-selection-cell');await click(menu('整个数据透视表'));
 assert.equal(await labels(),'A3:B6');
 await rows(false);await click(menu('仅值'));assert.equal(await labels(),'B4:B6');
 await rows(false);await click(menu('仅标签'));const ranges=await labels();
 assert.deepEqual(ranges.split(',').sort(),['A3:B3','A4:A6']);await shot('xlsx-pivot-select-labels');
 await rows(false);await click(menu('标签和值'));assert.equal(await labels(),'A3:B6');
 await rows(false);await click(menu('启用选定内容'));await rows(true);await click(menu('启用选定内容'));
 const move=async()=>{await show();await click(tool('移动透视表'));await wait(submit)};
 const location=async()=>{
   const sheets=await book(),owner=sheets.find(s=>s.pivotReports.some(p=>p.name==='PortTotals'));
   return owner?owner.name+'!'+owner.pivotReports.find(p=>p.name==='PortTotals').reference:'none';
 };
 await move();assert.equal(await evaluate(ui(field('目标首格'))+'.value'),"'Port summary'!$A$3");
 await t.set('目标首格',"'Shift summary'!B4");await click(submit);
 await t.until(()=>evaluate('document.querySelector("#notice")?.textContent.includes("重叠")'),'refuse report collision');
 assert.equal((await t.status()).cursor,0);await t.esc();await t.gone(submit);
 const original='Port summary!A3:B6';
 await move();await t.set('目标首格',"'Shift summary'!F5");await t.save();
 await roundtrip(original,'Shift summary!F5:G8',location);assert.equal(await value('G8',sibling),'210');
 assert.equal(await value('B6'),'');await click(tab('Shift summary'));await t.select('G8');await shot('xlsx-pivot-move-sheet');
 await t.history('撤销');await t.until(async()=>await location()===original,'undo intersheet move');await t.painted();
 await click(tab('Port summary'));await show();await click(tool('删除透视表'));await wait(submit);await t.save();
 await roundtrip(original,'none',location);assert.equal(await value('B6'),'');assert.equal(await value('B6',sibling),'210');
 await t.history('撤销');await t.until(async()=>await location()===original,'undo deletion');await t.painted();
 await move();await t.set('放置位置','new');await shot('xlsx-pivot-move-new');await t.save();
 await roundtrip(original,'Sheet1!A3:B6',location);
 const verify=async()=>{
   const all=await book();assert.equal(all.length,4);
   const target=all.find(s=>s.name==='Sheet1');assert.equal(await value('B6',target.id),'210');
   assert.equal(await value('B6'),'');assert.equal(await value('B6',sibling),'210');assert.equal(target.pivotReports[0].cacheId,1);
   assert.equal(await location(),'Sheet1!A3:B6');return {cacheId:1,owner:await location(),sibling:await value('B6',sibling)};
 };
 await click(tab('Sheet1'));await t.select('B5');await wait(analysis);await shot('xlsx-pivot-new-report');
 await t.prove('U-M10',{initial,ranges,...await verify()});await t.finish(verify);
}
