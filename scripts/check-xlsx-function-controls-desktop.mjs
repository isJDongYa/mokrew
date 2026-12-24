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
export {homeFixtures};
const tab='.document-ribbon [data-office-tab=formulas]';
const wizard='dialog.sheet-function-wizard[open]',input=wizard+' .sheet-function-search';
const category=wizard+' .sheet-function-category',list=wizard+' .sheet-function-matches';
const arg=wizard+' .sheet-function-row:first-child input';
const names=(t,selector)=>t.evaluate('Array.from(document.querySelectorAll('+JSON.stringify(selector)+'),node=>node.ariaLabel)');
const menuLabels=t=>names(t,'[role=menu] button');
async function prepare(ctx,record,ref='H4'){
 const t=await homeTools(ctx,record);
 await t.select(ref);await t.click(tab);
 const close=async()=>{await t.esc();await t.gone(wizard)};
 const args=async name=>{
   await t.wait(wizard);
   await t.until(()=>t.evaluate(t.ui(wizard)+'.ariaLabel.endsWith('+JSON.stringify(name)+')'),name+' arguments');
 };
 const matches=()=>t.evaluate('Array.from('+t.ui(list)+'.options,n=>n.value)');
 const result=async(text)=>{
    await t.until(async()=>await t.shown(wizard+' output[data-state="ready"]')&&(await t.text(wizard+' output[data-state=ready]')).endsWith(text),'wizard preview '+text);
 };
 return {...t,close,args,matches,result};
}
export async function checkFunctionCatalog(ctx){
 const t=await prepare(ctx,'function-catalog');
 const {click,tool,button,ui,evaluate,shot,prove,wait,roundtrip}=t;
 const open=async trigger=>{
   await click(trigger);await wait(input);
   assert.equal(await evaluate('document.activeElement==='+ui(input)),true);
   const layout=await evaluate('(()=>{const rect='+ui(wizard)+'.getBoundingClientRect();return [rect.width,rect.height,'+
     [input,category,list,wizard+' .sheet-function-help'].map(s=>ui(s)+'.getBoundingClientRect().top').join(',')+']})()');
   assert.ok(Math.abs(layout[0]-552)<2&&Math.abs(layout[1]-630)<2&&layout.slice(2).every((x,i,v)=>!i||x>v[i-1]),JSON.stringify(layout));
   assert.deepEqual(await names(t,wizard+' [role=tab]'),['全部函数','常用公式']);
   assert.equal(await t.value(category),'common');
   return layout;
 };
 const initial=await open(tool('插入函数'));
 const first=await t.matches();assert.equal(first[0],'SUM');
 assert.match(await t.text(wizard+' .sheet-function-help'),/SUM\(.*求和/u);
 await shot('xlsx-function-default');
 await click(wizard+' '+button('常用公式'));await wait(wizard+' .sheet-template-choices');
 await click(wizard+' '+button('全部函数'));await wait(input);
 await t.close();await prove('U-F01',{initial,first});
 const fx=await open('.worksheet-formula .sheet-fx');assert.deepEqual(fx,initial);
 await prove('U-F02',{fx,focus:'查找函数'});
 await t.type('SUM');
 const sum=await t.matches();assert.deepEqual(sum.slice(0,4),['SUM','DSUM','IMSUM','SERIESSUM']);await shot('xlsx-function-sum');
 await t.type('NOTEXISTZZ');assert.deepEqual(await t.matches(),['NOT']);await shot('xlsx-function-prefix');
 await prove('U-F03',{sum,suggested:['NOT']});
 await t.type('ISREF');assert.equal(await t.value(list),'ISREF');
 assert.match(await t.text(wizard+' .sheet-function-help'),/^ISREF\(value\).*引用/u);
 await shot('xlsx-function-isref');await click(wizard+' '+button('确定'));
 await t.args('ISREF');await wait(arg);await click(arg);await t.type('C5');await t.result('TRUE');
 await shot('xlsx-arguments-isref');await click(wizard+' '+button('确定'));
 const formula=async()=>(await t.read()).H4?.formula??'';
 await roundtrip('','ISREF(C5)',formula);
 await t.select('H5');await open(tool('插入函数'));
 assert.equal((await t.matches())[0],'ISREF');assert.equal(await t.value(list),'ISREF');await t.close();
 await prove('U-F04',{formula:await formula(),signature:'ISREF(value)',first:'ISREF'});
 await click(tool('常用'));await wait(t.menu('ISREF'));
 const recent=await menuLabels(t);
 assert.equal(recent[0],'ISREF');assert.equal(recent.at(-1),'插入函数…');await shot('xlsx-recent');
 await click(t.menu('ISREF'));await t.args('ISREF');await t.close();
 await prove('U-F05',{recent});
 await t.select('C22');await click(tool('自动求和'));
 await t.until(async()=>await t.value(t.bar)==='=SUM(C4:C21)','sum on C22');
 assert.equal(await t.value(t.field),'ISREF');await shot('xlsx-sum-draft');await t.esc();
 assert.equal(await t.value(t.bar),'');await prove('U-F09',{draft:'=SUM(C4:C21)',name:'ISREF',cancelled:true});
 await click(tool('常用函数'));
 const choices=await menuLabels(t);
 assert.deepEqual(choices,['求和','平均值','计数','最大值','最小值','其他函数…']);
 await shot('xlsx-sum-options');await click(t.menu('其他函数…'));await wait(input);await t.close();
 await prove('U-F10',{choices});
 await t.finish(async()=>{
    const {H4}=await t.read();assert.equal(H4.formula,'ISREF(C5)');assert.equal(H4.value,'TRUE');
    return {formula:H4.formula,result:H4.value};
 });
}
export async function checkFunctionGroups(ctx){
 const t=await prepare(ctx,'function-groups');
 const {click,tool,shot,prove,wait,roundtrip,menu}=t;
 const start=await t.status();
 const detail=[];
 for(const [group,fn] of [['财务','PMT'],['逻辑','IF'],['文本','LEFT'],['时间','YEAR'],['查找与引用','VLOOKUP'],['数学和三角','SUM']]){
   await click(tool(group));await wait(menu(fn));
   const choices=await menuLabels(t);
   assert.ok(choices.includes(fn));assert.equal(await t.shown(input),false);
   const scrolled=await t.evaluate('(()=>{const m=document.querySelector("[role=menu]");return m.scrollHeight>m.clientHeight})()');
   await shot('xlsx-function-group-'+fn);
   if(detail.length<3){await click(menu(fn));await t.args(fn)}
   else{
    await t.evaluate(t.ui(menu(choices[0]))+'.focus()');
    await t.key('End','End',35);
    assert.equal(await t.evaluate('document.activeElement.ariaLabel'),choices.at(-1));
    await t.enter();await t.args(choices.at(-1));
   }
   await t.close();
   detail.push({group,first:choices[0],last:choices.at(-1),examples:fn,count:choices.length,scrolled});
 }
 assert.ok(detail.slice(3).some(c=>c.scrolled));
 assert.equal((await t.status()).revision,start.revision);
 await prove('U-F06',{entries:detail.slice(0,3)});await prove('U-F07',{entries:detail.slice(3),cancelled:true});
 for(const [group,fn] of [['统计','MEDIAN'],['工程','DEC2HEX'],['信息','ISREF']]){
   await click(tool('其他函数'));await wait(menu(group));assert.deepEqual(await menuLabels(t),['统计','工程','信息']);
   await click(menu(group));await wait(menu(fn));await shot('xlsx-function-other-'+fn);
   await click(menu(fn));await t.args(fn);await t.close();
 }
 await prove('U-F08',{statistics:'MEDIAN',engineering:'DEC2HEX',information:'ISREF'});
 await click(tool('数学和三角'));await click(menu('SUM'));await wait(arg);await click(arg);await t.type('C4:C5');
 await t.result('34.6');await click(wizard+' '+t.button('确定'));await roundtrip('','SUM(C4:C5)',async()=>(await t.read()).H4?.formula??'');
 await t.finish(async()=>{const {H4}=await t.read();assert.equal(H4.formula,'SUM(C4:C5)');assert.equal(Number(H4.value),34.6);return {formula:H4.formula,result:H4.value}});
}
export async function checkFunctionNames(ctx) {
 const t=await prepare(ctx,'function-names','C5');
 const {tool,evaluate,ui,click,wait,prove,shot,esc,roundtrip,select,menu}=t;
 const manager='.sheet-name-manager[role=dialog]';
 const row=manager+' .sheet-names-overview [data-name="ReviewRecords"]';
 const read=()=>evaluate('Array.from('+ui(row)+'.cells,c=>c.textContent)');
 await click(tool('名称管理器'));await wait(row);
 const columns=await evaluate('Array.from(document.querySelectorAll(".sheet-names-overview th"),n=>n.textContent)');
 assert.deepEqual(columns,['名称','数值','引用位置','范围','备注']);
 await t.until(async()=>/RV-1/u.test((await read())[1]),'Table names reference the data without the header');
 const table=await read();
 assert.deepEqual([table[0],...table.slice(2)],['ReviewRecords','=Review!$A$4:$F$21','工作簿','']);
 await shot('xlsx-names-overview');await prove('U-F12',{columns,table});
 const remove=manager+' .sheet-table-name [aria-label="删除名称 · ReviewRecords"]';
 assert.equal(await evaluate(ui(remove)+'.disabled'),true);
 await ctx.valueOf(manager+' [aria-label=筛选名称]','table');assert.deepEqual(await read(),table);
 await shot('xlsx-names-table');await esc();await t.gone(manager);await prove('U-F13',{table,disabled:true});
 const labels='.sheet-names-from-labels';
 await click(tool('根据所选内容创建名称'));await wait(labels);
 const edges=await evaluate('Array.from(document.querySelectorAll(".sheet-label-sides input"),n=>[n.ariaLabel,n.checked])');
 assert.deepEqual(edges,[['首行',false],['最左列',false],['末行',false],['最右列',false]]);
 await shot('xlsx-names-sides');await esc();
 await select('C3:C6');await click(tool('根据所选内容创建名称'));await wait(labels);
 assert.equal(await t.text(labels+' code'),"'Review'!C3:C6");
 await click(labels+' button[type=submit]');await t.frame();await t.frame();
 const named=async()=>((await t.preview('workbench')).workbook.definedNameEntries??[]).some(n=>n.name==='Reading');
 await roundtrip(false,true,named);
 await prove('U-F14',{edges,chosen:'C3:C6',name:'Reading'});
 await select('H4');assert.equal(await evaluate(ui(tool('使用名称'))+'.disabled'),true);
 await click(t.bar);await t.type('=SUM(');
 await wait(tool('使用名称')+':not(:disabled)');await click(tool('使用名称'));
 await wait(menu('Reading · 工作簿'));await shot('xlsx-names-available');await click(menu('Reading · 工作簿'));
 assert.equal(await t.value(t.bar),'=SUM(Reading');await t.call('Input.insertText',{text:')'});await t.enter();
 await roundtrip('','SUM(Reading)',async()=>(await t.read()).H4?.formula??'');
 assert.equal(Number((await t.read()).H4.value),52.8);
 assert.equal(await evaluate(ui(tool('使用名称'))+'.disabled'),true);
 await prove('U-F15',{formula:'SUM(Reading)',result:52.8});
 await t.finish(async(native,ast)=>{
   const definition=ast.workbook.definedNames.find(n=>n.name==='Reading');
   assert.equal(definition.formula,"'Review'!$C$4:$C$6");
   const {H4}=await t.read();assert.equal(H4.formula,'SUM(Reading)');assert.equal(Number(H4.value),52.8);
   return {definition,formula:H4.formula,result:H4.value};
 });
}
export async function checkFunctionCalculation(ctx) {
 const t=await prepare(ctx,'function-calculation');
 const {tool,evaluate,ui,click,wait,prove,shot,roundtrip,select}=t;
 const mode='.document-ribbon select[aria-label=计算方式]';
 const currentMode=async()=>(await t.preview('workbench')).workbook.calculation?.mode??'auto';
 await wait(mode);
 const modes=await evaluate('Array.from('+ui(mode)+'.options,n=>[n.value,n.textContent])');
 assert.deepEqual(modes.map(row=>row[0]),['auto','manual','autoNoTable']);assert.equal(await currentMode(),'auto');
 await ctx.pressEnter(t.bar,'=C5+1');await roundtrip('','C5+1',async()=>(await t.read()).H4?.formula??'');
 for(const next of ['autoNoTable','manual']){
   const previous=await currentMode();await ctx.valueOf(mode,next);await roundtrip(previous,next,currentMode);
 }
 await prove('U-F22',{modes,selected:await currentMode()});
 await click(tab);await shot('xlsx-recalculate');
 const centers=await evaluate('['+[mode,tool('计算工作簿'),tool('计算工作表')].map(css=>ui(css)+'.getBoundingClientRect()').join(',')+'].map(r=>[r.x+r.width/2,r.y+r.height/2])');
 assert.ok(centers[1][0]>centers[0][0]&&Math.abs(centers[1][0]-centers[2][0])<2&&centers[1][1]<centers[2][1],JSON.stringify(centers));
 const raw=async()=>Number((await t.read()).H4.value);
 assert.equal(await raw(),18.6);
 await select('C5');await ctx.pressEnter(t.bar,'81');await roundtrip(17.6,81,async()=>Number((await t.read()).C5.value));assert.equal(await raw(),18.6);
 await click(tool('计算工作表'));await roundtrip(18.6,82,raw);
 await select('C5');await ctx.pressEnter(t.bar,'17.6');await roundtrip(81,17.6,async()=>Number((await t.read()).C5.value));assert.equal(await raw(),82);
 await click(tool('计算工作簿'));await roundtrip(82,18.6,raw);
 await ctx.valueOf(mode,'auto');await roundtrip('manual','auto',currentMode);
 await prove('U-F23',{centers,sequence:[18.6,82,18.6]});
 await t.finish(async()=>{assert.equal(await raw(),18.6);assert.equal(await currentMode(),'auto');return {mode:await currentMode(),formula:(await t.read()).H4.formula,result:await raw()}});
}
async function put(ctx,t,ref,formula){
 await t.select(ref);await ctx.pressEnter(t.bar,'='+formula);
 await t.roundtrip('',formula,async()=>(await t.read())[ref]?.formula??'');
 await t.select(ref);
}
export async function checkFunctionAudit(ctx){
 const t=await prepare(ctx,'function-audit');
 const {tool,evaluate,ui,click,wait,prove,shot,roundtrip,select,menu}=t;
 const cell=ref=>t.grid+' td[data-cell="'+ref+'"]';
 const arrow=kind=>t.grid+' .worksheet-trace-arrow[data-direction="'+kind+'"]';
 await put(ctx,t,'H4','C5+1');
 await click(tool('追踪引用单元格'));await wait(arrow('precedents'));await wait(cell('C5')+'[data-formula-trace~=precedents]');
 const length=await evaluate('parseFloat('+ui(arrow('precedents'))+'.style.width)');
 assert.ok(length>20);
 await shot('xlsx-formula-precedents');await prove('U-F16',{formula:'C5+1',source:'H4',target:'C5',length});
 await click(tool('追踪从属单元格'));
 const missing=menu('未发现引用活动单元格的公式');
 await wait(missing);await shot('xlsx-formula-no-dependents');await t.esc();
 await select('C5');await click(tool('追踪从属单元格'));await wait(arrow('dependents'));
 await wait(cell('H4')+'[data-formula-trace~=dependents]');
 await shot('xlsx-formula-dependents');await prove('U-F17',{empty:'H4',source:'C5',target:'H4'});
 const remove=async option=>{await click(tool('清除箭头'));await wait(menu(option));
   const order=await menuLabels(t);
   assert.deepEqual(order,['移去所有箭头','移去引用箭头','移去从属箭头']);await shot('xlsx-formula-remove-'+order.indexOf(option));await click(menu(option));return order};
 await remove('移去从属箭头');await t.gone(arrow('dependents'));
 await select('H4');await click(tool('追踪引用单元格'));await wait(arrow('precedents'));
 await remove('移去引用箭头');await t.gone(arrow('precedents'));
 await click(tool('追踪引用单元格'));await wait(arrow('precedents'));
 const order=await remove('移去所有箭头');await t.gone(arrow('precedents'));await prove('U-F18',{order});
 const width=()=>evaluate(ui(cell('H4'))+'.getBoundingClientRect().width');
 const initial=await width();
 const shown=async()=>(await t.preview('workbench')).workbook.sheets[0].view.showFormulas===true;
 await click(tool('显示公式'));await roundtrip(false,true,shown);
 const doubled=await width();assert.ok(Math.abs(doubled-initial*2)<2,JSON.stringify({initial,doubled}));
 assert.match(await t.text(cell('H4')),/=C5\+1/u);assert.equal(await t.value(t.bar),'=C5+1');await shot('xlsx-formulas-expanded');
 await click(tool('显示公式'));await roundtrip(true,false,shown);assert.equal(await width(),initial);
 assert.match(await t.text(cell('H4')),/18.6/u);await prove('U-F19',{initial,doubled,restored:await width()});
 const dialog='.sheet-formula-steps',action=caption=>dialog+' '+t.button(caption);
 await click(tool('公式求值'));await wait(dialog+' u');
 assert.equal(await t.text(dialog+' u'),'C5');assert.equal(await t.text(dialog+' .sheet-formula-step-result'),'17.6');
 await shot('xlsx-formula-step');await click(action('求值'));await click(action('求值'));
 assert.equal(await t.text(dialog+' .sheet-formula-step-result'),'18.6');
 await click(action('步入'));assert.equal(await t.text(dialog+' u'),'C5');
 await click(action('步出'));assert.equal(await t.text(dialog+' .sheet-formula-step-result'),'18.6');
 await shot('xlsx-formula-step-out');await click(action('关闭'));await prove('U-F20',{source:'C5',intermediate:17.6,result:18.6});
 await t.finish(async()=>{const {H4}=await t.read();assert.equal(H4.formula,'C5+1');assert.equal(Number(H4.value),18.6);return {formula:H4.formula,result:H4.value,showFormulas:await shown()}});
}
export async function checkFunctionErrors(ctx){
 const t=await prepare(ctx,'function-errors');
 const {tool,evaluate,ui,click,wait,prove,shot,menu}=t;
 const error=async()=>{await click(tool('错误检查选项'));await wait(menu('循环引用'))};
 await error();assert.deepEqual(await menuLabels(t),['错误检查','循环引用']);assert.equal(await evaluate(ui(menu('循环引用'))+'.disabled'),true);
 await shot('xlsx-formula-error-default');await t.esc();
 await put(ctx,t,'H4','1/0');
 await put(ctx,t,'H5','H5+1');
 await t.select('C5');await error();await click(menu('循环引用'));await wait(menu('Review!H5'));
 await shot('xlsx-formula-cycle');await click(menu('Review!H5'));
 await t.until(async()=>await t.value(t.field)==='H5','Navigate to cycle');
 await t.select('C5');const original=await t.status();
 await error();await click(menu('错误检查'));await wait('[role=menu] button');
 const errors=await menuLabels(t);
 const zero=errors.find(s=>s.includes('H4')&&s.includes('#DIV/0!'));
 assert.ok(zero);assert.ok(errors.some(s=>s.includes('H5')));
 await shot('xlsx-formula-errors');await t.esc();assert.equal(await t.value(t.field),'C5');
 await error();await click(menu('错误检查'));await click(menu(zero));await t.until(async()=>await t.value(t.field)==='H4','Navigate to ordinary error');
 await t.select('C5');assert.equal((await t.status()).revision,original.revision);
 await prove('U-F21',{errors,original:'C5',ordinary:'H4',cycle:'H5'});
 await t.finish(async()=>{
   const {H4,H5}=await t.read();
   assert.equal(H4.formula,'1/0');assert.equal(H5.formula,'H5+1');
   return {formula:H4.formula,cycle:H5.formula};
 });
}
