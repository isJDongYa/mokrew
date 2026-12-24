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
export const sparkFixtures=['xlsx-131-excel-authored-sparklines.xlsx'];
const tab='.document-ribbon [data-office-tab=sparkline]';
const form='.form-popover',ok=form+' button[type=submit]';
const field=caption=>form+' [aria-label='+JSON.stringify(caption)+']';
const spark=ref=>'.worksheet-grid:not([hidden]) td[data-cell="'+ref+'"] canvas.worksheet-sparkline';
async function tools(ctx,record){
 const t=await homeTools(ctx,record,sparkFixtures[0]);
 const {select,click,wait,tool,evaluate,ui,menu}=t;
 const lines=async()=>(await t.preview('workbench')).workbook.sheets[0].sparklines;
 const line=async(ref='A2')=>(await lines()).find(s=>s.targetCell===ref);
 const group=async(ref='A2')=>(await line(ref))?.group;
 const visit=async(ref='A2')=>{
   await select(ref);await click(tab);await wait(tool('折线'));
 };
 const open=async (button,...labels)=>{
   await click(tool(button));
   for(const label of labels)await click(menu(label));
 };
 const set=async (caption,value)=>{
   await wait(field(caption));await ctx.valueOf(field(caption),value);
 };
 const submit=async()=>{await click(ok);await t.gone(ok)};
 const pixels=async ref=>{
   await wait(spark(ref));
   return evaluate(`(()=>{
     const c=${ui(spark(ref))},p=c.getContext('2d').getImageData(0,0,c.width,c.height).data;
     const colors={};let ink=0,hash=0;
     for(let i=0;i<p.length;i+=4){
       if(!p[i+3])continue;
       const rgb=(p[i]*65536+p[i+1]*256+p[i+2]).toString(16).toUpperCase().padStart(6,'0');
       if(p[i+3]===255)colors[rgb]=(colors[rgb]??0)+1;
       hash=(hash*31+(i+1)*p[i]+p[i+1]*257+p[i+2]*65537)>>>0;ink++;
     }
     return {type:c.dataset.sparklineType,ink,hash,colors:Object.fromEntries(Object.entries(colors).sort((a,b)=>b[1]-a[1]).slice(0,10))};
   })()`);
 };
 await visit();
 return {...t,lines,line,group,visit,open,set,submit,pixels};
}
export async function checkSparkData(ctx){
 const t=await tools(ctx,'spark-data');
 const {click,tool,open,set,submit,group,pixels,line,prove,shot,roundtrip,wait,ui,evaluate}=t;
 const controls=['编辑数据','折线','柱形','盈亏','高点','低点','首点','尾点','负点','标记','迷你图颜色','标记颜色','坐标轴','组合','取消组合','清除'];
 await shot('xlsx-spark-tools');
 for(const button of controls)await wait(tool(button));
 assert.equal(await evaluate('document.querySelectorAll(".sheet-sparkline-gallery canvas").length'),6);
 assert.equal(await evaluate(ui(tab)+'.ariaLabel'),'迷你图工具');
 await prove('U-M21',{controls,styles:6});
 const original=await pixels('A3'),types=[];
 const current=async()=> (await group()).type;
 for(const [button,from,to] of [['柱形','line','column'],['盈亏','column','stacked'],['折线','stacked','line']]){
   await click(tool(button));await roundtrip(from,to,current);
   await wait(tool(button)+'[aria-pressed=true]');assert.equal((await line()).dataFormula,'Sheet1!B1:M1');
   const sample=await pixels('A2');assert.equal(sample.type,to);assert.ok(sample.ink>50);
   if(to!=='line')for(const rgb of ['376092','00B050','7030A0','FF0000','92D050','00B0F0'])
     assert.ok(sample.colors[rgb]>0,JSON.stringify(sample));
   assert.deepEqual(await pixels('A3'),original);
   await shot('xlsx-spark-'+to);types.push(sample);
 }
 await prove('U-M23',{types,original});
 const one=async()=> (await line())?.dataFormula;
 const revision=(await t.status()).revision;
 await click(tool('编辑数据'));await wait(t.menu('切换行列')+':disabled');await click(t.menu('编辑组位置和数据'));await wait(ok);
 const data=field('数据区域'),place=field('位置区域');
 assert.equal(await t.value(data),'B1:M1');assert.equal(await t.value(place),'$A$2');
 await shot('xlsx-spark-group-data');await set('数据区域','C1:F1');await t.esc();await t.gone(ok);
 assert.equal((await t.status()).revision,revision);assert.equal(await one(),'Sheet1!B1:M1');
 await open('编辑数据','编辑组位置和数据');await click(form+' button[aria-label="选择数据区域"]');await wait('.sheet-setup-picker');
 const point=ref=>ctx.mousePoint(t.grid+' td[data-cell="'+ref+'"]');
 const start=await point('B1'),end=await point('L1');
 for(const type of ['mousePressed','mouseMoved','mouseReleased'])await ctx.call('Input.dispatchMouseEvent',{
   type,...(type==='mousePressed'?start:end),button:'left',buttons:type==='mouseReleased'?0:1,clickCount:1,
 });
 await t.frame();assert.equal(await t.value('.sheet-setup-picker input'),'B1:L1');await shot('xlsx-spark-picked');
 await click('.sheet-setup-picker button[aria-label="确定"]');assert.equal(await t.value(data),'B1:L1');await submit();
 await roundtrip('Sheet1!B1:M1','B1:L1',one);assert.equal(await t.value(t.field),'A2');
 if(!await t.shown(tool('编辑数据')))await click(tab);
 await open('编辑数据','编辑单个迷你图的数据');await wait(ok);assert.equal(await t.shown(place),false);
 await shot('xlsx-spark-single-data');await set('数据区域','C1:M1');await submit();await roundtrip('B1:L1','C1:M1',one);
 const policy=async()=>{const g=await group();return g.displayEmptyCellsAs+'/'+g.displayHidden};
 await open('编辑数据','隐藏和空单元格');await wait(ok);
 const modes=await evaluate('[...'+ui(field('空单元格显示为'))+'.options].map(o=>o.value)');
 assert.deepEqual(modes,['gap','zero','span']);await set('空单元格显示为','span');await set('隐藏行列中的数据','show');
 await shot('xlsx-spark-gap');await submit();await roundtrip('gap/false','span/true',policy);
 await prove('U-M24',{group:'B1:M1 → B1:L1',single:await one(),modes,policy:await policy()});
 await t.finish(async()=>{
   assert.equal(await one(),'C1:M1');assert.equal(await policy(),'span/true');assert.equal((await line('A3')).dataFormula,'Sheet1!B1:M1');
   assert.equal(await current(),'line');assert.deepEqual(await pixels('A3'),original);return {formula:await one(),policy:await policy(),image:await pixels('A2')};
 });
}
export async function checkSparkGroups(ctx){
 const t=await tools(ctx,'spark-groups');
 const {group,tool,click,wait,open,submit,visit,shot,roundtrip,prove}=t;
 const axis=async()=>{const g=await group();return [g.minAxisType,g.maxAxisType,g.displayXAxis,g.rightToLeft,g.dateAxis,g.manualMin,g.manualMax].join(':')};
 const axisChange=async(label,expected,value)=>{
   const before=await axis();
   await open('坐标轴',label);
   if(value){await wait(ok);await ctx.valueOf(form+' input',value);await submit()}
   await roundtrip(before,expected,axis);
 };
 assert.equal(await axis(),'individual:individual:true:false:false::');
 await click(tool('坐标轴'));await shot('xlsx-spark-axis');await t.esc();
 await axisChange('显示坐标轴','individual:individual:false:false:false::');
 await axisChange('从右到左绘制','individual:individual:false:true:false::');
 const measure=()=>t.evaluate(`(()=>{const c=${t.ui(spark('A2'))},p=c.getContext('2d').getImageData(0,0,c.width,c.height).data;
   let hi=c.height,lo=0;
   for(let i=0;i<p.length;i+=4){if(!p[i+3])continue;const y=Math.floor(i/(4*c.width));if(p[i]===146&&p[i+1]===208)hi=Math.min(hi,y);if(p[i]===0&&p[i+1]===176&&p[i+2]===240)lo=Math.max(lo,y)}
   return {hi,lo};
 })()`);
 const bounds=await measure();
 await axisChange('最小值 · 所有迷你图统一','group:individual:false:true:false::');
 await axisChange('最大值 · 自定义','group:custom:false:true:false::19','19');
 await axisChange('最小值 · 自定义','custom:custom:false:true:false:-8:19','-8');
 const manual=await measure();assert.ok(manual.hi>bounds.hi&&manual.lo<bounds.lo,JSON.stringify({bounds,manual}));
 await shot('xlsx-spark-custom-axis');
 await axisChange('日期坐标轴类型','custom:custom:false:true:true:-8:19','B1:M1');
 assert.equal((await group()).dateAxisFormula,'B1:M1');
 await axisChange('常规坐标轴类型','custom:custom:false:true:false:-8:19');

 const disabled=caption=>t.evaluate(t.ui(tool(caption))+'.disabled');
 const composition=async()=>{
   const a=await group(),b=await group('A3');
   return [a?.type??'empty',b?.type??'empty',a&&b&&a.id===b.id?'joined':'separate'].join('/');
 };
 assert.ok(await disabled('组合'));assert.ok(await disabled('取消组合'));
 const join=async from=>{
   await visit('A2:A3');await wait(tool('组合')+':not(:disabled)');await click(tool('组合'));
   await roundtrip(from,'line/line/joined',composition);
 };
 await join('line/column/separate');
 await wait(tool('取消组合')+':not(:disabled)');await shot('xlsx-spark-joined');
 await click(tool('坐标轴'));await wait(t.menu('最小值 · 所有迷你图统一')+':not(:disabled)');await wait(t.menu('最大值 · 自定义')+':not(:disabled)');
 await t.esc();await prove('U-M27',{axis:await axis(),bounds,manual});
 await click(tool('取消组合'));await roundtrip('line/line/joined','line/line/separate',composition);
 await join('line/line/separate');
 await visit('A2');await open('清除','清除所选迷你图组');await roundtrip('line/line/joined','empty/empty/separate',composition);
 await t.history('撤销');await t.until(async()=>await composition()==='line/line/joined','restore the two members');await t.painted();
 await visit('A2');await open('清除','清除所选迷你图');await roundtrip('line/line/joined','empty/line/separate',composition);
 await shot('xlsx-spark-delete-one');
 await prove('U-M28',{before:'line/column/separate',after:await composition()});
 await t.finish(async()=>{
   assert.equal(await composition(),'empty/line/separate');const g=await group('A3');
   assert.deepEqual([g.manualMin,g.manualMax,g.displayXAxis,g.rightToLeft],[-8,19,false,true]);
   await wait(spark('A3'));assert.equal(await t.shown(spark('A2')),false);
   return {group:g,composition:await composition()};
 });
}
export async function checkSparkStyle(ctx){
 const t=await tools(ctx,'spark-style');
 const {group,click,tool,roundtrip,open,wait,shot,prove,pixels}=t;
 const points=['高点','低点','负点','首点','尾点','标记'];
 const fields=['high','low','negative','first','last','markers'];
 const state=async()=>{const g=await group();return fields.map(key=>Number(g[key])).join('')};
 const changes=[],colors=['92D050','00B0F0','00B050','7030A0','FF0000','000000'];const original=await pixels('A2');
 assert.equal(await state(),'111111');
 for(const [i,point] of points.entries()){
   const key=tool(point);
   await wait(key+'[aria-pressed=true]');await click(key);
   const off=points.map((_,j)=>j===i?'0':'1').join('');
   await roundtrip('111111',off,state);await wait(key+'[aria-pressed=false]');await shot('xlsx-spark-flag-'+fields[i]);
   const after=await pixels('A2');const role=colors[i];assert.ok(original.colors[role]>0,JSON.stringify(original));
   assert.ok((after.colors[role]??0)<original.colors[role],JSON.stringify({point,after,original}));
   if(point==='低点')assert.ok(after.colors['00B050']>original.colors['00B050']);
   await click(key);await t.until(async()=>await state()==='111111','restore '+point);await t.painted();
   assert.deepEqual(await pixels('A2'),original);changes.push({off,role,before:original.colors[role],after:after.colors[role]??0});
 }
 await prove('U-M25',{changes,after:await state()});
 const color=async key=>(await group()).colors[key]?.rgb;
 const series=()=>color('series');const image=await pixels('A2');
 await click(tool('迷你图样式 2'));await roundtrip('FF376092','FFC45220',series);
 assert.notEqual((await pixels('A2')).hash,image.hash);
 await open('迷你图颜色','#7030A0');await roundtrip('FFC45220','FF7030A0',series);
 await open('迷你图颜色','粗细','2.25 磅');await roundtrip(1,2.25,async()=> (await group()).lineWeight);
 const edits=[];
 for(const [i,field] of fields.entries()){
   const before=await color(field),rgb=['376092','548235','7030A0','C00000','000000','1486BB'][i];
   await open('标记颜色',points[i],'#'+rgb);
   await t.until(async()=>await color(field)==='FF'+rgb,'paint '+field);await t.painted();
   edits.push({field,before,rgb});
 }
 const changed=await group();await shot('xlsx-spark-colors');
 await t.history('撤销');await t.until(async()=>await color('markers')===edits[5].before,'undo markers');
 await t.history('重做');await t.until(async()=>await color('markers')==='FF1486BB','redo markers');await t.painted();
 await click(tool('柱形'));await roundtrip('line','column',async()=>(await group()).type);
 await click(tool('折线'));await roundtrip('column','line',async()=>(await group()).type);
 await prove('U-M26',{changes:edits,group:changed,ink:(await pixels('A2')).ink});
 await t.finish(async()=>{
   const result=await group();assert.equal(result.lineWeight,2.25);assert.equal(await series(),'FF7030A0');
   assert.equal(await state(),'111111');for(const {field,rgb} of edits)assert.equal(await color(field),'FF'+rgb);
   return {colors:result.colors,lineWeight:result.lineWeight,ink:(await pixels('A2')).ink};
 });
}
