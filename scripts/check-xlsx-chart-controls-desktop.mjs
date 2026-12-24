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
export const chartFixtures=['xlsx-07-native-charts.xlsx'];
const node='.worksheet-grid:not([hidden]) .worksheet-drawing[data-drawing-name="Chart"]';
const canvas=node+' canvas.office-chart';
const tab=key=>'.document-ribbon [role=tab][data-office-tab="'+key+'"]';
const design=tab('chartDesign'),format=tab('drawing'),textTools=tab('chartText');
const source='.sheet-chart-options',panel='.form-popover',submit=panel+' button[type=submit]';
const field=key=>panel+' [aria-label="'+key+'"]',input=key=>source+' input[placeholder="'+key+'"]';
const current='.sheet-ribbon select[aria-label="当前图表元素"]';
const refs=values=>values.map(s=>s.valueFormula);
async function chartTools(ctx,name,sample=chartFixtures[0]){
 const t=await homeTools(ctx,'chart-'+name,sample);
 const {click,wait,tool,button,hover,menu,frame,evaluate,ui}=t;
 const book=async()=>(await t.preview('workbench')).workbook.sheets;
 const chart=async()=>(await book())[0].drawings[0]?.chart;
 const axis=async key=>(await chart()).axes.find(a=>a.position===key);
 const plot=async()=>(await chart()).plots[0],series=async()=>(await plot()).series[0];
 const at=async(x,y)=>{
   await wait(canvas);
   const p=await evaluate('(()=>{const r='+ui(canvas)+'.getBoundingClientRect(),s=Math.min(r.width/640,r.height/320);return {x:r.x+r.width/2+('+x+'-320)*s,y:r.y+r.height/2+('+y+'-160)*s}})()');
   for(const type of ['mousePressed','mouseReleased'])await ctx.call('Input.dispatchMouseEvent',{type,...p,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1});
   await frame();
 };
 const select=async()=>{
   await wait(canvas);
   if(!await t.shown(node+'.office-active-object'))await at(8,38);
   await wait(design);
   if(!await t.shown(design+'[aria-selected=true]'))await click(design);
   await wait(tool('添加图表元素'));
 };
 const part=async key=>{
   await select();await wait(current);await ctx.valueOf(current,key);await frame();
   const kind=key.split(':')[0];
   if(kind==='chart')await t.gone(node+'[data-chart-part]');
   else await wait(node+'[data-chart-part="'+kind+'"] .worksheet-chart-part:not([hidden])');
 };
 const set=async(key,v)=>{await wait(field(key));await ctx.valueOf(field(key),String(v))};
 const save=async()=>{await click(submit);await t.gone(submit)};
 const popup=async key=>{await select();await click(tool(key));await wait(source)};
 const apply=async()=>{await click(source+' .primary-button');await t.gone(source)};
 const open=async key=>{
   await select();await click(tool('添加图表元素'));await wait(menu(key));await click(menu(key));
   await t.until(()=>evaluate('document.querySelectorAll("[role=menu]").length>1'),'show '+key);
   return evaluate('[...Array.from(document.querySelectorAll("[role=menu]")).at(-1).querySelectorAll("button")].map(b=>b.ariaLabel)');
 };
 const choose=async(key,entry)=>{
   const items=await open(key);assert.ok(items.includes(entry),key+' '+JSON.stringify(items));
   await click(menu(entry)+':not([aria-haspopup])');
 };
 const hash=async()=>{await wait(canvas);return evaluate('(()=>{const c='+ui(canvas)+',pixels=c.getContext("2d").getImageData(0,0,c.width,c.height).data;let r=53;for(let i=0;i<pixels.length;i++)r=(r*31+pixels[i])>>>0;return r})()')};
 await ctx.resize(1980,998);await wait(canvas);await select();
 return {...t,book,chart,axis,plot,series,at,select,part,set,save,popup,apply,open,choose,hash};
}
export const chartLayoutSamples=['xlsx-d2-chart-layout-20261218-101107.xlsx'];
export async function checkChartLayoutSource(ctx){
 const t=await chartTools(ctx,'layout-source',chartLayoutSamples[0]);
 const layout={x:'0x1',y:-1,w:'0b1',h:'\u00a00.25',invalid:['x','w','h']};
 const inspect=async()=>{
   const current=await t.chart();
   assert.deepEqual(current.manualLayout,layout);
   return current.legend.position;
 };
 assert.equal(await inspect(),'bottom');
 const left=await t.hash();
 await t.shot('xlsx-chart-layout-before');
 await t.choose('图例','右侧');
 await t.roundtrip('bottom','right',inspect);
 const right=await t.hash();
 assert.notEqual(left,right);
 await t.shot('xlsx-chart-layout-applied');
 await t.prove('S-00',{layout,left,right});
 await t.finish(async native=>{
   const {manualLayout,legend}=native.drawings[0].chart;
   assert.deepEqual(manualLayout,layout);
   assert.equal(legend.position,'right');
   assert.equal(await inspect(),'right');
   await t.shot('xlsx-chart-layout-reopened');
   return {manualLayout,position:legend.position};
 });
}
export async function checkChartActions(ctx){
 const t=await chartTools(ctx,'actions');
 const {evaluate,ui,wait,click,tool,part,shot,roundtrip,series,chart,axis,hash}=t;
 const names=async()=>evaluate('[...document.querySelectorAll(".document-ribbon [role=tab]")].filter(b=>'+
    '["drawing","chartText","chartDesign"].includes(b.dataset.officeTab)).map(b=>b.ariaLabel)');
 const captions=await names();
 assert.deepEqual(captions,['绘图工具','文本工具','图表工具']);await wait(design+'[aria-selected=true]');
 const controls=await evaluate('[...document.querySelectorAll(".sheet-ribbon button, .sheet-ribbon select")].filter(b=>b.getClientRects().length).map(b=>b.ariaLabel)');
 const required=['添加图表元素','快速布局','图表样式','更改图表类型','切换行列','选择数据','移动图表','当前图表元素','设置所选内容格式','重置所选元素样式'];
 let index=-1;
 for(const c of required){const next=controls.indexOf(c);assert.ok(next>index,c+': '+JSON.stringify(controls));index=next}
 await shot('xlsx-chart-active');
 await t.at(319,20);await wait(node+'[data-chart-part=title]');await wait(design+'[aria-selected=true]');
 await click(textTools);await wait(tool('编辑标题'));await click(tool('编辑标题'));await t.set('标题','Channel totals');await t.save();
 await roundtrip('Readings and alarms','Channel totals',async()=>(await chart()).title);
 await part('series:0');await t.gone(textTools);await wait(design+'[aria-selected=true]');await shot('xlsx-chart-series');
 await t.prove('U-L01',{captions,after:await names(),title:(await chart()).title});
 await t.prove('U-L02',{controls});
 const list=await evaluate('[...'+ui(current)+'.options].map(o=>o.value)');
 assert.deepEqual(list,['chart','plot','title','legend','axis:category','grid:category','axis:value','grid:value','series:0','series:1']);
 await ctx.valueOf('.sheet-ribbon select[aria-label="系列数据点"]','3');await wait(node+'[data-chart-point="3"]');
 for(const id of list){await part(id);assert.equal(await evaluate(ui(current)+'.value'),id)}
 await part('grid:value');await shot('xlsx-chart-grid-select');const original=await hash();await click(tool('设置所选内容格式'));
 await t.set('线条颜色','#0e8421');await t.save();await roundtrip('#CCCCCC','#0E8421',async()=>(await axis('left')).gridColor??'');
 assert.notEqual(await hash(),original);await t.prove('U-L03',{list,point:3,axis:'value',grid:(await axis('left')).gridColor});
 await t.finish(async()=>{assert.equal((await chart()).title,'Channel totals');assert.equal((await axis('left')).gridColor,'#0E8421');
   return {title:(await chart()).title,grid:(await axis('left')).gridColor}});
}
export async function checkChartElements(ctx){
 const t=await chartTools(ctx,'elements');
 const {click,tool,menu,part,shot,roundtrip,axis,series,chart,open,choose,set,save,hash}=t;
 const before=await hash();
 const axes=await open('坐标轴');assert.deepEqual(axes,['主要横坐标轴','主要纵坐标轴','更多选项…']);
 await shot('xlsx-chart-axes');await click(menu('主要纵坐标轴'));
 const hidden=async()=>!!(await axis('left')).hidden;
 await roundtrip(false,true,hidden);assert.notEqual(await hash(),before);
 await choose('坐标轴','更多选项…');await set('主要纵坐标轴','1');await save();await roundtrip(true,false,hidden);
 assert.deepEqual(await open('轴标题'),axes);await click(menu('更多选项…'));
 await set('横轴标题','Months');await set('纵轴标题','Total');await save();
 const titles=async()=>[(await axis('bottom')).title,(await axis('left')).title].join('/');
 await roundtrip('/','Months/Total',titles);
 await shot('xlsx-chart-titles');await t.prove('U-L04',{axes,titles:await titles()});
 const overlay=async()=>!!(await chart()).titleOverlay;
 await choose('图表标题','居中覆盖');await roundtrip(false,true,overlay);const covered=await hash();
 await choose('图表标题','图表上方');await roundtrip(true,false,overlay);assert.notEqual(await hash(),covered);
 await choose('图例','右侧');await roundtrip('bottom','right',async()=>(await chart()).legend.position);
 const labels=async()=> (await t.plot()).series.map(s=>s.dataLabels?.showValue?s.dataLabels.position:'none').join('/');
 await choose('数据标签','左侧');await roundtrip('none/none','l/l',labels);
 await part('series:1');await choose('数据标签','上方');await roundtrip('l/l','l/t',labels);
 await part('series:0');await ctx.valueOf('.sheet-ribbon select[aria-label="系列数据点"]','2');await t.wait(node+'[data-chart-point="2"]');
 const point=async()=> (await series()).dataLabels?.points?.find(p=>p.index===2)?.position??'';
 await choose('数据标签','下方');await roundtrip('','b',point);assert.equal(await labels(),'l/t');
 await part('chart');await choose('图例','无');await roundtrip(true,false,async()=>!!(await chart()).legend);
 await choose('图例','右侧');await roundtrip(false,true,async()=>!!(await chart()).legend);
 await shot('xlsx-chart-positions');await t.prove('U-L05',{legend:'right',labels:await labels(),overlay:await overlay()});
 await t.finish(async()=>{assert.equal(await point(),'b');assert.equal(await labels(),'l/t');assert.equal(await titles(),'Months/Total');assert.equal((await chart()).legend.position,'right');
   return {labels:await labels(),titles:await titles(),overlay:await overlay()}});
}
export async function checkChartGrid(ctx){
 const t=await chartTools(ctx,'grid');
 const {click,menu,shot,roundtrip,axis,plot,chart,open,choose,hash}=t;
 const table=async()=> (await chart()).dataTable?(await chart()).dataTableKeys?'keys':'plain':'none';
 const bound=async()=>{await t.part('plot');return t.evaluate(t.ui(node+' .worksheet-chart-part')+'.getBoundingClientRect().height')};
 const oldHeight=await bound();
 const commands=await open('数据表');assert.deepEqual(commands,['无','显示图例项标示','无图例项标示','更多选项…']);
 await shot('xlsx-chart-datatable');await click(menu(commands[1]));await roundtrip('none','keys',table);const keys=await hash();const height=await bound();assert.ok(height<oldHeight);
 await choose('数据表',commands[2]);await roundtrip('keys','plain',table);assert.notEqual(await hash(),keys);
 const grid=async()=>[(await axis('left')).majorGridlines,(await axis('bottom')).majorGridlines,(await axis('left')).minorGridlines,(await axis('bottom')).minorGridlines]
   .map(v=>Number(!!v)).join('');
 for(const [label,before,after] of [['主轴主要水平网格线','1100','0100'],['主轴主要垂直网格线','0100','0000'],
     ['主轴次要水平网格线','0000','0010'],['主轴次要垂直网格线','0010','0011']]){
   const previous=await hash();await choose('网格线',label);await roundtrip(before,after,grid);assert.notEqual(await hash(),previous);
 }
 await shot('xlsx-chart-minor-grid');await t.prove('U-L06',{commands,keys,oldHeight,height,table:await table(),grid:await grid()});
 await t.finish(async()=>{assert.equal(await table(),'plain');assert.equal(await grid(),'0011');return {grid:await grid(),table:await table()}});
}
export async function checkChartStrokes(ctx){
 const t=await chartTools(ctx,'strokes');
 const {click,menu,shot,roundtrip,plot,open,choose,hash}=t;
 const flags=async()=>{const p=await plot();return [p.dropLines,p.hiLowLines,p.upDownBars].map(i=>Number(!!i)).join('')};
 const actions=await open('线条');assert.deepEqual(actions,['无','垂直线','高低点连线']);await shot('xlsx-chart-lines');await click(menu('垂直线'));
 await roundtrip('000','100',flags);await choose('线条','高低点连线');await roundtrip('100','110',flags);
 await choose('涨跌柱线','涨跌柱线');await roundtrip('110','111',flags);const previous=await hash();
 await choose('涨跌柱线','更多选项…');await t.set('间隙宽度 (%)','50');await t.save();
 await roundtrip(150,50,async()=>(await plot()).barGap);assert.notEqual(await hash(),previous);
 await choose('线条','无');await roundtrip('111','001',flags);await shot('xlsx-chart-bars');
 await choose('涨跌柱线','无');await roundtrip('001','000',flags);
 await choose('线条','高低点连线');await roundtrip('000','010',flags);
 await t.popup('更改图表类型');await t.set('图表类型','bar');await t.apply();await roundtrip('line','bar',async()=>(await plot()).type);
 await t.select();await click(t.tool('添加图表元素'));await t.wait(menu('线条')+':disabled');await t.wait(menu('涨跌柱线')+':disabled');
 await shot('xlsx-chart-strokes-disabled');await t.esc();await t.history('撤销');await t.until(async()=>await flags()==='010','restore high-low lines');await t.painted();
 await t.prove('U-L08',{actions,changes:['100','110','111','001','000','010'],gap:[150,50]});
 await t.finish(async()=>{assert.equal(await flags(),'010');return {flags:await flags()}});
}
export async function checkChartStatistics(ctx){
 const t=await chartTools(ctx,'statistics');
 const {click,menu,shot,roundtrip,series,open,choose,hash}=t;
 const errors=async()=>{const e=(await series()).errorBars?.[0];return e?[e.type,e.amount??''].join('/'):'none'};
 const curves=async()=>((await series()).trendlines??[]).map(item=>[item.type,item.forward??item.period??''].join('/')).join(',');
 const samples=[];
 await t.part('series:1');await choose('误差线','更多选项…');await t.set('误差值','19');await t.esc();await t.gone(submit);assert.equal((await t.status()).cursor,0);
 await choose('误差线','标准误差');await roundtrip(false,true,async()=>!!(await t.plot()).series[1].errorBars?.length);
 assert.equal(await errors(),'none');await t.part('series:1');await choose('误差线','无');
 await roundtrip(true,false,async()=>!!(await t.plot()).series[1].errorBars?.length);
 await t.part('series:0');
 for(const [label,before,after] of [['标准误差','none','stdErr/'],['百分比','stdErr/','percentage/5'],['标准偏差','percentage/5','stdDev/1'],['无','stdDev/1','none']]){
   const previous=await hash();await choose('误差线',label);await roundtrip(before,after,errors);
   const next=await hash();assert.notEqual(next,previous);samples.push([after,next]);await shot('xlsx-chart-error-'+samples.length);
 }
 for(const [label,before,after] of [['线性','','linear/0'],['指数','linear/0','linear/0,exp/'],
   ['线性预测','linear/0,exp/','linear/2,exp/'],['移动平均','linear/2,exp/','linear/2,exp/,movingAvg/2']]){
   const previous=await hash();await choose('趋势线',label);await roundtrip(before,after,curves);
   const next=await hash();assert.notEqual(next,previous);samples.push([after,next]);await shot('xlsx-chart-fit-'+samples.length);
 }
 await choose('误差线','更多选项…');await t.set('误差量','percentage');await t.set('误差值','8.5');await t.save();
 await roundtrip('none','percentage/8.5',errors);
 await choose('趋势线','无');await roundtrip('linear/2,exp/,movingAvg/2','',curves);await t.history('撤销');
 await t.until(async()=>await curves()==='linear/2,exp/,movingAvg/2','restore all three trendlines');await t.painted();
 await t.prove('U-L07',{samples,final:await errors()});
 await t.finish(async()=>{assert.equal(await errors(),'percentage/8.5');assert.equal(await curves(),'linear/2,exp/,movingAvg/2');return {errors:await errors(),fits:await curves()}});
}
export async function checkChartDesigns(ctx){
 const t=await chartTools(ctx,'designs');
 const {click,menu,shot,roundtrip,chart,evaluate,ui,popup,apply,hash,select}=t;
 const style=async()=> (await chart()).builtInStyle??0;
 const title=async()=> (await chart()).title??'';
 const tiles='.sheet-chart-style-strip button';
 const width=await evaluate('[...document.querySelectorAll("'+tiles+' canvas")].map(c=>c.width)');
 assert.deepEqual(width,[640,640,640,640,640,640]);await shot('xlsx-chart-style-strip');
 const previous=await hash();await click(tiles+'[data-chart-style="4"]');await roundtrip(0,4,style);
 assert.notEqual(await hash(),previous);await popup('图表样式');await t.wait(source+' [data-chart-style="9"]');
 const sample=()=>evaluate(ui(source+' .sheet-chart-sample canvas')+'.toDataURL()');
 const initial=await sample();
 await t.hover(source+' [data-chart-style="9"]');assert.notEqual(await sample()===initial,true);
 await t.hover(source+' .primary-button');assert.ok(await sample()===initial);
 await click(source+' [data-chart-style="9"]');await shot('xlsx-chart-styles');await t.esc();await t.gone(source);assert.equal(await style(),4);
 await popup('快速布局');const layouts=await evaluate('[...document.querySelectorAll(".sheet-chart-layouts [data-chart-layout]")].map(b=>[b.offsetLeft,b.offsetTop])');
 assert.equal(layouts.length,11);assert.equal(new Set(layouts.map(p=>p[0])).size,3);
 await shot('xlsx-chart-layouts');await click(source+' [data-chart-layout="4"]');await apply();await roundtrip('Readings and alarms','',title);
 await t.prove('U-L09',{styles:width.length,positions:layouts,applied:await style()});
 await t.finish(async()=>{assert.equal(await title(),'');assert.equal(await style(),4);return {style:await style(),title:await title()}});
}
export async function checkChartReshape(ctx){
 const t=await chartTools(ctx,'reshape');
 const {click,shot,roundtrip,plot,chart,evaluate,ui,popup,apply,hash,set}=t;
 const kind=async()=> (await chart()).plots.map(p=>p.type+'/'+(p.grouping??'')).join('|');
 const shape=async()=>JSON.stringify((await t.book())[0].drawings[0].anchor);
 const frame=await shape();
 const label='更改图表类型';await popup(label);
 const kinds=await evaluate('[...'+ui(field('图表类型'))+'.options].map(o=>o.value)');
 assert.deepEqual(kinds,['bar','horizontalBar','line','pie','area','scatter','radar','stock','combo']);
 for(const k of ['pie','stock','scatter']){await set('图表类型',k);await t.wait(source+' .primary-button:disabled')}
 await shot('xlsx-chart-type-invalid');await t.esc();await t.gone(source);assert.equal((await t.status()).cursor,0);
 await popup(label);await set('图表类型','bar');await set('子类型','stacked');await shot('xlsx-chart-type-columns');
 await apply();await roundtrip('line/standard','bar/stacked',kind);
 assert.equal(await shape(),frame);await popup(label);await set('图表类型','line');await set('子类型','standardMarker');await apply();
 await roundtrip('bar/stacked','line/standard',kind);assert.equal(await shape(),frame);assert.equal((await plot()).markers,true);
 await popup(label);await set('图表类型','combo');await apply();await roundtrip('line/standard','bar/clustered|line/standard',kind);assert.equal(await shape(),frame);
 await shot('xlsx-chart-combination');await t.prove('U-L10',{kinds,final:await kind()});
 await t.finish(async()=>{
   assert.equal(await kind(),'bar/clustered|line/standard');
   const formulas=refs((await chart()).plots.flatMap(p=>p.series));assert.deepEqual(formulas,["'Trend'!$B$4:$B$15","'Trend'!$C$4:$C$15"]);
   return {kind:await kind(),formulas};
 });
}
export async function checkChartSource(ctx){
 const t=await chartTools(ctx,'source');
 const {click,shot,roundtrip,plot,chart,evaluate,ui,popup,apply,hash,set,tool,select}=t;
 const count=async()=>(await plot()).series.length;
 const fields=async()=>(await plot()).series;
 const direction=source+' [aria-label="按列绘制系列"]';
 await popup('选择数据');
 const range=await evaluate(ui(input('图表数据区域'))+'.value');
 assert.equal(range,"='Trend'!$A$4:$C$15");
 const lists=await evaluate('[...document.querySelectorAll(".sheet-chart-lists fieldset")].map(n=>[n.querySelector("legend").textContent,n.querySelectorAll("input:checked").length])');
 assert.deepEqual(lists,[['图例项（系列）',2],['分类轴标签',12]]);
 assert.equal(await evaluate(ui(direction)+'.checked'),true);
 await shot('xlsx-chart-source');await click(source+' [aria-label="按行绘制系列"]');await t.esc();await t.gone(source);
 assert.equal(await count(),2);assert.equal((await t.status()).cursor,0);
 await select();await click(tool('切换行列'));await roundtrip(2,12,count);
 const first=(await fields())[0];
 assert.equal(first.valueFormula,"'Trend'!$B$4:$C$4");assert.deepEqual(first.values,[34,2]);
 await popup('选择数据');assert.equal(await evaluate(ui(direction)+'.checked'),false);
 await click(direction);await apply();await roundtrip(12,2,count);
 await t.part('series:0');await t.wait(t.grid+' td[data-cell="B4"] .worksheet-chart-source[data-chart-source=values]');
 await shot('xlsx-chart-source-highlight');
 await popup('选择数据');await click(source+' '+t.button('从工作表选择'));await t.wait('.sheet-setup-picker');await t.frame();
 const firstCell=await ctx.mousePoint(t.grid+' td[data-cell=A4]'),lastCell=await ctx.mousePoint(t.grid+' td[data-cell=D15]');
 assert.equal(await evaluate('document.elementFromPoint('+firstCell.x+','+firstCell.y+').closest(\'td\')?.dataset.cell'),'A4');
 for(const type of ['mousePressed','mouseMoved','mouseReleased'])await ctx.call('Input.dispatchMouseEvent',{
   type,...(type==='mousePressed'?firstCell:lastCell),button:'left',buttons:type==='mouseReleased'?0:1,clickCount:1,
 });
 await t.frame();await shot('xlsx-chart-source-extend');assert.equal(await evaluate(ui('.sheet-setup-picker input')+'.value'),'A4:D15');await click('.sheet-setup-picker '+t.button('确定'));await apply();
 await roundtrip(2,3,count);assert.equal((await fields())[2].name,'Target');
 await popup('选择数据');await click(input('图表数据区域'));await t.type(range);await apply();await roundtrip(3,2,count);
 await popup('选择数据');await click(source+' summary');const key=field('系列 1 名称');
 await click(key);await t.type('Rain');await apply();await roundtrip('Readings','Rain',async()=>(await fields())[0].name);
 await t.prove('U-L11',{range,lists,rows:first.valueFormula,columns:refs(await fields())});
 await t.finish(async()=>{assert.equal(await count(),2);assert.equal((await fields())[0].name,'Rain');
   assert.deepEqual(refs(await fields()),["'Trend'!$B$4:$B$15","'Trend'!$C$4:$C$15"]);return {columns:refs(await fields()),labels:(await fields())[0].categories}});
}
export async function checkChartRelocation(ctx){
 const t=await chartTools(ctx,'relocation');
 const {click,shot,roundtrip,book,evaluate,ui,tool,select,set,save,wait}=t;
 const rows=async()=>(await book()).map(s=>s.drawings?.length??0).join('/');
 const open=async()=>{await select();await click(tool('移动图表'));await wait(submit)};
 await open();
 const names=await evaluate('[...'+ui(field('放置图表'))+'.options].map(o=>o.textContent)');
 assert.deepEqual(names,['新图表工作表','Trend','Intervals']);
 assert.equal(await evaluate(ui(field('图表工作表名'))+'.value'),'Chart1');await shot('xlsx-chart-move-dialog');
 await t.esc();await t.gone(submit);assert.equal(await rows(),'1/1');
 await open();await set('放置图表','workbook:sheet:2');await set('已有表目标首格','K10');await save();
 await roundtrip('1/1','0/2',rows);
 const moved=(await book())[1].drawings.find(d=>d.chart.title==='Readings and alarms');
 assert.equal(moved.anchor.from.column,11);assert.equal(moved.anchor.from.row,10);
 await t.history('撤销');await t.until(async()=>await rows()==='1/1','return chart to Trend');await t.painted();
 await click('.worksheet-tab[aria-label="Trend"]');await open();await set('放置图表','new');await save();
 const standalone=async()=>{
   await t.until(async()=>await rows()==='0/1/1','new chart sheet');
   await wait('.worksheet-tab[aria-label="Chart1"][aria-selected=true]');
   await wait('.worksheet-chartsheet-chart .office-chart');
 };
 await standalone();await t.history('撤销');await t.until(async()=>await rows()==='1/1','removed new sheet');await t.painted();
 await t.history('重做');await standalone();
 const verify=async()=>{
   const chart=(await book()).find(s=>s.name==='Chart1');assert.equal(chart.kind,'chartSheet');
   assert.equal(chart.drawings[0].chart.title,'Readings and alarms');assert.equal(await rows(),'0/1/1');
   return {chart:chart.name,owners:await rows()};
 };
 await shot('xlsx-chart-relocated');await t.prove('U-L12',{names,position:moved.anchor.from,...await verify()});
 await t.finish(async()=>{await wait('.worksheet-chartsheet-chart .office-chart');return verify()},'.worksheet-chartsheet-chart .office-chart');
}
export async function checkChartProperty(ctx){
 const t=await chartTools(ctx,'property');
 const {click,shot,roundtrip,series,evaluate,ui,tool,select,part,apply,wait,hash}=t;
 const style=async()=>{const s=await series();return [s.fillColor??'',s.lineColor??'',Number(!!s.shadow),Number(!!s.smooth)].join('/')};
 const original=await style();const paint=await hash();
 await part('series:0');await click(tool('设置所选内容格式'));
 const side='.office-workspace>.sheet-chart-format-panel';
 await wait(side+'[role=complementary]');await shot('xlsx-chart-format-series');
 const tabs=await evaluate('[...document.querySelectorAll(".sheet-chart-format-panel [role=tab]")].map(n=>n.ariaLabel)');
 assert.deepEqual(tabs,['填充与线条','效果','系列']);
 await click(input('平滑线'));await click(source+' '+t.button('填充与线条'));
 for(const [name,color] of [['填充颜色','#a7294b'],['线条颜色','#a62e35']])await evaluate('(()=>{const c='+ui(field(name))+';c.value="'+color+'";c.dispatchEvent(new Event("input",{bubbles:true}))})()');
 await click(source+' '+t.button('效果'));await click(input('外部阴影'));await shot('xlsx-chart-format-effects');await apply();
 const next='#A7294B/#A62E35/1/1';await roundtrip(original,next,style);assert.notEqual(await hash(),paint);
 assert.equal((await t.plot()).series[1].fillColor,undefined);await part('chart');await click(tool('重置所选元素样式'));
 await roundtrip(next,'//0/1',style);await t.history('撤销');await t.until(async()=>await style()===next,'restore series format after whole chart reset');await t.painted();
 await part('series:0');await click(tool('重置所选元素样式'));await roundtrip(next,'//0/1',style);
 await part('series:0');await click(tool('设置所选内容格式'));await wait(field('系列绘制在'));
 await t.set('系列绘制在','secondary');await apply();
 const secondary=async()=>!!(await t.chart()).axes.find(a=>a.position==='right');
 await roundtrip(false,true,secondary);await shot('xlsx-chart-format-secondary');
 const off=async()=>!!(await t.axis('right')).hidden;
 await t.choose('坐标轴','次要纵坐标轴');await roundtrip(false,true,off);
 await t.choose('坐标轴','次要纵坐标轴');await roundtrip(true,false,off);
 await t.choose('坐标轴','次要横坐标轴');await roundtrip(true,false,async()=>!!(await t.chart()).axes.find(a=>a.position==='bottom'&&a.id!=='48650112').hidden);
 await t.choose('轴标题','次纵轴标题');await t.set('次纵轴标题','Secondary');await t.save();
 await roundtrip('','Secondary',async()=>(await t.axis('right')).title??'');await shot('xlsx-chart-format-secondary-title');
 await t.prove('U-L13',{tabs,original,next,reset:'//0/1',secondary:await secondary()});
 await t.finish(async()=>{assert.equal((await t.axis('right')).title,'Secondary');assert.equal(await secondary(),true);const entries=(await t.chart()).plots.flatMap(p=>p.series);
   assert.equal(entries.find(s=>s.index===0).smooth,true);return {secondary:true,series:entries.map(s=>s.name)}});
}
