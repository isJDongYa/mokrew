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
const axis=(type,n)=>'.worksheet-'+type+'-heads > [data-index="'+n+'"]';
const row=n=>axis('row',n),col=n=>axis('column',n);
const cell=ref=>'.worksheet-grid:not([hidden]) td[data-cell="'+ref+'"]';
const pointer=async(ctx,t,sel,button='left',modifiers=0)=>{
 await t.wait(sel);const point=await ctx.mousePoint(sel);
 for(const type of ['mousePressed','mouseReleased'])await ctx.call('Input.dispatchMouseEvent',{type,...point,button,modifiers,clickCount:1});
 await t.frame();
};
async function status(t){
 return t.evaluate(`(()=>{
  const field=${t.ui(t.field)};
  return [field.value,${t.ui(t.bar)}.value,field.getAttribute('aria-description'),
     ${t.ui(t.grid)}.querySelector('td.worksheet-active-cell')?.dataset.cell];
 })()`);
}
const choose=async(t,ref,bar,description=ref)=>{
 const state=await status(t);
 assert.deepEqual(state,[ref,bar,description,ref]);return state;
};
const writeValue=async(ctx,t,ref='H4',source='38')=>{
 await t.select(ref);await ctx.pressEnter(t.bar,source);await t.roundtrip('',source,async()=>String((await t.read())[ref]?.value??''));
};
const save=async(t,ref='H4',value='38')=>t.finish(async()=>{
 const result=(await t.read())[ref]?.value;
 assert.equal(String(result),value);
 return {ref,result};
});
export async function checkGridSelection(ctx){
 const t=await homeTools(ctx,'grid-selection');
 const {evaluate,ui,prove,shot,select,frame}=t;
 const point=(selector,modifiers)=>pointer(ctx,t,selector,'left',modifiers);
 await select('H4');
 const heads=()=>evaluate(`[${ui(col(8))},${ui(row(4))}].map(n=>{
  const s=getComputedStyle(n);return {width:n.getBoundingClientRect().width,color:s.color,background:s.backgroundColor,active:n.hasAttribute("data-active-heading")};
 })`);
 const initial=await heads();
 assert.ok(initial[1].width>=30&&initial[1].width<=33);
 assert.ok(initial.every(h=>h.active));await shot('xlsx-grid-headings');
 await point(cell('C4'));await point(cell('C7'),8);
 const block=await choose(t,'C4','17','C4:C7');
 assert.equal(await evaluate(ui(t.grid)+'.querySelectorAll("td[aria-selected=true]").length'),4);
 const updated=await heads();assert.equal(updated[0].active,false);assert.notEqual(updated[0].color,initial[0].color);
 await shot('xlsx-grid-block');await prove('U-O03',{initial,updated});
 await prove('U-O08',{block});
 await point(cell('C5'));await point(cell('J6'),4);
 const extra=await status(t);assert.equal(extra[0],'J6');assert.equal(extra[1],'');assert.equal(extra[3],'J6');
 assert.deepEqual(extra[2].split(',').sort(),['C5','J6']);
 assert.equal(await evaluate(ui(t.grid)+'.querySelectorAll("td[aria-selected=true]").length'),2);
 await shot('xlsx-grid-two');await prove('U-O09',{extra});
 await point(cell('C5'));await point(row(5));const selectedRow=await choose(t,'A5','RV-2','A5:XFD5');
 await shot('xlsx-grid-row');await point(col(3));const selectedColumn=await choose(t,'C2','','C1:C1048576');
 await shot('xlsx-grid-column');await prove('U-O10',{selectedRow,selectedColumn});
 await point(cell('C5'));await point(t.grid+' .worksheet-corner');
 const entire=await choose(t,'A1','Reading review and validation','A1:XFD1048576');
 await shot('xlsx-grid-all');await prove('U-O11',{entire});
 await select('C5');await t.key('PageDown','PageDown',34);await frame();
 await t.wait(t.grid+' td.worksheet-active-cell');const down=await status(t);assert.equal(down[0],down[3]);assert.match(down[0],/^C[2-9]\d$/u);
 await shot('xlsx-grid-page');await t.key('PageUp','PageUp',33);await frame();
 const up=await status(t);assert.equal(up[0],'C5');
 for(const type of ['keyDown','keyUp'])await t.call('Input.dispatchKeyEvent',{type,key:'ArrowDown',code:'ArrowDown',windowsVirtualKeyCode:40,modifiers:8});
 await frame();const extended=await status(t);assert.equal(extended[2],'C5:C6');assert.equal(extended[1],'17.6');
 await shot('xlsx-grid-page-back');await prove('U-O13',{down,up,extended});
 await writeValue(ctx,t);await save(t);
}
export async function checkGridMenu(ctx){
 const t=await homeTools(ctx,'grid-menu');
 const {evaluate,ui,prove,shot,select,click,wait,menu,esc,gone,button}=t;
 const open=async ref=>{
   await pointer(ctx,t,cell(ref),'right');await wait(menu('复制'));
   return evaluate('Array.from(document.querySelectorAll("[role=menu] > button"),b=>b.ariaLabel)');
 };
 const leave=async()=>{await esc();await gone(menu('复制'))};
 const start=(await t.status()).revision;
 await select('H4');const table=await open('C5');
 const bar='.menu-with-toolbar > .worksheet-quick-format';
 await wait(bar);assert.ok(await t.shown(bar+' .office-font-family'));
 const clip=await evaluate(`Array.from(document.querySelectorAll("button:has(.worksheet-clipboard-item)"),n=>[n.ariaLabel,n.getBoundingClientRect().y,n.querySelector(".icon").getBoundingClientRect().width])`);
 assert.deepEqual(clip.map(c=>c[0]),['复制','剪切','粘贴','选择性粘贴']);assert.ok(clip.every(c=>c[1]===clip[0][1]&&c[2]>13),JSON.stringify(clip));
 await shot('xlsx-grid-menu-table');await prove('U-O17',{clip});
 const has=(items,labels)=>labels.forEach(name=>assert.ok(items.includes(name),name+' in '+JSON.stringify(items)));
 has(table,['插入','删除','选择','表格','清除内容','从下拉列表中选择']);
 for(const label of ['插入','删除','选择','表格'])assert.equal(await evaluate(ui(menu(label))+'.getAttribute("aria-haspopup")'),'menu');
 await leave();await choose(t,'C5','17.6');assert.equal((await t.status()).revision,start);
 await prove('U-O21',{active:'C5',revision:start});
 await open('C5');await click(menu('选择'));await wait(menu('表格列'));await shot('xlsx-grid-menu-select');
 await click(menu('表格列'));await gone(menu('复制'));assert.equal((await status(t))[2],'C4:C21');
 await select('C5');await open('C5');await click(menu('表格'));await wait(menu('标题行'));await wait(menu('汇总行'));
 await shot('xlsx-grid-menu-table-options');await esc();await leave();await prove('U-O18',{table,column:'C4:C21'});
 const ordinary=await open('H4');has(ordinary,['插入','删除','清除内容','从下拉列表中选择','筛选','排序','插入图表']);
 assert.equal(await evaluate(ui(menu('插入图表'))+'.disabled'),true);await shot('xlsx-grid-menu-empty');
 await click(menu('筛选'));await wait(menu('自动筛选'));await esc();await click(menu('排序'));await wait(menu('升序'));await wait(menu('降序'));
 await shot('xlsx-grid-menu-sort');await esc();await leave();await prove('U-O19',{ordinary,chartDisabled:true});
 const common=['插入批注','超链接','格式刷','设置单元格格式','表格样式'];
 has(table,common);has(ordinary,common);
 for(const ref of ['H4','C5']){
   await open(ref);
   for(const name of common)assert.equal(await evaluate(ui(menu(name))+'.disabled'),false,name);
   await click(menu('表格样式'));await wait('.sheet-table-gallery');await shot('xlsx-grid-menu-styles-'+ref);
   await esc();await gone('.sheet-table-gallery');
 }
 await open('C5');await click(menu('超链接'));await wait('.sheet-link-dialog');await esc();await gone('.sheet-link-dialog');
 await open('C5');await click(menu('格式刷'));await wait(t.grid+'[data-format-painter]');await esc();await gone(t.grid+'[data-format-painter]');
 await prove('U-O20',{common});assert.equal((await t.status()).revision,start);
 await select('D5');await open('D5');await click(menu('从下拉列表中选择'));await wait(menu('Pending'));
 const entries=await evaluate('Array.from(document.querySelectorAll("[role=menu] button"),b=>[b.ariaLabel,b.getAttribute("aria-checked")])');
 assert.deepEqual(entries,[['Follow-up','false'],['Pending','true'],['Reviewed','false']]);await shot('xlsx-grid-column-entries');
 await click(menu('Reviewed'));await t.roundtrip('Pending','Reviewed',async()=>(await t.read()).D5.value);
 await prove('U-O22',{entries,original:'Pending',selected:'Reviewed'});
 await save(t,'D5','Reviewed');
}
export async function checkGridAxes(ctx){
 const t=await homeTools(ctx,'grid-axes');
 const {ui,click,evaluate,wait,gone,menu,button,prove,shot}=t;
 const toolbar='.worksheet-axis-insert ';
 const open=async(sel,label)=>{
   await pointer(ctx,t,sel,'right');await wait(toolbar+button(label));
   assert.equal(await t.value(toolbar+'input[aria-label="'+label+'数量"]'),'1');
 };
 const step=async name=>{
   await click(toolbar+button(name+'增加'));
   assert.equal(await t.value(toolbar+'input[aria-label="'+name+'数量"]'),'2');
   await click(toolbar+button(name+'减少'));
   assert.equal(await t.value(toolbar+'input[aria-label="'+name+'数量"]'),'1');
   await click(toolbar+button(name+'增加'));
 };
 const raw=async ref=>String((await t.read({rowCount:20,columnCount:16}))[ref]?.value??'');
 await t.select('C5');await open(col(3),'向左插入列');await wait(toolbar+button('向右插入列'));
 await shot('xlsx-axis-menu-column');await click(menu('列统计'));
 const stats='.worksheet-column-totals';await wait(stats);
 const values=await evaluate('Object.fromEntries(Array.from('+ui(stats)+'.querySelectorAll("output"),x=>[x.dataset.field,x.value]))');
 assert.equal(Number(values.numeric),18);assert.equal(Number(values.minimum),17);assert.equal(Number(values.maximum),27.2);
 await shot('xlsx-axis-column-summary');await click(stats+' '+button('关闭'));await gone(stats);
 const fill=async(ref,value)=>{await t.select(ref);await ctx.pressEnter(t.bar,value);await t.roundtrip('',value,()=>raw(ref))};
 await fill('I6','右下');
 const rowAdd=async(index,label,ref,after)=>{
   await open(row(index),label);await wait(toolbar+button(label==='向上插入行'?'向下插入行':'向上插入行'));
   await step(label);await shot('xlsx-axis-menu-row-'+index);await click(toolbar+button(label));await gone(toolbar+button(label));
   await t.roundtrip('','右下',()=>raw(after));assert.equal(await raw(ref),'');
 };
 await rowAdd(5,'向上插入行','I6','I8');
 await rowAdd(7,'向下插入行','I8','I10');
 await prove('U-O23',{up:'I6→I8',down:'I8→I10',count:2});
 const colAdd=async(index,label,ref,after)=>{
   await open(col(index),label);await step(label);await shot('xlsx-axis-menu-column-'+index);
   await click(toolbar+button(label));await gone(toolbar+button(label));
   await t.roundtrip('','右下',()=>raw(after));assert.equal(await raw(ref),'');
 };
 await colAdd(9,'向左插入列','I10','K10');
 await colAdd(10,'向右插入列','K10','M10');
 await prove('U-O24',{left:'I10→K10',right:'K10→M10',count:2,values});
 await t.finish(async()=>{
   const result=await raw('M10');assert.equal(result,'右下');
   const details=(await t.preview('workbench')).workbook.sheets[0].tables[0];
   assert.equal(details.range,'A3:F25');return {ref:'M10',result,range:details.range};
 });
}
export async function checkGridShortcuts(ctx){
 const t=await homeTools(ctx,'grid-shortcuts');
 const {prove,shot,select,wait,menu,esc}=t;
 const layout=async()=>(await t.preview('workbench')).workbook.sheets[0].layout;
 const hidden=async horizontal=>Boolean(horizontal?(await layout()).columns?.some(x=>x.min<=3&&x.max>=3&&x.hidden):
   (await layout()).rows?.find(x=>x.row===5)?.hidden);
 const run=async(horizontal,restore)=>{
   const digit=horizontal?'0':'9';
   for(const type of ['keyDown','keyUp'])await ctx.call('Input.dispatchKeyEvent',{type,key:digit,code:'Digit'+digit,windowsVirtualKeyCode:digit.charCodeAt(0),modifiers:4+(restore?8:0)});
   await t.roundtrip(restore,!restore,()=>hidden(horizontal));
   await shot('xlsx-grid-'+(restore?'restore':'hide')+'-'+digit);
 };
 for(const h of [false,true]){
   await select('C5');await run(h,false);
   await run(h,true);await select('C5');await choose(t,'C5','17.6');
   await pointer(ctx,t,h?col(3):row(5),'right');
   const target=menu('取消隐藏'+(h?'列':'行'));
   await wait(target);assert.ok((await t.text(target)).includes('⇧⌘'+(h?'0':'9')));await esc();
 }
 await select('C5');await run(false,false);await prove('U-O25',{shortcuts:['⌘9','⇧⌘9','⌘0','⇧⌘0'],cell:'C5'});
 await t.finish(async()=>{assert.equal(await hidden(false),true);assert.equal(await hidden(true),false);return {row:5,hidden:true,column:3,columnHidden:false}});
}
const size=async(t,sel,axis='width')=>t.evaluate(t.ui(sel)+'.getBoundingClientRect().'+axis);
const dragResize=async(t,ctx,header,delta,axis='width')=>{
 const handle=header+' .worksheet-heading-resize';
 const start=await ctx.mousePoint(handle);
 const end={...start};end[axis==='width'?'x':'y']+=delta;
 const mouse=(type,point,buttons)=>ctx.call('Input.dispatchMouseEvent',{type,...point,button:'left',buttons,clickCount:1});
 await mouse('mousePressed',start,1);await mouse('mouseMoved',end,1);await t.frame();
 await t.wait('.worksheet-resize-guide:not([hidden])');
 return async(cancel=false)=>{
   if(cancel)await t.esc();
   await mouse('mouseReleased',end,0);await t.gone('.worksheet-resize-guide:not([hidden])');
 };
};
export async function checkGridResize(ctx){
 const t=await homeTools(ctx,'grid-resize');
 const {click,wait,evaluate,ui,roundtrip,prove,shot}=t;
 const width=()=>size(t,cell('C5')),height=()=>size(t,cell('C5'),'height');
 await t.select('H4');
 const old=await width(),before=await height();
 const change=await dragResize(t,ctx,col(3),34);
 const pending=await size(t,col(3));
 assert.ok(Math.abs(pending-old-34)<1);assert.equal(await width(),old);
 const guide=await evaluate(ui('.worksheet-resize-guide output')+'.value');assert.match(guide,/字符/u);
 await shot('xlsx-column-size-pending');await change();await roundtrip(old,old+34,width);
 const grow=await dragResize(t,ctx,row(5),10,'height');
 const pendingRow=await size(t,row(5),'height');
 assert.equal(await height(),before);assert.ok(Math.abs(pendingRow-before-10)<1);
 await shot('xlsx-row-size-pending');await grow();await roundtrip(before,before+10,height);
 await prove('U-O26',{old,pending,guide,after:await width(),before,pendingRow,rowAfter:await height()});
 const grip=col(3)+' .worksheet-heading-resize';
 await pointer(ctx,t,grip);await pointer(ctx,t,grip);
 await t.until(async()=>await width()<old,'autofit reduces the resized column');await t.painted();
 const fitted=await width();await roundtrip(old+34,fitted,width);
 const title=cell('C3')+' .worksheet-cell-content';
 assert.ok((await t.text(title)).includes('Reading'));
 const clipped=await evaluate(ui(title)+'.scrollWidth>'+ui(title)+'.clientWidth+1');
 assert.equal(clipped,false);await shot('xlsx-autofit-reading');
 await prove('U-O28',{before:old+34,fitted,clipped,caption:await t.text(title)});
 const narrow=col(8);const original=await size(t,narrow);
 const smaller=await dragResize(t,ctx,narrow,5-original);await smaller();
 await roundtrip(original,5,()=>size(t,narrow));
 const edges=await evaluate(`(()=>{
   const header=${ui(narrow)};const r=header.getBoundingClientRect();
   return [r.left+0.5,r.right-0.5].map(x=>{
     const n=document.elementFromPoint(x,r.y+r.height/2);return [n.closest("[data-index]")?.dataset.index,getComputedStyle(n).cursor];
   });
 })()`);
 assert.deepEqual(edges,[['7','col-resize'],['8','col-resize']]);
 const filter=cell('D3')+' [data-table-filter]';
 await t.select('D5');
 if(!await t.shown(filter)){
   await click('.document-ribbon [data-office-tab=data]');
   await wait(t.tool('自动筛选')+'[data-hint*="A3:F21"]');
   await click(t.tool('自动筛选'));
   await wait(filter);await t.painted();
 }
 const revision=(await t.status()).revision;await click(filter);await wait('.worksheet-filter-picker');
 assert.equal(await t.shown('.worksheet-resize-guide:not([hidden])'),false);await shot('xlsx-narrow-filter');
 await t.esc();assert.equal((await t.status()).revision,revision);
 await prove('U-O27',{original,narrow:await size(t,narrow),edges,filterRevision:revision});
 await t.finish(async()=>{
   await wait(narrow);assert.equal(await size(t,narrow),5);assert.equal(await width(),fitted);
   return {fitted:await width(),narrow:await size(t,narrow),row:await height()};
 });
}
export async function checkGridReveal(ctx){
 const t=await homeTools(ctx,'grid-reveal');
 const {click,wait,shot,menu,prove,roundtrip,evaluate,ui}=t;
 const marks=[];
 for(const [axisName,head,index,hide] of [['column',col,3,'隐藏列'],['row',row,5,'隐藏行']]){
   await t.select('C5');await pointer(ctx,t,head(index),'right');await click(menu(hide));
   const visible=()=>t.shown(head(index));await roundtrip(true,false,visible);
   const reveal=head(index+1)+' button.worksheet-hidden-axis';await wait(reveal);
   const item=await evaluate(`(()=>{
     const a=${ui(reveal)};return [a.ariaLabel,a.dataset.first,a.dataset.last,a.querySelector('.icon')?.clientWidth]
   })()`);
   assert.ok(item[0].startsWith('取消隐藏')&&item[1]===String(index)&&item[2]===item[1]&&item[3]>3,JSON.stringify(item));
   await t.hover(reveal);await shot('xlsx-grid-hidden-'+axisName);await click(reveal);await roundtrip(false,true,visible);
   await t.select('C5');await choose(t,'C5','17.6');marks.push(item);
 }
 await writeValue(ctx,t);await prove('U-O29',{marks});await t.finish(async()=>{
   const {H4,C5}=await t.read();assert.equal(String(H4.value),'38');assert.equal(String(C5.value),'17.6');
   await wait(cell('C5'));return {visible:true,ref:'C5',value:C5.value};
 });
}
export async function checkGridDrag(ctx){
 const t=await homeTools(ctx,'grid-drag');
 const {click,wait,shot,evaluate,ui,prove,roundtrip}=t;
 const raw=async ref=>String((await t.read())[ref]?.value??'');
 await writeValue(ctx,t,'H4','61');await writeValue(ctx,t,'I4','72');
 const drag=async(shift,from,to)=>{
   const start=await evaluate(`(()=>{const r=${ui(cell(from))}.getBoundingClientRect();return {x:r.x+2,y:r.y+r.height/2}})()`);
   const end=await evaluate(`(()=>{const r=${ui(cell(to))}.getBoundingClientRect();return {x:r.x+r.width*.25,y:r.y+r.height/2}})()`);
   const mouse=(type,point,buttons,modifiers)=>ctx.call('Input.dispatchMouseEvent',{type,...point,buttons,modifiers,button:'left',clickCount:1});
   await mouse('mousePressed',start,1,0);await mouse('mouseMoved',end,1,shift?8:0);
   await t.frame();
   const line='.worksheet-axis-insertion:not([hidden])[data-axis="column"]';
   if(!shift){
     await wait(t.grid+'[data-range-dragging=move]');assert.equal(await t.shown(line),false);
     await wait(cell(to)+'[data-fill-preview]');await wait(cell(to[0]+'8')+'[data-fill-preview]');
   }else{
     await wait(line+':not([data-blocked])');assert.equal(await t.shown(cell(to)+'[data-fill-preview]'),false);
   }
   await shot(shift?'xlsx-grid-shift-line':'xlsx-grid-col-preview');
   await mouse('mouseReleased',end,0,shift?8:0);await t.frame();
 };
 await click(col(8));await drag(false,'H4','K4');await roundtrip('','61',()=>raw('K4'));assert.equal(await raw('H4'),'');
 await click(col(11));await drag(true,'K4','I4');await roundtrip('72','61',()=>raw('I4'));assert.equal(await raw('J4'),'72');
 await prove('U-O30',{plain:'H:H→K:K',shift:'K:K before I:I',after:['I4','J4']});
 await t.finish(async()=>{assert.equal(await raw('I4'),'61');assert.equal(await raw('J4'),'72');return {I4:await raw('I4'),J4:await raw('J4')}});
}
export async function checkGridFreeze(ctx){
 const t=await homeTools(ctx,'grid-freeze');
 const {evaluate,ui,click,select,grid,frame,wait,shot}=t;
 const view=async()=>(await t.preview('workbench')).workbook.sheets[0].view?.pane;
 const state=async()=>{const p=await view();return p?.state==='frozen'?[p.xSplit,p.ySplit,p.topLeftCell].join('/'):'normal'};
 const measure=()=>evaluate(`(()=>{
   const g=${ui(grid)},p=g.querySelector('.worksheet-scaled-pane'),r=p.getBoundingClientRect(),scale=r.width/p.offsetWidth;
   const x=getComputedStyle(p,'::after'), y=getComputedStyle(p,'::before');
   const box=a=>{const b=a.getBoundingClientRect();return [b.x,b.y,b.right,b.bottom]};
   return {x:r.x+scale*parseFloat(x.left),start:r.y+scale*parseFloat(x.top),y:r.y+scale*parseFloat(y.top),title:box(g.querySelector('td[data-cell="A1"] .worksheet-cell-content')),
     edge:[scale*parseFloat(x.width),scale*parseFloat(y.height),x.pointerEvents,y.pointerEvents],fixed:box(g.querySelector('td[data-cell="B4"]')),
     scroll:[...g.querySelectorAll('.worksheet-scroll')].map(a=>[a.scrollLeft,a.scrollTop])};
 })()`);
 await select('C5');await click('.document-ribbon [data-office-tab=view]');await click(t.tool('冻结窗格'));
 await click(t.menu('冻结至第4行B列'));await t.roundtrip('normal','2/4/C5',state);
 async function check(id) {
   await select('C5');const before=await measure();
   assert.deepEqual(before.edge.slice(2),['none','none']);
   for(const size of before.edge.slice(0,2))assert.ok(Math.abs(size-1)<1/32,JSON.stringify(before));
   assert.ok(before.start<=before.title[1],JSON.stringify(before));
   assert.ok(Math.abs(before.fixed[2]-before.x-before.edge[0])<1&&Math.abs(before.fixed[3]-before.y-before.edge[1])<1,JSON.stringify(before));
   await shot('xlsx-grid-frozen-'+id);await select('AG49');await frame();
   const after=await measure();
   assert.deepEqual([after.x,after.y,after.fixed],[before.x,before.y,before.fixed]);assert.ok(after.scroll.some(p=>p.every(n=>n>0)));
   await shot('xlsx-grid-scrolled-'+id);
   const hits=[];
   for(const [dx,dy] of [[-4,-4],[4,-4],[-4,4],[4,4]]){
     await select('AG49');
     const x=after.x+dx,y=after.y+dy;
     const at=await evaluate('document.elementFromPoint('+x+','+y+')?.closest("td")?.dataset.cell');
     assert.ok(at,JSON.stringify({x,y}));
     for(const type of ['mousePressed','mouseReleased'])await ctx.call('Input.dispatchMouseEvent',{type,x,y,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1});
     await wait(cell(at)+'.worksheet-active-cell');
     assert.equal((await status(t))[0],at);hits.push(at);
   }
   assert.equal(hits[0],'B4');assert.match(hits[1],/^[C-Z]+4$|^[A-Z]{2,3}4$/u);assert.match(hits[2],/^B\d\d+$/u);
   assert.equal(hits[3],hits[1].slice(0,-1)+hits[2].slice(1));return {before,after,hits};
 }
 const measured=await check('first');await t.prove('U-O14',measured);
 await t.finish(async()=>{
   assert.equal(await state(),'2/4/'+measured.hits[3]);
   if(!await t.shown(t.field))await click('.document-mode[aria-label="编辑"]');
   return check('reopen');
 });
}
export async function checkGridPaint(ctx){
 const t=await homeTools(ctx,'grid-paint');
 const {select,wait,ui,grid,evaluate,until,frame,shot,click}=t;
 const gridlines=async()=>(await t.preview('workbench')).workbook.sheets[0].view.showGridLines!==false;
 const zoom=async value=>{
   await ctx.valueOf('.sheet-status-tools .zoom-controls input[data-zoom]',value+'%');
   await until(()=>evaluate('Number(getComputedStyle('+ui(grid)+').zoom)==='+value/100),'worksheet zoom '+value);await frame();
 };
 const paint=()=>evaluate(`(()=>{
   const g=${ui(grid)},td=g.querySelector('.worksheet-active-cell'),f=g.querySelector('.worksheet-fill-handle'),face=getComputedStyle(f,'::before');
   const r=f.getBoundingClientRect(),x=r.x+r.width/2,y=r.y+r.height/2;
   return {selected:td.dataset.cell,shadow:getComputedStyle(td).boxShadow,hit:[r.width,r.height],mark:[face.width,face.backgroundColor],
     interactive:[x-2,x,x+2].every(u=>document.elementFromPoint(u,y)===f),boundaries:g.querySelectorAll('.worksheet-table-boundary').length,
     colors:Object.fromEntries(['A1','B3','B4','C4','H4'].map(ref=>{
       const a=g.querySelector('td[data-cell="'+ref+'"]'),s=getComputedStyle(a);
       return [ref,{bg:s.backgroundColor,right:s.borderRightColor,left:s.borderLeftColor,bottom:s.borderBottomColor,width:s.borderRightWidth}];
     }))};
 })()`);
 assert.equal(await gridlines(),false);
 const frames={};
 for(const theme of ['dark','light']){
   await ctx.host.runtime.dispatch('settings.set',{values:{appearance:{theme}}});
   await until(()=>evaluate('document.documentElement.dataset.theme === '+JSON.stringify(theme)),theme+' theme');
   await wait(t.field);
   for(const ratio of [100,50]){
     await zoom(ratio);
     for(const ref of ['H4','A1']){
       await select(ref);await frame();
       const data=await paint();
       const key=theme+ratio+ref;
       await shot('xlsx-grid-'+key);
       assert.equal(data.selected,ref);assert.equal(data.interactive,true);
       assert.ok(data.hit.every(d=>d>=6));assert.match(data.shadow,/1px/u);assert.match(data.shadow,/2px/u);
       assert.equal(data.colors.A1.bg,'rgb(24, 53, 75)');assert.equal(data.colors.B3.bg,'rgb(23, 104, 95)');
       assert.equal(data.boundaries,0);
       frames[key]=data;
     }
   }
 }
 await zoom(100);await select('C5');const inside=await paint();await shot('xlsx-grid-table-active');
 assert.ok(inside.boundaries>0);
 await select('H4');const outside=await paint();
 assert.equal(outside.boundaries,0);
 await click('.document-ribbon [data-office-tab=view]');await click(t.tool('网格线'));await t.roundtrip(false,true,gridlines);
 const line=await paint();await shot('xlsx-grid-lines');
 assert.notEqual(line.colors.H4.right,outside.colors.H4.right);
 assert.deepEqual(line.colors.B4,outside.colors.B4);
 assert.equal(outside.colors.B4.right,'rgba(0, 0, 0, 0)');assert.notEqual(outside.colors.B4.bottom,outside.colors.B4.right);
 await t.prove('U-O04',{frames});await t.prove('U-O05',{title:frames.light100H4.colors.A1,head:frames.dark100H4.colors.B3});
 await t.prove('U-O06',{inside,outside,line});
 await t.finish(async()=>{assert.equal(await gridlines(),true);return {gridlines:true}});
}
