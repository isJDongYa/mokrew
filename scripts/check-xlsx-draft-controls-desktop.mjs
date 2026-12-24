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
const area='.worksheet-formula-editing ',fields=area+'.worksheet-formula-actions ';
const picker=area+'.worksheet-name-list';
const cell=ref=>'.worksheet-grid:not([hidden]) td[data-cell="'+ref+'"]';
const list='.worksheet-function-candidates';
const input='.worksheet-editing .worksheet-cell-input';
const option=name=>list+' [role=option][aria-selected=true][aria-label="'+name+'"]';
const active=(t,ref)=>t.wait(cell(ref)+'.worksheet-active-cell');
const send=(t,text)=>t.call('Input.insertText',{text});
const value=async(t,ref)=>(await t.read())[ref]?.value??'';
const formula=async(t,ref)=>(await t.read())[ref]?.formula??'';
async function chooseRange(t,ctx,first,last){
 const a=await ctx.mousePoint(cell(first)),b=await ctx.mousePoint(cell(last));
 await ctx.call('Input.dispatchMouseEvent',{type:'mousePressed',...a,button:'left',buttons:1,clickCount:1});
 for (let i=1;i<=6;i++)await ctx.call('Input.dispatchMouseEvent',{type:'mouseMoved',x:(a.x*(6-i)+b.x*i)/6,y:(a.y*(6-i)+b.y*i)/6,buttons:1,button:'left'});
 await ctx.call('Input.dispatchMouseEvent',{type:'mouseReleased',...b,button:'left',buttons:0,clickCount:1});
 await t.frame();
}
export async function checkTextEntry(ctx){
 const t=await homeTools(ctx,'text-entry');
 const {select,ui,click,evaluate,shot,wait,button,bar,frame,prove,roundtrip}=t;
 const cancel=fields+button('取消输入'),accept=fields+button('确认输入'),result=fields+button('显示计算结果'),fx=fields+button('插入函数');
 const controls=async()=>Promise.all([cancel,accept,result,fx].map(t.shown));
 const idle=[false,false,true,true],typing=[true,true,false,true];
 await select('H4');assert.deepEqual(await controls(),idle);
 const revision=(await t.status()).revision;
 await shot('xlsx-entry-idle');await send(t,'暂不提交');await wait(cancel);assert.deepEqual(await controls(),typing);
 await shot('xlsx-entry-edit');await click(cancel);await wait(result);assert.deepEqual(await controls(),idle);
 assert.equal((await t.status()).revision,revision);
 await send(t,"'00087");await wait(accept);await click(accept);
 await roundtrip('','00087',()=>value(t,'H4'));await select('H4');assert.deepEqual(await controls(),idle);
 await prove('U-N03',{idle,typing,restored:await controls()});
 const warning=cell('H4')+' button[aria-label^="数字以文本形式存储"]';
 await wait(warning);assert.equal(await t.value(bar),"'00087");
 assert.equal((await t.read()).H4.textKind,'text');
 await shot('xlsx-entry-text');
 await prove('U-N13',{visible:await value(t,'H4'),bar:await t.value(bar),indicator:await evaluate(ui(warning)+'.ariaLabel')});
 await select('H5');
 const height=()=>evaluate(ui(bar)+'.clientHeight');
 const before=await height();
 await send(t,'a');await wait(input);
 for(const type of ['keyDown','keyUp'])await ctx.call('Input.dispatchKeyEvent',{type,key:'Enter',code:'Enter',windowsVirtualKeyCode:13,modifiers:1});
 await send(t,'b');await frame();
 assert.equal(await t.value(input),'a\nb');assert.equal(await t.value(bar),'a\nb');
 const editing=await height();assert.ok(editing>=before+15);
 const lower=await evaluate(ui(bar)+'.getBoundingClientRect().bottom-'+ui(t.grid)+'.getBoundingClientRect().top');
 assert.ok(lower>0);
 await shot('xlsx-entry-two-lines');await click(accept);await roundtrip('','a\nb',()=>value(t,'H5'));
 const after=await height();assert.equal(after,before);
 await prove('U-N15',{before,editing,after,lower,value:await value(t,'H5')});
 await select('C5');const toggle=area+'.worksheet-formula-toggle';
 await click(toggle);assert.ok(await height()>editing);await active(t,'C5');assert.equal(await t.value(bar),'17.6');
 const expanded=await height();await shot('xlsx-entry-expanded');
 await click(toggle);await active(t,'C5');assert.equal(await t.value(bar),'17.6');assert.equal(await height(),before);
 await prove('U-N16',{expanded,before,editing,lower,active:'C5',value:await t.value(bar)});
 await t.finish(async()=>{
   const {H4,H5}=await t.read();
   assert.equal(H4.value,'00087');assert.equal(H4.textKind,'text');assert.equal(H5.value,'a\nb');
   return {text:H4.value,kind:H4.textKind,lines:H5.value};
 });
}
export async function checkCandidateEntry(ctx){
 const t=await homeTools(ctx,'candidate-entry');
 const {select,ui,click,evaluate,shot,wait,button,bar,frame,prove,roundtrip,field,key}=t;
 await select('H4');await ctx.pressEnter(bar,'=ISREF(C5)');
 await roundtrip('','ISREF(C5)',()=>formula(t,'H4'));
 await select('H5');await send(t,'=su');await wait(option('SUBSTITUTE'));assert.equal(await t.value(field),'ISREF');
 const options=()=>evaluate('Array.from(document.querySelectorAll(".worksheet-candidate-list [role=option]"),n=>n.ariaLabel)');
 const names=await options();
 assert.ok(names.includes('SUMX2MY2')&&names.length>9);
 const bounds=async()=>evaluate(`(()=>{
   const panel=${ui(list)},area=panel.querySelector('.worksheet-candidate-list'),active=area.querySelector('[aria-selected=true]');
   const p=panel.getBoundingClientRect(),a=area.getBoundingClientRect(),v=active.getBoundingClientRect();
   const tip=panel.querySelector('.worksheet-candidate-hint');
   return {left:p.left,top:p.top,right:innerWidth-p.right,bottom:innerHeight-p.bottom,scroll:area.scrollTop,
     visible:v.top>=a.top-1&&v.bottom<=a.bottom+1,summary:tip.textContent,beside:tip.getBoundingClientRect().left>=a.right-1};
 })()`);
 const first=await bounds();assert.ok(first.visible&&first.summary&&first.beside,JSON.stringify(first));
 await shot('xlsx-entry-candidates');await key('ArrowUp','ArrowUp',38);
 const last=await bounds();
 assert.ok(last.scroll>0&&last.visible&&last.beside&&last.summary!==first.summary,JSON.stringify(last));
 await shot('xlsx-entry-last-candidate');await t.esc();await t.gone(list);
 await click(picker);await wait(t.menu('ISREF'));
 const recent=await evaluate('Array.from(document.querySelectorAll("[role=menu] button"),b=>b.ariaLabel)');
 assert.equal(recent[0],'ISREF');assert.equal(recent.at(-1),'其他函数…');await shot('xlsx-entry-recent');
 await click(t.menu('ISREF'));const popup='dialog.sheet-function-wizard[open]';
 await wait(popup);assert.match(await evaluate(ui(popup)+'.ariaLabel'),/ISREF/u);
 await t.esc();await t.gone(popup);assert.equal(await t.value(bar),'=su');
 await click(fields+button('取消输入'));assert.equal(await t.value(field),'H5');
 await prove('U-N20',{recent,restored:await t.value(field)});
 await select('Q11');await ctx.resize(830,495);await frame();await select('Q11');
 await send(t,'=su');await wait(option('SUBSTITUTE'));
 const edge=await bounds();assert.ok(edge.visible&&['left','right','top','bottom'].every(key=>edge[key]>=-1),JSON.stringify(edge));
 await shot('xlsx-entry-candidates-edge');await t.esc();await t.esc();await ctx.resize(1730,940);
 await prove('U-N22',{names,first,last,edge});
 await select('H5');
 const pairs=[];
 for(const [prefix,selected] of [['su','SUBSTITUTES'],['ROU','ROUNDBANK']]){
   await send(t,'='+prefix);await wait(list);await key('ArrowDown','ArrowDown',40);await wait(option(selected));await key('Tab','Tab',9);
   const pair='='+selected+'()';
   assert.equal(await t.value(bar),pair);assert.equal(await t.value(input),pair);
   assert.equal(await evaluate(ui(input)+'.selectionStart'),pair.length-1);
   await shot('xlsx-entry-paired-'+selected);await send(t,')');assert.equal(await t.value(bar),pair);
   assert.equal(await evaluate(ui(input)+'.selectionStart'),pair.length);
   pairs.push(pair);
   await click(fields+button('取消输入'));await select('H5');
 }
 await prove('U-N26',{pairs,overtyped:true});
 await click(bar);await t.type('=rou');await wait(option('ROUND'));await key('Tab','Tab',9);
 await send(t,'17,');await frame();assert.equal(await t.value(bar),'=ROUND(17,)');
 const tip='.worksheet-formula-arguments[data-function-name=ROUND]:not([hidden])';await wait(tip);
 const parameters=await evaluate('Array.from('+ui(tip)+'.querySelectorAll(":scope > span"),s=>[s.textContent,s.hasAttribute("data-active-argument")])');
 assert.deepEqual(parameters,[['数值',false],['小数位数',true]]);
 await shot('xlsx-entry-round-second');await send(t,'2)');assert.equal(await t.value(bar),'=ROUND(17,2)');
 await t.enter();await roundtrip('','ROUND(17,2)',()=>formula(t,'H5'));
 assert.equal(Number(await value(t,'H5')),17);await prove('U-N27',{parameters,formula:await formula(t,'H5')});
 await t.finish(async()=>{
   const {H4,H5}=await t.read();
   assert.equal(H4.formula,'ISREF(C5)');assert.equal(H5.formula,'ROUND(17,2)');assert.equal(Number(H5.value),17);
   return {recent:H4.formula,rounded:H5.formula,result:H5.value};
 });
}
export async function checkReferenceEntry(ctx){
 const t=await homeTools(ctx,'reference-entry');
 const {select,ui,click,evaluate,shot,wait,button,bar,frame,prove,roundtrip,field}=t;
 await select('H4');
 const source='=C5+$C$5+SUM(C4:C7)';
 const fills=()=>evaluate(`['C4','C5','C6','C7'].map(ref=>{
    const e=document.querySelector('.worksheet-grid:not([hidden]) td[data-cell='+ref+']');
    return [ref,e.dataset.sheetReferenceColor,getComputedStyle(e,'::before').backgroundColor];
 })`);
 const checked=rows=>assert.ok(rows.every(([,n,tone])=>n!=null&&tone!=='transparent'&&!tone.endsWith(', 0)')&&tone.includes('0.16')),JSON.stringify(rows));
 await click(bar);await t.type(source);await frame();
 const marks=await evaluate('Array.from(document.querySelectorAll(".worksheet-formula-reference-text [data-sheet-reference-color]"),n=>[n.textContent,n.dataset.sheetReferenceColor])');
 assert.deepEqual(marks,[['C5','0'],['$C$5','0'],['C4:C7','1']]);
 const styled=await fills();checked(styled);await shot('xlsx-entry-formula-tints');
 await click(fields+button('确认输入'));await roundtrip('',source.slice(1),()=>formula(t,'H4'));
 const original=Number(await value(t,'H4'));assert.ok(Math.abs(original-106.8)<.001,String(original));
 await prove('U-N29',{marks,styled,source,original});
 await select('H5');await click(bar);await t.type('=SUM(');await chooseRange(t,ctx,'C4','C7');
 assert.equal(await t.value(bar),'=SUM(C4:C7');
 const dragged=await fills();checked(dragged);await shot('xlsx-entry-reference-drag');
 await t.key('ArrowRight','ArrowRight',39);
 await send(t,')');assert.equal(await t.value(bar),'=SUM(C4:C7)');
 await t.enter();await roundtrip('','SUM(C4:C7)',()=>formula(t,'H5'));
 const sum=Number(await value(t,'H5'));assert.ok(Math.abs(sum-71.6)<.001,String(sum));
 await prove('U-N30',{dragged,sum,formula:await formula(t,'H5')});
 const tab=name=>'.worksheet-tab[aria-label="'+name+'"]';
 const sheets=async()=>(await t.preview('workbench')).workbook.sheets.map(s=>s.name).join(',');
 const old=await sheets();await click('.worksheet-new-tab');
 await roundtrip(old,old+',Sheet1',sheets);
 await click(tab('Sheet1'));await select('D7');await ctx.pressEnter(bar,'78');
 const second=async()=>Number((await t.read({sheet:'workbook:sheet:2'})).D7?.value??0);
 await roundtrip(0,78,second);
 await click(tab('Review'));await select('H4');
 const revision=(await t.status()).revision;
 const cross=async ref=>{
   await select(ref);await send(t,'=');await wait(input);
   const latest=await t.value(field);
   await click(tab('Sheet1'));await click(cell('D7'));await frame();
   assert.equal(await t.value(bar),'=Sheet1!D7');assert.equal(await t.value(field),latest);
   assert.equal(await evaluate(ui(field)+'.getAttribute("aria-description")'),"'Review'!"+ref);
   await shot('xlsx-entry-reference-'+ref);
   return latest;
 };
 const recent=await cross('H4');
 await t.esc();if(await t.shown(fields+button('取消输入')))await t.esc();
 await active(t,'H4');assert.equal((await t.status()).revision,revision);
 assert.equal(await formula(t,'H4'),source.slice(1));
 await cross('H6');await t.enter();await roundtrip('','Sheet1!D7',()=>formula(t,'H6'));
 assert.equal(Number(await value(t,'H6')),78);
 await prove('U-N31',{recent,source:'Review!H4',target:'Sheet1!D7',cancelled:await formula(t,'H4'),result:78});
 await t.finish(async()=>{
   const {H4,H5,H6}=await t.read();
   assert.equal(H4.formula,source.slice(1));assert.equal(H5.formula,'SUM(C4:C7)');assert.equal(H6.formula,'Sheet1!D7');
   assert.equal(Number(H6.value),78);assert.equal(await second(),78);
   return {local:H4.formula,range:H5.formula,cross:H6.formula,result:H6.value};
 });
}
