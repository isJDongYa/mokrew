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
import {targetName,siblingName,shapeName,worksheetImageFixture} from './check-xlsx-worksheet-images.mjs';

export const objectFixtures=[worksheetImageFixture];
const art=t=>'.worksheet-drawing[data-drawing-name='+JSON.stringify(t)+']';
const tab=name=>'.document-ribbon [role=tab][aria-label='+JSON.stringify(name)+']';
const paper=art(shapeName),photo=art(targetName),visual=photo+' [data-sheet-picture-style]';
const shape=paper+' .sheet-drawing-shape',form='.form-popover',submit=form+' button[type=submit]';
const field=name=>form+' [aria-label='+JSON.stringify(name)+']';
const select=name=>'.sheet-ribbon select[aria-label='+JSON.stringify(name)+']';

async function setup(ctx,record) {
 const t=await homeTools(ctx,'object-'+record,worksheetImageFixture);
 const {evaluate,ui,wait,shown,click,tool,menu,frame}=t;
 const drawings=async()=>(await t.preview('workbench')).workbook.sheets[0].drawings;
 const current=async(name=shapeName)=>(await drawings()).find(d=>d.name===name);
 const before=await drawings(),cells=await t.read();
 const tree=async(name=shapeName)=>(await current(name)).tree;
 const focus=async(name=shapeName,page=name===targetName?'图片工具':'绘图工具')=>{
   await wait(art(name));
   if(!await shown(art(name)+'.office-active-object'))await click(art(name));
   await wait(art(name)+'.office-active-object');
   if(!await shown(tab(page)+'[aria-selected=true]'))await click(tab(page));
   await frame();
 };
 const pick=async(label,...args)=>{await click(tool(label));for(const a of args)await click(menu(a))};
 const save=async()=>{await click(submit);await t.gone(submit)};
 const set=async(k,value)=>{await wait(field(k));await ctx.valueOf(field(k),String(value))};
 const drag=async(sel,x,y)=>{
   const point=await ctx.mousePoint(sel);
   for(const [type,dx,dy] of [['mousePressed',0,0],['mouseMoved',x/2,y/2],['mouseMoved',x,y],['mouseReleased',x,y]])
     await ctx.call('Input.dispatchMouseEvent',{type,x:point.x+dx,y:point.y+dy,button:'left',buttons:type==='mouseReleased'?0:1,clickCount:1});
   await frame();
 };
 const check=async(test)=>t.finish(async native=>{
   const other=await current(siblingName);
   assert.deepEqual(other,before[1]);
   assert.deepEqual(await t.read(),cells);
   return {...await test(native),sibling:other.name};
 });
 const css=(sel,key)=>evaluate('getComputedStyle('+ui(sel)+')['+JSON.stringify(key)+']');
 const style=async(index=3)=>{await focus();await click(tool('图形样式 '+index))};
 await ctx.resize(2210,966);await wait(paper);
 return {...t,drawings,current,tree,focus,before,pick,save,set,drag,check,css,style};
}
export async function checkObjectPicture(ctx){
 const t=await setup(ctx,'picture');
 const {focus,tool,click,hover,menu,frame,roundtrip,shot,css,esc,pick,current,before,tree}=t;
 const picture=()=>tree(targetName);
 const edge=async()=>{const x=await picture();return [x.stroke,x.lineWidth,x.dash].join('/')};
 const effects=async()=>((await picture()).effects??[]).map(e=>e.kind).join(',');
 const state=async()=>[await edge(),await effects(),(await picture()).rotation3d].join('|');
 const size=async()=>Math.round((await current(targetName)).anchor.width);
 const base=before[0];
 await focus(targetName);assert.equal(await state(),'//||');assert.equal(await size(),120);
 await pick('图片边框','标准色');await hover(menu('#FF0000'));await frame();
 assert.equal(await css(visual,'outlineColor'),'rgb(255, 0, 0)');assert.equal(await edge(),'//');
 await shot('xlsx-object-edge-preview');await esc();await esc();assert.equal(await css(visual,'outlineStyle'),'none');
 await pick('图片边框','标准色','#FF0000');await roundtrip('//','#FF0000/2/',edge);
 await focus(targetName);await pick('图片边框','线型','虚线');await roundtrip('#FF0000/2/','#FF0000/2/dash',edge);
 await focus(targetName);await pick('图片边框','粗细','4 px');await roundtrip('#FF0000/2/dash','#FF0000/4/dash',edge);
 assert.equal(await css(visual,'outlineStyle'),'dashed');
 await focus(targetName);await pick('图片效果','发光');await hover(menu('6 px'));await frame();
 assert.match(await css(visual,'filter'),/drop-shadow/);assert.equal(await effects(),'');
 await shot('xlsx-object-glow-preview');await esc();await esc();assert.equal(await css(visual,'filter'),'none');
 for(const [zh,k] of [['阴影','outerShdw'],['倒影','reflection'],['发光','glow'],['柔化边缘','softEdge']]){
   const prior=((await picture()).effects??[]).length;await focus(targetName);await pick('图片效果',zh,'6 px');
   await roundtrip(prior,prior+1,async()=>((await picture()).effects??[]).length);
   assert.ok((await effects()).includes(k));
 }
 await focus(targetName);await pick('图片效果','三维旋转','透视向左');
 const perspective=async()=>(await picture()).rotation3d??'';
 await roundtrip('','perspectiveLeft',perspective);
 const transformed=await state();assert.notEqual(await css(visual,'transform'),'none');
 await shot('xlsx-object-picture-effects');await focus(targetName);
 const width='.sheet-ribbon input[aria-label="宽度"]';
 await click(width);await t.type('5.08');await t.enter();await roundtrip(120,192,size);
 await focus(targetName);await click(tool('重设图片样式'));await roundtrip(transformed,'//||',state);assert.equal(await size(),192);
 await t.history('撤销');await t.until(async()=>await state()===transformed,'restore picture styles');await t.painted();
 await focus(targetName);await click(tool('重设大小'));await roundtrip(192,120,size);
 assert.equal(await state(),transformed);assert.deepEqual((await current(targetName)).anchor,base.anchor);
 await shot('xlsx-object-size-restored');await t.prove('U-L20',{transformed,width:[120,192,120]});
 await t.check(async()=>{assert.equal(await state(),transformed);assert.equal(await size(),120);return {state:transformed,anchor:base.anchor}});
}
export async function checkObjectStyle(ctx){
 const t=await setup(ctx,'style');
 const {focus,click,shot,roundtrip,pick,tool,tree,set,save,style,css}=t;
 const palette=async()=>{const x=await tree();return [x.fill,x.stroke,x.opacity,x.dash,x.lineWidth].join('/')};
 const effects=async()=>((await tree()).effects??[]).map(e=>e.kind).join(',');
 const initial=await palette();
 const preset='#ED7D31/#ED7D31/90000/solid/1';
 await style();await roundtrip(initial,preset,palette);
 await focus();await t.wait(tool('图形样式 3')+'[aria-pressed=true]');await shot('xlsx-object-style-chosen');
 await click(tool('无填充'));await roundtrip('#ED7D31','',async()=>(await tree()).fill??'');
 await focus();await click(tool('无轮廓'));await roundtrip('#ED7D31','',async()=>(await tree()).stroke??'');
 await t.wait(shape+' path[fill=none][stroke=none]');await shot('xlsx-object-no-fill');
 await focus();await click(tool('形状填充'));await set('填充色','#56be92');await set('透明度 (%)',40);await save();
 await roundtrip('','#56BE92',async()=>(await tree()).fill??'');assert.equal((await tree()).opacity,60000);
 await focus();await click(tool('形状轮廓'));await set('轮廓色','#324181');await set('粗细 (pt)',3);await set('线型','dash');await save();
 await roundtrip('','#324181',async()=>(await tree()).stroke??'');assert.equal(await palette(),'#56BE92/#324181/60000/dash/4');
 await t.wait(shape+' path[stroke-dasharray]');
 await focus();await pick('形状效果','阴影','3 px');await roundtrip('','outerShdw',effects);
 await focus();await pick('形状效果','发光','6 px');await roundtrip('outerShdw','glow,outerShdw',effects);
 assert.equal((await css(shape,'filter')).match(/drop-shadow/g).length,2);await shot('xlsx-object-combined');
 await focus();await pick('形状效果','清除效果');await roundtrip('glow,outerShdw','',effects);
 await t.history('撤销');await t.until(async()=>await effects()==='glow,outerShdw','restore both effects');await t.painted();
 await t.prove('U-L25',{initial,preset,appearance:await palette(),effects:await effects()});
 await t.check(async()=>{assert.equal(await palette(),'#56BE92/#324181/60000/dash/4');assert.equal(await effects(),'glow,outerShdw');
   return {appearance:await palette(),effects:await effects()}});
}
export async function checkObjectText(ctx){
 const t=await setup(ctx,'text');
 const {focus,click,shot,roundtrip,pick,tool,tree,css,evaluate}=t;
 const page=()=>focus(shapeName,'文本工具');
 const para=async()=>(await tree()).paragraphs[0],run=async()=>(await para()).runs[0];
 const outer=async()=>{const x=await tree();return JSON.stringify([x.shape,x.fill,x.stroke,x.effects,x.text])};
 const original=await outer(),row=shape+' .sheet-drawing-paragraph';
 const change=async(name,v)=>{await page();await ctx.valueOf(select(name),v)};
 const vertical=async()=>(await tree()).valign??'t';
 for(const [prior,v,align] of [['t','ctr','center'],['ctr','b','end'],['b','t','start']]){
   await change('文字垂直对齐',v);await roundtrip(prior,v,vertical);assert.equal(await css(row,'textAlign'),'left');
   assert.equal(await css(shape+' .sheet-vector-text','justifyContent'),align);
 }
 await change('文字水平对齐','dist');await roundtrip('l','dist',async()=>(await para()).alignment??'l');
 assert.equal(await css(row,'textAlignLast'),'justify');
 await page();await click(tool('增加文字缩进'));await roundtrip(0,8,async()=>(await para()).indent??0);
 assert.equal(await css(row,'paddingInlineStart'),'8px');
 await page();await click(tool('减少文字缩进'));await roundtrip(8,0,async()=>(await para()).indent??0);
 await page();const tiles=await evaluate('document.querySelectorAll(".sheet-art-choices button").length');assert.equal(tiles,8);
 const color=async()=>(await run()).color??'';
 const initial=await color();
 await click(tool('艺术字样式 3'));await roundtrip(initial,'#ED7D31',color);assert.equal((await run()).outline,'#87929E');
 await page();await shot('xlsx-object-letter-choice');
 const paint=async(name,hex)=>{
   await page();await click(tool(name));
   await click('.sheet-letter-colors '+t.button(hex));
   await shot('xlsx-object-letter-'+hex.slice(1));await click('.sheet-letter-paint .primary-button');
 };
 await paint('文字填充','#20989b');await roundtrip('#ED7D31','#20989B',color);
 await paint('文字轮廓','#525252');await roundtrip('#87929E','#525252',async()=>(await run()).outline);
 await page();await pick('文字效果','阴影','3 px');
 const effects=async()=>((await run()).effects??[]).map(e=>e.kind).join(',');
 await roundtrip('glow','glow,outerShdw',effects);assert.equal(await outer(),original);await shot('xlsx-object-letter-effects');
 await page();await click(tool('清除文字格式'));await roundtrip('#20989B',initial,color);
 await t.history('撤销');await t.until(async()=>await color()==='#20989B','restore text style');await t.painted();
 await t.prove('U-L27',{tiles,alignment:(await para()).alignment,run:await run(),original});
 await t.check(async()=>{assert.equal(await outer(),original);assert.equal(await effects(),'glow,outerShdw');assert.equal(await color(),'#20989B');
   assert.equal((await run()).outline,'#525252');assert.equal((await para()).alignment,'dist');return {run:await run(),original}});
}
async function addShape(ctx,t,preset,ref){
  const {focus,click,wait,tool,menu,drawings,roundtrip,grid,drag}=t;
  const count=async()=>(await drawings()).length;
  const prior=await count();
  await focus();
  if(preset){
    await click(tool('形状'));await click('.sheet-shape-gallery [data-preset="'+preset+'"]');
  }else await t.pick('文本框','横向文本框');
  await wait(grid+'.is-placing-shape');
  await drag(grid+' td[data-cell="'+ref+'"]',166,65);
  if(!preset){await t.set('文本框内容','Harbor North');await t.save()}
  await roundtrip(prior,prior+1,count);
  return (await drawings()).at(-1);
}
export async function checkObjectBrush(ctx){
  const t=await setup(ctx,'brush');
  const {tree,focus,style,click,tool,pick,roundtrip,shot,current,wait,esc}=t;
  const sample=await addShape(ctx,t,'rect','F10');
  const target=await addShape(ctx,t,'roundRect','H15');
  await style(4);
  await focus();await pick('形状效果','发光','3 px');
  const appearance=async name=>{
    const v=await tree(name);
    return JSON.stringify([v.fill,v.stroke,v.dash,v.lineWidth,v.opacity,v.effects]);
  };
  const signature=await appearance(shapeName);
  const brush=tool('对象格式刷');
  await focus();await click(brush);await wait(brush+'[aria-pressed=true]');
  await shot('xlsx-object-brush');await esc();await wait(brush+'[aria-pressed=false]');
  await click(brush);await click(brush);await wait(brush+'[aria-pressed=false]');
  for(const s of [sample,target]){
    const prior=await appearance(s.name);assert.notEqual(prior,signature);
    await focus();await click(brush);await click(art(s.name));await roundtrip(prior,signature,()=>appearance(s.name));
    const after=await current(s.name);assert.deepEqual(after.anchor,s.anchor);
    assert.equal(after.tree.text,s.tree.text);assert.equal(after.tree.shape,s.tree.shape);
    assert.equal((await tree()).text,'Inspection panel');
  }
  await t.prove('U-L23',{signature,targets:[sample.name,target.name]});
  await shot('xlsx-object-brush-painted');
  await t.check(async()=>{
    for(const s of [sample,target]){
      assert.equal(await appearance(s.name),signature);
      const d=await current(s.name);assert.equal(d.tree.shape,s.tree.shape);assert.deepEqual(d.anchor,s.anchor);
    }
    return {signature};
  });
}
export async function checkObjectNodes(ctx){
 const t=await setup(ctx,'nodes');
 const {tree,focus,click,tool,shot,roundtrip,drag,wait,esc,save,current}=t;
 const start=await current(),name=async()=>(await tree()).shape;
 const change=async preset=>{await focus();await click(tool('更改形状'));await click('.sheet-shape-gallery [data-preset="'+preset+'"]')};
 const added=await addShape(ctx,t,'ellipse','F10'),text=await addShape(ctx,t,'','H15');
 assert.equal(added.tree.shape,'ellipse');assert.equal(text.tree.text,'Harbor North');
 await change('diamond');await roundtrip('rect','diamond',name);assert.deepEqual((await current()).anchor,start.anchor);
 const points=async()=>JSON.stringify((await tree()).custom?.paths?.[0].points.map(p=>[p.x,p.y])??null);
 const open=async()=>{await focus();await click(tool('编辑顶点'));await wait('.sheet-vertex-editor')};
 await open();await drag('.sheet-vertex',23,20);await shot('xlsx-object-vertices-cancel');
 await esc();await t.gone(submit);assert.equal(await name(),'diamond');assert.equal(await points(),'null');
 await open();const p=t.button('顶点 2');
 const value=async()=>(await t.value(form+' textarea')).split('\n').map(l=>l.split(',').map(Number));
 const old=await value();await drag(p,-35,17);const next=await value();
 assert.notDeepEqual(next[1],old[1]);assert.deepEqual(next[0],old[0]);await shot('xlsx-object-vertices');
 await save();await roundtrip('null',JSON.stringify(next),points);
 await shot('xlsx-object-edited-vertices');
 await t.prove('U-L24',{old,next,inserted:[added.name,text.name]});
 await t.check(async()=>{
   assert.equal(await points(),JSON.stringify(next));assert.equal((await tree()).text,'Inspection panel');assert.deepEqual((await current()).anchor,start.anchor);
   assert.equal((await tree(text.name)).text,'Harbor North');assert.equal((await tree(added.name)).shape,'ellipse');
   return {next,text:text.tree.text};
 });
}
