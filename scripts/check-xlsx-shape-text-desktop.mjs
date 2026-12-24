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
import {homeFixtures,homeTools} from './check-xlsx-home-tools-desktop.mjs';
export const shapeTextFixtures=homeFixtures;
const draw=t=>'.worksheet-drawing[data-drawing-name='+JSON.stringify(t)+']';
const tab=t=>'.document-ribbon [role=tab][aria-label='+JSON.stringify(t)+']';
export async function checkShapeText(ctx){
  const {read,status,preview,click,wait,gone,menu,tool,button,grid,shot,prove,esc,finish,roundtrip,call,enter,type,shown,ui,evaluate,select,until}=await homeTools(ctx,'shape-text');
  const items=async()=>(await preview('workbench')).workbook.sheets[0].drawings??[];
  const model=async name=>(await items()).find(d=>d.name===name)?.tree;
  const count=async()=>(await items()).length;
  const submit='.form-popover button[type=submit]',entry='.form-popover textarea';
  const event=async(type,point,buttons=0,clickCount=1)=>call('Input.dispatchMouseEvent',{type,...point,buttons,button:type==='mouseMoved'?'none':'left',clickCount});
  await click(tab('插入'));
  const rev=(await status()).revision;
  await click(tool('形状'));
  const gallery='.sheet-shape-gallery';
  await wait(gallery);
  const groups=await evaluate('Array.from(document.querySelectorAll(".sheet-shape-gallery > strong"),n=>n.innerText)');
  assert.deepEqual(groups.slice(0,4),['预设','线条','矩形','基本形状']);
  await shot('shape-gallery');
  await click(gallery+' [data-preset=roundRect]');await wait(grid+'.is-placing-shape');await esc();
  assert.equal((await status()).revision,rev);
  const boxes=[];
  for(const [direction,label,text,cell] of [['横向文本框','文本框','标签甲','G4'],['竖向文本框','竖排文本框','标签乙','J12']]){
    const size=await count();
    await click(tab('插入'));await click(tool('文本框'));
    await wait(menu('横向文本框'));await wait(menu('竖向文本框'));await shot('textbox-'+cell);
    await click(menu(direction));await wait(grid+'.is-placing-shape');
    const start=await ctx.mousePoint(grid+' td[data-cell='+cell+']');
    const delta=direction==='横向文本框'?{x:194,y:60}:{x:66,y:140};
    const end={x:start.x+delta.x,y:start.y+delta.y};
    await event('mousePressed',start,1);await event('mouseMoved',end,1);await wait('.sheet-shape-placement');await event('mouseReleased',end);
    await wait(entry);await ctx.valueOf(entry,text);await click(submit);
    await roundtrip(size,size+1,count);
    const item=(await items()).find(d=>d.name===label);
    assert.ok(item);assert.equal(item.tree.text,text);assert.equal(Boolean(item.tree.vertical),direction==='竖向文本框');
    // The pointer uses screen CSS pixels. An anchor uses unscaled worksheet
    // units. Check the rendered endpoints independently of the stored size.
    const measured=await evaluate(`(() => {
      const td=${ui(grid+' td[data-cell='+cell+']')},style=getComputedStyle(td);
      const scale=Number(style.getPropertyValue('--sheet-axis-zoom')||1)*Number(style.getPropertyValue('--worksheet-grid-density')||1);
      const b=${ui(draw(label))}.getBoundingClientRect();
      return {scale,x:b.left,y:b.top,right:b.right,bottom:b.bottom};
    })()`);
    assert.ok(measured.scale>0);
    assert.ok(Math.abs(item.anchor.width*measured.scale-delta.x)<=1&&Math.abs(item.anchor.height*measured.scale-delta.y)<=1,JSON.stringify({measured,delta,anchor:item.anchor}));
    assert.ok(Math.abs(measured.x-start.x)<=1&&Math.abs(measured.y-start.y)<=1&&Math.abs(measured.right-end.x)<=1&&Math.abs(measured.bottom-end.y)<=1,JSON.stringify({measured,start,end}));
    const visual=draw(label)+' .sheet-drawing-text-box';
    await wait(visual);
    assert.equal(await evaluate('getComputedStyle('+ui(visual)+').writingMode'),direction==='竖向文本框'?'vertical-rl':'horizontal-tb');
    boxes.push({label,text,screen:measured,anchor:item.anchor,vertical:Boolean(item.tree.vertical)});
  }
  await prove('U-D13',{groups,boxes});await prove('U-D16',{boxes});
  const box=draw('文本框'),editor=box+' textarea.sheet-shape-edit';
  const content=async()=>(await model('文本框')).text;
  await click(box);
  await wait(tab('绘图工具')+'[aria-selected=true]');await wait(tab('文本工具'));
  await shot('shape-frame-focus');
  const frameRevision=(await status()).revision;
  const start=await ctx.mousePoint(box);
  for(const k of [1,2]){
    await event('mousePressed',start,1,k);await event('mouseReleased',start,0,k);
  }
  await wait(editor);await wait(tab('文本工具')+'[aria-selected=true]');await wait(tab('绘图工具'));
  await until(()=>evaluate('document.activeElement==='+ui(editor)),'shape text focus');
  await shot('shape-edit-focus');await type('保持原状');await esc();
  await gone(editor);await wait(tab('绘图工具')+'[aria-selected=true]');
  await until(()=>evaluate('document.activeElement==='+ui(box)),'shape outline focus restored');
  assert.equal((await status()).revision,frameRevision);assert.equal(await content(),'标签甲');
  await prove('U-L22',{tabs:['绘图工具','文本工具','绘图工具'],frameRevision,afterCancel:await content()});
  for(const k of [1,2]){
    await event('mousePressed',start,1,k);await event('mouseReleased',start,0,k);
  }
  await wait(editor);await wait(tab('文本工具')+'[aria-selected=true]');
  await type('再次编辑');await enter();await gone(editor);
  await roundtrip('标签甲','再次编辑',content);
  await ctx.hit('choose text frame',box);
  if(!await shown(tool('对象字号')))await click(tab('文本工具'));
  const size=async()=>(await model('文本框')).paragraphs[0].runs[0].fontSize??0;
  const old=await size();
  await click(tool('对象字号'));await wait('.sheet-format-list input');await type('24');await enter();
  await roundtrip(old,24,size);
  await shot('textbox-24');
  await ctx.hit('choose frame typeface',box);
  if(!await shown(tool('对象字体')))await click(tab('文本工具'));
  const font=async()=>(await model('文本框')).paragraphs[0].runs[0].fontFamily??'';
  const oldFont=await font();
  await click(tool('对象字体'));await wait('.sheet-format-list input');await type('Courier New');await enter();
  await roundtrip(oldFont,'Courier New',font);
  await prove('U-L26',{old,oldFont,now:await size(),newFont:await font()});
  await select('H7:I8');await click(tab('开始'));
  const label='转换与批量填写';
  const reachable=selector=>evaluate('Boolean('+ui(selector)+'?.getClientRects().length && !'+ui(selector)+'?.closest("[inert]"))');
  if(await reachable(tool(label)))await click(tool(label));
  else{
    const group='.office-group-trigger[aria-label="编辑"]:not([hidden])';
    if(await reachable(group))await click(group);
    else{await click('.office-group-overflow:not([hidden])');await click(menu('编辑'))}
    await click('.office-group-popup '+button(label));
  }
  const refs=['H7','I7','H8','I8'];
  const values=async()=>{const cells=await read();return refs.map(k=>cells[k]?.value??'').join(',')};
  const prior=await values();
  await ctx.hit('open text insertion','[role=menuitem][aria-label="批量插入文字"]');
  await shot('insert-text');await wait(entry);await ctx.valueOf(entry,'复核');await click(submit);
  await roundtrip(prior,'复核,复核,复核,复核',values);
  await prove('X15',{old,content:await content(),size:await size(),cells:await values()});
  await finish(async native=>{
    assert.equal(await font(),'Courier New');assert.equal(await content(),'再次编辑');assert.equal(await size(),24);
    assert.equal(await values(),'复核,复核,复核,复核');
    const vertical=native.drawings.find(d=>d.name==='竖排文本框');
    assert.equal(vertical.tree.text,'标签乙');assert.equal(vertical.tree.vertical,true);
    await until(()=>evaluate('Boolean('+ui(draw('竖排文本框'))+')'),'vertical on reopen');await shot('textbox-reopened');
    return {boxes,font:await font(),size:await size(),text:await content(),cells:await values()};
  });
}
