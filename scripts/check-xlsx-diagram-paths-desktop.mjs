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
export const diagramFixtures=homeFixtures;
export const checkFlowchart=ctx=>diagram(ctx,'flowchart','流程图',['采集','计算']);
export const checkMindmap=ctx=>diagram(ctx,'mindmap','思维导图',['模型','索引']);
async function diagram(ctx,record,name,nodes) {
  const {status,click,select,type,tool,button,wait,gone,prove,roundtrip,read,preview,finish,until,shot,call,frame}=await homeTools(ctx,record);
  const shapes=async()=>(await preview('workbench')).workbook.sheets[0].drawings??[];
  const count=async()=>(await shapes()).length;
  const initial=await count();
  const panel='.sheet-diagram';
  const body=t=>panel+' '+button(t);
  const art=t=>'.worksheet-drawing[data-drawing-name='+JSON.stringify(t)+']';
  const original=await read();
  const check=[];
  const ref='C5';
  {
    await select(ref);await click('.document-ribbon [data-office-tab=insert]');
    const prior=await count(),rev=(await status()).revision;
    await click(tool(name));await click(body('添加节点'));await click(body('取消'));await gone(panel);
    assert.equal((await status()).revision,rev);
    await click(tool(name));
    for(const text of nodes){
      await click(body('添加节点'));await type(text);await wait(body(text));
    }
    await shot('diagram-'+ref+'-nodes');
    await click(body('插入'));await gone(panel);await roundtrip(prior,prior+3,count);
    const ids=[name+' · 连接线1',name+' 1',name+' 2'];
    const made=(await shapes()).slice(-3);
    console.log('Nodes',JSON.stringify(made.map(x=>[x.name,x.kind,x.tree?.text,x.tree?.storage,x.anchor])));
    assert.deepEqual(made.map(x=>x.name),ids);
    assert.deepEqual(made.slice(1).map(x=>x.tree?.text),nodes);
    const object=art(ids[2]);
    await wait(object);
    const from=await ctx.mousePoint(object),to={x:from.x+36,y:from.y+22};
    const event=async(type,point,buttons=0)=>{
      await call('Input.dispatchMouseEvent',{type,...point,button:type==='mouseMoved'&&!buttons?'none':'left',buttons,clickCount:1});
      await frame();
    };
    const anchor=async()=>JSON.stringify((await shapes()).find(x=>x.name===ids[2]).anchor);
    const old=await anchor();
    await event('mouseMoved',from);await event('mousePressed',from,1);await event('mouseMoved',to,1);
    await wait(object+'[data-drawing-drag]');await event('mouseReleased',to);
    await until(async()=>await anchor()!==old,'drag '+name);
    const moved=await anchor();await roundtrip(old,moved,anchor);
    assert.deepEqual((await shapes()).slice(-3,-1),made.slice(0,2));
    check.push({ids,moved,nodes});
  }
  assert.equal((await read()).C5.value,original.C5.value);
  await prove('X24',{check});await prove('U-D17',{check});
  await finish(async native=>{
    assert.equal(await count(),initial+3);
    for(const {ids,moved,nodes} of check){
      const parts=ids.map(name=>native.drawings.find(d=>d.name===name));
      console.log('Reopened',JSON.stringify(parts.map(x=>[x.name,x.kind,x.tree?.text,x.tree?.storage,x.anchor])));
      assert.deepEqual(parts.map(d=>d.tree.storage),['cxnSp','sp','sp']);
      assert.deepEqual(parts.slice(1).map(d=>d.tree?.text),nodes);
      assert.deepEqual(parts[2].anchor,JSON.parse(moved));
      for(const id of ids)await wait(art(id));
    }
    await shot('diagrams-reopened');
    return check;
  });
}
