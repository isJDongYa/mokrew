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
export {homeFixtures} from './check-xlsx-home-tools-desktop.mjs';

export async function checkRadioGroups(ctx) {
  const t=await homeTools(ctx,'radio-groups');
  const {click,tool,menu,wait,until,ui,evaluate,frame,grid,shot,preview,painted}=t;
  const controls=async()=>(await preview('workbench')).workbook.sheets[0].drawings?.filter(d=>d.control)??[];
  const object=d=>'.worksheet-drawing[data-drawing-kind=control][data-drawing-id='+JSON.stringify(d.id)+']';
  const items=new Map();
  const move=(type,x,y,buttons)=>ctx.call('Input.dispatchMouseEvent',{type,x,y,
    button:buttons||type==='mouseReleased'?'left':'none',buttons,clickCount:1});
  await t.select('C5');
  assert.equal((await controls()).length,0);
  async function place(key,dx,dy,box) {
    await click('.document-ribbon [data-office-tab=insert]');
    await click(tool('窗体控件'));
    await click(menu(box?'选项按钮':'分组框'));
    await wait(grid+'.is-placing-shape');
    const origin=box==='outside'||!box ? grid+' td[data-cell="G4"]' : object(items.get(box));
    const {x,y}=await evaluate('(()=>{const b='+ui(origin)+'.getBoundingClientRect();return {x:Math.floor(b.x+'+dx+'),y:Math.floor(b.y+'+dy+')}})()');
    if(box&&box!=='outside'){
      const hit=await evaluate('document.elementFromPoint('+x+','+y+').closest(".worksheet-drawing")?.dataset.drawingId');
      assert.equal(hit,items.get(box).id,'place directly inside the intended group');
    }
    const [w,h]=box?[134,32]:[236,166];
    await move('mouseMoved',x,y,0);await move('mousePressed',x,y,1);
    await move('mouseMoved',x+w,y+h,1);await frame();await move('mouseReleased',x+w,y+h,0);
    await until(async()=>(await controls()).length===items.size+1,'insert '+key);
    await painted();
    const added=(await controls()).at(-1);
    assert.equal(added.control.kind,box?'radio':'group');
    assert.equal(added.control.groupControlId,items.get(box)?.control.id,key);
    items.set(key,added);
    await wait(object(added));
  }
  await place('A',9,5);await place('B',284,5);
  for(const box of ['A','B']){
    await place(box+'1',18,37,box);await place(box+'2',18,96,box);
  }
  await place('U1',557,42,'outside');await place('U2',557,101,'outside');
  await click(grid+' td[data-cell="G3"]');
  const button=key=>object(items.get(key))+' input[type=radio]';
  const state=ds=>ds.filter(d=>d.control?.checked).map(d=>d.control.id);
  const verify=async(keys,step)=>{
    const expected=keys.map(k=>items.get(k).control.id);
    await until(async()=>JSON.stringify(state(await controls()))===JSON.stringify(expected),step);
    await painted();
    for(const [k,d] of items)if(d.control.kind==='radio')
      assert.equal(await evaluate(ui(button(k))+'.checked'),keys.includes(k),step+' '+k);
    await shot('xlsx-radio-'+step);
  };
  const select=async(k,keys,step)=>{await click(button(k));await verify(keys,step)};
  await verify([],'placed');
  await select('A1',['A1'],'first');
  await select('B1',['A1','B1'],'independent');
  await select('A2',['A2','B1'],'within-group');
  const {revision}=await t.status();
  await select('A2',['A2','B1'],'repeat');
  assert.equal((await t.status()).revision,revision,'already-selected choice does not create history');
  await t.history('撤销');await verify(['A1','B1'],'undo');
  await t.history('重做');await verify(['A2','B1'],'redo');
  await select('U1',['A2','B1','U1'],'outside');
  await select('U2',['A2','B1','U2'],'outside-switch');
  await click(object(items.get('A1'))+' .worksheet-native-control span');
  await click('.document-ribbon [role=tab][aria-label="表单控件"]');
  await click(tool('绑定返回值单元格'));
  const link='.form-popover [aria-label="返回值单元格"]';
  await wait(link);await ctx.valueOf(link,'H14');
  await click('.form-popover button[type=submit]');await ctx.waitForForm();
  const value=async()=>Number(await t.text(grid+' td[data-cell="H14"]'));
  await until(async()=>await value()===2,'bind to the selected radio index');
  await select('A1',['A1','B1','U2'],'linked');
  assert.equal(await value(),1);
  await t.select('H14');
  await ctx.call('Input.insertText',{text:'2'});await t.enter();
  await verify(['A2','B1','U2'],'from-cell');
  assert.equal(await value(),2);
  const all=(await controls()).map(d=>d.control.id);
  const remove=async(key,action)=>{
    const drawing=items.get(key),css=object(drawing),before=(await t.status()).revision;
    const point=await evaluate('(()=>{const b='+ui(css)+'.getBoundingClientRect();return {x:b.right-4,y:b.top+b.height/4}})()');
    await move('mouseMoved',point.x,point.y,0);
    await move('mousePressed',point.x,point.y,1);await move('mouseReleased',point.x,point.y,0);
    await wait(css+'.office-active-object');
    assert.ok(await evaluate('document.activeElement==='+ui(css)));
    assert.equal((await t.status()).revision,before,'selecting the frame keeps the linked value');
    if(action==='ribbon'){
      await click('.document-ribbon [role=tab][aria-label="表单控件"]');
      await click(tool('删除控件'));
    } else await t.key(action,action,action==='Delete'?46:8);
    const remaining=all.filter(id=>id!==drawing.control.id);
    const removed=async step=>{
      await until(async()=>(await controls()).length===remaining.length,'remove '+action);
      await painted();
      const ds=await controls();
      assert.deepEqual(ds.map(d=>d.control.id),remaining);
      const kept=key==='A1';
      const survivor=ds.find(d=>d.control.id===items.get(kept?'A2':'A1').control.id).control;
      assert.deepEqual([survivor.radioIndex,survivor.linkedCell,survivor.checked],[1,'$H$14',kept]);
      assert.deepEqual(state(ds),(kept?['A2','B1','U2']:['B1','U2']).map(k=>items.get(k).control.id));
      assert.equal(await value(),kept?1:0);
      assert.equal(await evaluate('!!'+ui(css)),false);
      await shot('xlsx-radio-'+action+'-'+step);
    };
    await removed('removed');
    await t.history('撤销');await verify(['A2','B1','U2'],action+'-undo');
    assert.equal(await value(),2);
    await t.history('重做');await removed('redo');
    await t.history('撤销');await verify(['A2','B1','U2'],action+'-restore');
    assert.equal(await value(),2);
  };
  await remove('A1','Delete');
  await remove('A2','ribbon');
  await t.finish(async native=>{
    const ds=native.drawings.filter(d=>d.control);
    assert.equal(ds.length,8);
    assert.deepEqual(state(ds),['A2','B1','U2'].map(k=>items.get(k).control.id));
    assert.equal(native.cells.find(c=>c.reference==='H14').content.value,2);
    await verify(['A2','B1','U2'],'reopened');
    return ds.map(({name,control,anchor})=>({name,control,anchor}));
  });
}
