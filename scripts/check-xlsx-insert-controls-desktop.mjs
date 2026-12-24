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

export async function checkInsertControls(ctx) {
  const t=await homeTools(ctx,'insert-controls');
  const {click,menu,tool,wait,esc,grid,until,ui,evaluate,frame,roundtrip,preview,shot,prove}=t;
  const tab='.document-ribbon [data-office-tab=insert]';
  const choices=['标签','分组框','按钮','复选框','选项按钮','列表框','组合框','滚动条','微调项'];
  const kinds=['label','group','button','checkbox','radio','list','combo','scroll','spin'];
  const targets=['H4','K4','N4','H9','K9','N9','H14','K14','N14'];
  const object=i=>'.worksheet-drawing[data-drawing-kind=control][data-drawing-name="'+choices[i]+'"]';
  const cell=i=>grid+' td[data-cell="'+targets[i]+'"]';
  const controls=async()=>(await preview('workbench')).workbook.sheets[0].drawings?.filter(d=>d.control)??[];
  const count=async()=>(await controls()).length;
  const show=async()=>{
    await click(tab);await click(tool('窗体控件'));await wait(menu('窗体属性'));
  };
  await t.select('C5');await show();
  const labels=await evaluate("Array.from(document.querySelectorAll('[role=menu] button'),b=>[b.ariaLabel,b.disabled])");
  assert.deepEqual(labels,[...choices.map(c=>[c,false]),['窗体属性',true]]);
  await shot('xlsx-controls-all-types');
  await click(menu('标签'));
  await wait(grid+'.is-placing-shape');await esc();await t.gone(grid+'.is-placing-shape');assert.equal(await count(),0);
  const dimensions=[];
  const move=(type,x,y,buttons)=>ctx.call('Input.dispatchMouseEvent',{type,x,y,button:buttons||type==='mouseReleased'?'left':'none',buttons,clickCount:1});
  for(const [i,name] of choices.entries()){
    await show();await click(menu(name));await wait(grid+'.is-placing-shape');
    await wait(cell(i));
    const {x,y}=await evaluate('(()=>{const b='+ui(cell(i))+'.getBoundingClientRect();return {x:Math.floor(b.left+9),y:Math.floor(b.top+5)}})()');
    const height=i===5?80:i===1?69:36,width=i===8?97:134;
    await move('mouseMoved',x,y,0);await move('mousePressed',x,y,1);
    await move('mouseMoved',x+width,y+height,1);await frame();
    if(!i)await shot('xlsx-controls-label-placement');
    await move('mouseReleased',x+width,y+height,0);
    await wait(object(i)+'.office-active-object');
    await wait(object(i)+' .worksheet-drawing-handle');
    const bounds=await evaluate('(()=>{const b='+ui(object(i))+'.getBoundingClientRect(),c='+ui(cell(i))+'.getBoundingClientRect();return {x:b.x-c.x,y:b.y-c.y,width:b.width,height:b.height,handles:'+ui(object(i))+'.querySelectorAll(".worksheet-drawing-handle").length}})()');
    console.log('Control markers',JSON.stringify((await controls())[i].anchor),await evaluate(ui(object(i))+'.style.cssText'));
    assert.ok(Math.abs(bounds.x-9)<3&&Math.abs(bounds.y-5)<3&&Math.abs(bounds.width-width)<3&&Math.abs(bounds.height-height)<3,JSON.stringify(bounds));
    assert.equal(bounds.handles,8);
    const control=(await controls())[i];
    assert.equal(control.control.kind,kinds[i]);assert.equal(control.name,name);
    dimensions.push({name,cell:targets[i],bounds,anchor:control.anchor});
    console.log('Placed',name,JSON.stringify(bounds));
    if(i===0){
      await show();await click(menu('窗体属性'));await wait('.form-popover [aria-label="控件标题"]');
      assert.equal(await t.value('.form-popover [aria-label="控件标题"]'),name);await esc();
    }
    if(i===2)await shot('xlsx-controls-label-group-button');
    await roundtrip(i,i+1,count);
    if(i===2){
      const button=object(i)+' button';
      const rev=(await t.status()).revision;
      await click(button);await wait(object(i)+'.office-active-object');
      assert.equal(await evaluate('document.activeElement==='+ui(object(i))),true);
      assert.equal((await t.status()).revision,rev);
      const current=async()=>JSON.stringify((await controls())[i].anchor);
      const original=await current();
      for(const resize of [false,true]){
        const before=await current();
        const target=object(i)+(resize?' .worksheet-drawing-handle[data-x=right][data-y=bottom]':'');
        const p=await evaluate('(()=>{const b='+ui(target)+'.getBoundingClientRect();return '+(resize?
          '{x:b.left+b.width/2,y:b.top+b.height/2}':'{x:b.right-3,y:b.top+b.height/4}')+'})()');
        await move('mouseMoved',p.x,p.y,0);await move('mousePressed',p.x,p.y,1);
        await move('mouseMoved',p.x+19,p.y+13,1);await frame();await move('mouseReleased',p.x+19,p.y+13,0);
        await until(async()=>await current()!==before,'move button frame');
        await t.painted();
        const next=await current();
        const prior=JSON.parse(before),after=JSON.parse(next);
        if(resize)assert.deepEqual(after.from,prior.from);else assert.notDeepEqual(after.from,prior.from);
        assert.notDeepEqual(after.to,prior.to);
        await roundtrip(before,next,current);
        if(!resize){await click(button);await wait(object(i)+'.office-active-object')}
      }
      for(let n=0;n<2;n++){
        const before=await current();
        await t.history('撤销');await until(async()=>await current()!==before,'restore button frame');await t.painted();
      }
      assert.equal(await current(),original);
    }
  }
  await prove('U-D28',{labels,cancelledBeforeDrag:true,activeCaption:'标签'});
  await prove('U-D29',{placements:dimensions.slice(0,3)});
  const field=(i,type)=>object(i)+' '+type;
  const set=async(i,value,after)=>{
    const state=async()=>{
      const item=(await controls())[i].control;
      return i<5?Boolean(item.checked):Number(item.value);
    };
    const before=await state();
    if(i<5)await click(field(i,'input'));
    else if(i<7){
      const sel=field(i,'select');
      await wait(sel);await ctx.valueOf(sel,String(value));
    }else if(i===7)await click(field(i,'input'));
    else{await click(field(i,'input'));await t.type(String(value));await t.enter()}
    await until(async()=>before!==await state(),'change '+choices[i]);
    const next=await state();
    if(after!==undefined)assert.equal(next,after);
    await roundtrip(before,next,state);
    return {name:choices[i],before,after:next};
  };
  const values=[];
  for(let i=3;i<=8;i++){
    values.push(await set(i,i===8?47:2,i<5?true:i<7?2:i===8?47:undefined));
    console.log('Value',JSON.stringify(values.at(-1)));
  }
  await shot('xlsx-controls-all-values');
  // A drag or a cell edit can set an integer between two arrow increments.
  const increments=[];
  for (const i of [7,8]) {
    const pane='.office-workspace > .worksheet-task-pane[data-pane=selection]';
    const input=field(i,'input');
    const read=async()=>{
      const {value,min,max,step,disabled}=(await controls())[i].control;
      return [value,min,max,step,Boolean(disabled),Number(await t.value(input))];
    };
    const original=await read();
    await click('.document-ribbon [data-office-tab=home]');
    await click(tool('查找与选择'));await click(menu('选择窗格'));await wait(pane);
    await click(pane+' '+t.button(choices[i]));await wait(object(i)+'.office-active-object');
    await click(pane+' '+t.button('关闭任务窗格'));await t.gone(pane);
    await click('.document-ribbon [role=tab][aria-label="表单控件"]');await click(tool('控件属性'));
    for (const [label,value] of [['最小值',2],['最大值',14],['步长',2],['当前值',9]]) {
      const control='.form-popover [aria-label="'+label+'"]';
      await wait(control);await ctx.valueOf(control,String(value));
    }
    await click('.form-popover button[type=submit]');await ctx.waitForForm();await t.painted();
    const at=async value=>assert.deepEqual(await read(),[value,2,14,2,false,value]);
    await at(9);
    const {x,y}=await evaluate('(()=>{const r='+ui(input)+'.getBoundingClientRect();return {x:r.x+r.width*'+(i===7?'7/12':'0.25')+',y:r.y+r.height/2}})()');
    await move('mouseMoved',x,y,0);await move('mousePressed',x,y,1);await move('mouseReleased',x,y,0);
    await frame();await at(9);
    assert.equal(await evaluate('document.activeElement==='+ui(input)),true);
    if(i===8){
      // A rejected number must not become the origin of the next arrow step.
      const before=await t.status();
      await t.type('19');await t.enter();
      await until(()=>evaluate('document.body.innerText.includes("控件的数值或范围无效")'),'spinner rejects the out-of-range value');
      await at(9);
      await t.key('Tab','Tab',9);await frame();await at(9);
      assert.notEqual(await evaluate('document.activeElement==='+ui(input)),true);
      const rejected=await t.status();
      for(const key of ['revision','cursor','dirty'])assert.equal(rejected[key],before[key]);
      await shot('xlsx-control-spin-rejected');
      await click(input);await t.key('ArrowDown','ArrowDown',40);await t.enter();
      await roundtrip(9,7,async()=>Number((await controls())[i].control.value));
      await at(7);
      await t.history('撤销');await until(async()=>Number((await controls())[i].control.value)===9,'restore before arrow-up');
      await t.painted();await at(9);await click(input);
    }
    // Two consecutive gestures must survive both the in-flight write and
    // the grid remount. Do not refocus or wait for paint between them.
    const [key,number]=i===7?['ArrowRight',39]:['ArrowUp',38];
    const initial=await t.status();
    for(let step=0;step<2;step++){
      for(const type of ['keyDown','keyUp'])await ctx.call('Input.dispatchKeyEvent',{type,key,code:key,windowsVirtualKeyCode:number});
    }
    await until(async()=>Number((await controls())[i].control.value)===13,'two increments');
    await t.painted();await at(13);
    assert.equal((await t.status()).revision,initial.revision+2);
    assert.equal(await evaluate('document.activeElement==='+ui(input)),true);
    await shot('xlsx-control-repeat-'+kinds[i]);
    for(const expected of [11,9]){
      await t.history('撤销');await until(async()=>Number((await controls())[i].control.value)===expected,'undo increment '+expected);
      await t.painted();await at(expected);
    }
    await move('mouseMoved',x,y,0);await move('mousePressed',x,y,1);await move('mouseReleased',x,y,0);
    await frame();await at(9);
    await t.key(key,key,number);
    await roundtrip(9,11,async()=>Number((await controls())[i].control.value));
    await at(11);increments.push({name:choices[i],before:9,step:2,after:11});
    await shot('xlsx-control-increment-'+kinds[i]);
    await t.history('撤销');await until(async()=>Number((await controls())[i].control.value)===9,'restore increment');
    await t.painted();await at(9);
    await t.history('撤销');await until(async()=>Number((await controls())[i].control.step)===original[3],'restore control');
    await t.painted();assert.deepEqual(await read(),original);
  }
  // Restore the first visible choice when the drawing layer actually mounts.
  const listInput=field(5,'select');
  const listState=async()=>{
    const c=(await controls())[5].control;
    const rendered=await evaluate('(()=>{const el='+ui(listInput)+',r=el.getBoundingClientRect();return {selected:el.selectedIndex+1,visible:[...el.options].flatMap((o,i)=>{const b=o.getBoundingClientRect(),y=b.top+b.height/2;return y>=r.top&&y<r.bottom?[i+1]:[]})}})()');
    assert.equal(rendered.selected,c.value);
    return {top:c.scrollPosition,selected:c.value,visible:rendered.visible};
  };
  const beforeList=await listState();
  const pane='.office-workspace > .worksheet-task-pane[data-pane=selection]';
  await click('.document-ribbon [data-office-tab=home]');
  await click(tool('查找与选择'));await click(menu('选择窗格'));await wait(pane);
  await click(pane+' '+t.button(choices[5]));await wait(object(5)+'.office-active-object');
  await click(pane+' '+t.button('关闭任务窗格'));await t.gone(pane);
  await click('.document-ribbon [role=tab][aria-label="表单控件"]');await click(tool('控件属性'));
  const countries=['North','Same','East','West','Bay','Same','Lake','South'];
  await ctx.valueOf('.form-popover [aria-label="列表项（每行一项）"]',countries.join('\n'));
  await ctx.valueOf('.form-popover [aria-label="选中项序号"]','8');
  await click('.form-popover button[type=submit]');await ctx.waitForForm();
  await roundtrip(2,8,async()=>(await controls())[5].control.items.length);
  const lastChoice=await listState();
  assert.equal(lastChoice.top,4);assert.equal(lastChoice.selected,8);
  assert.ok(lastChoice.visible.includes(8)&&!lastChoice.visible.includes(1),JSON.stringify(lastChoice));
  await shot('xlsx-control-list-last');
  await t.history('撤销');await t.painted();
  assert.deepEqual(await listState(),beforeList);
  // Use a second track so the horizontal case is still present after reopening.
  const track=grid+' .worksheet-native-control input[type=range][aria-orientation=vertical]';
  await show();await click(menu(choices[7]));await wait(grid+'.is-placing-shape');
  const origin=grid+' td[data-cell="F4"]';
  await wait(origin);
  const {x,y}=await evaluate('(()=>{const r='+ui(origin)+'.getBoundingClientRect();return {x:r.left+5,y:r.top+4}})()');
  await move('mouseMoved',x,y,0);await move('mousePressed',x,y,1);
  await move('mouseMoved',x+36,y+148,1);await frame();await move('mouseReleased',x+36,y+148,0);
  await roundtrip(9,10,count);
  await wait(track);
  const value=async()=>(await controls())[9].control.value;
  assert.equal(await value(),0);
  const point=async end=>evaluate('(()=>{const r='+ui(track)+'.getBoundingClientRect();return {x:r.left+r.width/2,y:'+(end?'r.bottom-5':'r.top+6')+'}})()');
  const start=await point(false),end=await point(true);
  assert.ok(end.y-start.y>100);
  await move('mouseMoved',start.x,start.y,0);await move('mousePressed',start.x,start.y,1);
  await move('mouseReleased',start.x,start.y,0);await frame();
  assert.equal(await evaluate('document.activeElement==='+ui(track)),true);
  await t.key('ArrowDown','ArrowDown',40);
  await roundtrip(0,1,value);
  await move('mouseMoved',start.x,start.y,0);await move('mousePressed',start.x,start.y,1);
  await move('mouseMoved',end.x,end.y,1);await frame();await move('mouseReleased',end.x,end.y,0);
  await roundtrip(1,100,value);
  await shot('xlsx-control-vertical-drag');
  await prove('U-D30',{placements:dimensions.slice(3),values,increments,lastChoice,vertical:{start,end,down:1,drag:await value()}});
  const inlineCell=grid+' td[data-cell="H20"]';
  const inline=inlineCell+' input[type=checkbox]';
  const state=async()=>{
    if(!await t.shown(inline))return 'absent';
    const result=await evaluate('(()=>{const el='+ui(inline)+';return el.disabled?"disabled":el.indeterminate?"mixed":el.checked?"yes":"no"})()');
    return result;
  };
  await t.select('H20');
  await click(tab);await click(tool('单元格复选框'));await roundtrip('absent','no',state);
  await click(inline);await roundtrip('no','yes',state);
  await t.select('H20');await t.key(' ','Space',32);
  await roundtrip('yes','no',state);
  await click(tab);await click(tool('移除单元格复选框'));await roundtrip('no','absent',state);
  assert.equal(await t.text(inlineCell),'FALSE');
  await t.history('撤销');await until(async()=>await state()==='no','restore in-cell control');await t.painted();
  await click(inline);await roundtrip('no','yes',state);
  assert.equal(await count(),10);
  await shot('xlsx-in-cell-checkbox');
  await prove('inCellCheckbox',{ref:'H20',after:await state(),valueAfterRemoval:false,drawings:await count()});
  await t.finish(async native=>{
    const saved=native.drawings.filter(item=>item.control);
    assert.deepEqual(saved.map(d=>d.control.kind),[...kinds,'scroll']);
    const last=saved[9].control;
    assert.deepEqual([saved[7].control.horizontal,last.horizontal,last.value],[true,false,100]);
    await wait(track);
    assert.equal(await t.value(track),'100');
    assert.equal(await evaluate('getComputedStyle('+ui(track)+').writingMode'),'vertical-lr');
    for(const [i,d] of saved.slice(0,kinds.length).entries()){
      assert.equal(d.name,choices[i]);assert.deepEqual(d.anchor,dimensions[i].anchor);
      if(i>=3)assert.equal(i<5?Boolean(d.control.checked):Number(d.control.value),values[i-3].after);
    }
    await wait(field(3,'input'));
    assert.equal(await evaluate(ui(field(3,'input'))+'.checked'),true);
    await wait(inline);
    assert.equal(await state(),'disabled');
    assert.equal(await evaluate(ui(inline)+'.checked'),true);
    assert.equal(native.cellPresentations.get('H20').resolvedStyle.cellControl.kind,'checkbox');
    assert.equal(native.cells.find(c=>c.reference==='H20').content.value,true);
    await shot('xlsx-controls-reopened');
    return saved.map(({name,control,anchor})=>({name,control,anchor}));
  });
}
