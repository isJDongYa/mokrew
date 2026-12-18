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
  await prove('U-D30',{placements:dimensions.slice(3),values});
  await t.finish(async native=>{
    const saved=native.drawings.filter(item=>item.control);
    assert.deepEqual(saved.map(d=>d.control.kind),kinds);
    for(const [i,d] of saved.entries()){
      assert.equal(d.name,choices[i]);assert.deepEqual(d.anchor,dimensions[i].anchor);
      if(i>=3)assert.equal(i<5?Boolean(d.control.checked):Number(d.control.value),values[i-3].after);
    }
    await wait(field(3,'input'));
    assert.equal(await evaluate(ui(field(3,'input'))+'.checked'),true);
    await shot('xlsx-controls-reopened');
    return saved.map(({name,control,anchor})=>({name,control,anchor}));
  });
}
