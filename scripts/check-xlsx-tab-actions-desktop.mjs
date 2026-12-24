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
import { sheetOutlineColor } from './xlsx-edit-mode.mjs';
export const tabFixtures=[...homeFixtures,'xlsx-12-criteria-and-products.xlsx'];
const add='.worksheet-new-tab',strip='.worksheet-tabs',dialog='.sheet-tab-dialog[open]';
const tab=name=>strip+' .worksheet-tab[aria-label='+JSON.stringify(name)+']';
const active=name=>tab(name)+'[aria-selected=true]';
const renameInput='.worksheet-tab-name';
const feedback='.worksheet-entry-status';
const primary='.worksheet-tab-navigation:not(.worksheet-tab-list)';
const splitter='.worksheet-tab-separator',rail='.worksheet-tab-scrollbar';
async function setup(ctx,id,sample=0){
  const t=await homeTools(ctx,id,tabFixtures[sample]);
  const {click,ui,call,evaluate,wait,frame,preview,menu,tool,until,painted}=t;
  const all=async()=>(await preview('workbench')).workbook.sheets;
  const order=async()=>(await all()).map(x=>x.name).join('|');
  const pop=async(name,button='left',modifiers=0,clicks=1)=>{
    await wait(name);await frame();
    const point=await ctx.mousePoint(name);
    for(let n=1;n<=clicks;n++){
      await call('Input.dispatchMouseEvent',{type:'mousePressed',...point,button,buttons:button==='right'?2:1,modifiers,clickCount:n});
      await call('Input.dispatchMouseEvent',{type:'mouseReleased',...point,button,buttons:0,modifiers,clickCount:n});
    }
    await frame();
  };
  const tabMenu=async name=>{
    if(name)await pop(tab(name),'right');else await click(tool('工作表'));
    await wait(menu('新建工作表'));
    return evaluate('Array.from('+ui(menu('新建工作表'))+'.closest("[role=menu]").querySelectorAll("button"),b=>b.ariaLabel)');
  };
  const create=async(name='Sheet1')=>{
    await click(add);await wait(active(name));await painted();
    await until(async()=> (await order()).split('|').includes(name),'create '+name);
  };
  const measure=sel=>evaluate('(()=>{const n='+ui(sel)+',c=getComputedStyle(n),b=n.getBoundingClientRect();return {x:b.x,right:b.right,width:b.width,height:b.height,color:c.color,background:c.backgroundColor,font:c.fontSize}})()');
  const cell=async(name,ref='A1')=>{
    const sheet=(await all()).find(x=>x.name===name);
    if(!sheet)return;
    const result=await t.read({sheet:sheet.id});
    return String(result[ref]?.value??'');
  };
  return {...t,all,order,pop,tabMenu,create,measure,cell};
}

export async function checkTabEssentials(ctx){
  const {select,wait,gone,click,shot,roundtrip,prove,create,order,evaluate,ui,field,bar,value,grid,until,pop,text,measure,button,status,finish,cell}=await setup(ctx,'tab-essentials');
  await select('C5');assert.equal(await value(bar),'17.6');
  await create();
  const focus=async()=>evaluate('({node:document.activeElement?.className,grid:!!document.activeElement?.closest(".worksheet-grid"),cell:'+ui(grid+' td.worksheet-active-cell')+'?.dataset.cell})');
  const initial=await focus();
  assert.equal(initial.cell,'A1');assert.equal(await value(field),'A1');
  assert.ok(initial.grid||/worksheet-cell-input/u.test(initial.node));
  await shot('tab-created');
  await prove('U-P04',{initial,order:await order()});
  for(const type of ['keyDown','keyUp'])await ctx.call('Input.dispatchKeyEvent',{type,key:'z',code:'KeyZ',windowsVirtualKeyCode:90,modifiers:4});
  await until(async()=>await order()==='Review','undo insertion with Cmd+Z');
  await wait(active('Review'));await until(async()=>await value(field)==='C5','return to Review C5');
  const afterUndo={name:await order(),ref:await value(field)};
  await shot('tab-undo');
  await click('.office-quick-actions '+button('重做'));await wait(active('Sheet1'));
  await until(async()=>await order()==='Review|Sheet1','redo insertion');
  await prove('U-P05',{afterUndo,afterRedo:await order()});
  const revision=(await status()).revision;
  await pop(tab('Sheet1'),'left',0,2);await wait(renameInput);
  const selected=await evaluate('(()=>{const i='+ui(renameInput)+';return [i.value,i.selectionStart,i.selectionEnd,i===document.activeElement]})()');
  assert.deepEqual(selected,['Sheet1',0,6,true]);
  const style=await measure(renameInput);
  assert.equal(style.background,'rgb(255, 255, 255)');
  assert.equal(await text(feedback),'编辑状态');
  await shot('tab-rename');
  const rejected=[];
  for(const [name,caption] of [['Review','工作表名称重复'],['A/B','工作表名称无效']]){
    await ctx.pressEnter(renameInput,name);
    const message=dialog+'[aria-label="'+caption+'"]';
    await wait(message);
    const reason=await text(message);
    if(name==='A/B')assert.match(reason,/不能为空.*31.*单引号/u);
    else assert.match(reason,/Review/u);
    await shot('tab-invalid-'+rejected.length);
    await click(message+' '+button('确定'));await gone(message);
    await until(()=>evaluate(ui(renameInput)+'===document.activeElement'),'resume editing the worksheet name');
    assert.equal((await status()).revision,revision);
    assert.equal(await order(),'Review|Sheet1');
    rejected.push({name,reason});
  }
  await prove('U-P07',{rejected});
  await click(renameInput);
  await evaluate(ui(renameInput)+'.select()');await ctx.call('Input.insertText',{text:'Measure'});
  for(const type of ['keyDown','keyUp'])await ctx.call('Input.dispatchKeyEvent',{type,key:'Enter',code:'Enter',windowsVirtualKeyCode:13});
  await shot('after-name');
  await gone(renameInput);await roundtrip('Review|Sheet1','Review|Measure',order);
  await wait(active('Measure'));
  assert.equal(await text(feedback),'就绪');
  await prove('U-P06',{selected,style,name:'Measure'});
  await prove('U-P23',{during:'编辑状态',after:await text(feedback)});
  await finish(async()=>{
    assert.equal(await order(),'Review|Measure');assert.equal(await cell('Review','C5'),'17.6');
    return {order:await order(),C5:await cell('Review','C5')};
  });
}

export async function checkTabMenus(ctx){
  const {create,wait,select,shot,until,click,bar,value,status,gone,menu,button,esc,order,cell,all,evaluate,ui,tabMenu,roundtrip,prove,finish,painted}=await setup(ctx,'tab-menus');
  const ribbon=await tabMenu();
  assert.deepEqual(ribbon.slice(0,10),['新建工作表','删除工作表','创建副本','移动或复制工作表…','重命名','保护工作表','工作表标签颜色','标签字号','隐藏工作表','取消隐藏']);
  const disabled=label=>evaluate(ui(menu(label))+'.disabled');
  assert.equal(await disabled('删除工作表'),true);assert.equal(await disabled('隐藏工作表'),true);
  await shot('sheet-dropdown');await esc();
  await create();
  await select('A1');await ctx.pressEnter(bar,'481');
  await until(async()=>await cell('Sheet1')==='481','write new sheet');await painted();
  await click(tab('Review'));await wait(active('Review'));await select('H4');
  const context=await tabMenu('Sheet1');
  assert.deepEqual(context.slice(0,4),['新建工作表','删除工作表','移动或复制工作表…','创建副本']);
  assert.equal(await disabled('取消隐藏'),true);
  await shot('tab-context');
  await prove('U-C43',{ribbon});await prove('U-P08',{context});
  await click(menu('隐藏工作表'));
  const hidden=async()=>Boolean((await all()).find(x=>x.name==='Sheet1')?.state==='hidden');
  await roundtrip(false,true,hidden);await gone(tab('Sheet1'));
  await tabMenu('Review');assert.equal(await disabled('隐藏工作表'),true);
  await click(menu('取消隐藏'));await click(menu('Sheet1'));
  await roundtrip(true,false,hidden);await wait(tab('Sheet1'));
  await prove('U-P11',{before:'visible',whileHidden:'hidden',after:await hidden()});
  const before=(await status()).revision;
  for(const action of ['取消','删除']){
    await tabMenu('Sheet1');await click(menu('删除工作表'));
    await wait(dialog);
    assert.equal(await evaluate(ui(dialog)+'.textContent.includes("Sheet1")'),true);
    assert.equal((await status()).revision,before);
    if(action==='取消')await shot('tab-delete');
    await click(dialog+' '+button(action));await gone(dialog);
    if(action==='取消'){
      assert.equal(await cell('Sheet1'),'481');assert.equal((await status()).revision,before);
    }
  }
  await roundtrip('481',undefined,()=>cell('Sheet1'));
  await prove('U-P12',{before,after:(await status()).revision,order:await order()});
  await finish(async()=>{
    assert.equal(await order(),'Review');assert.equal(await cell('Review','C5'),'17.6');
    return {order:await order(),C5:await cell('Review','C5')};
  });
}

export async function checkTabDisplay(ctx){
  const {create,measure,tabMenu,menu,button,click,wait,gone,pop,esc,shot,all,roundtrip,prove,finish,evaluate,ui,until,order,status}=await setup(ctx,'tab-display');
  const palette='.sheet-tab-palette[role=dialog]';
  const color=async()=>(await all()).find(s=>s.name==='Sheet1')?.tabColorRgb??'';
  await create();
  const open=async()=>{
    await tabMenu('Sheet1');await click(menu('工作表标签颜色'));await wait(palette);
  };
  await open();
  const swatches=await evaluate('Array.from('+ui(palette)+'.querySelectorAll("[role=group]"),s=>[s.ariaLabel,s.children.length])');
  assert.deepEqual(swatches,[['主题色',10],['标准色',10]]);
  await shot('tab-colors');
  const theme=palette+' [aria-label="主题色"] button:nth-child(5)';
  const first='FF'+(await evaluate(ui(theme)+'.ariaLabel')).slice(1);
  await click(theme);await roundtrip('',first,color);
  await open();await click(palette+' [aria-label="标准色"] '+button('#0070C0'));
  await roundtrip(first,'FF0070C0',color);
  await open();await click(palette+' '+button('无填充颜色'));
  await roundtrip('FF0070C0','',color);
  await open();await click(palette+' '+button('其他颜色…'));
  await wait('.form-popover input[aria-label="标签颜色"]');
  await ctx.valueOf('.form-popover input[aria-label="标签颜色"]','#087f77');
  await click('.form-popover button[type=submit]');await roundtrip('','FF087F77',color);
  await until(()=>evaluate(ui(tab('Sheet1'))+'.style.getPropertyValue("--sheet-tab-color").toUpperCase()==="#087F77"'),'custom tab color');
  await prove('U-P13',{swatches,first,standard:'FF0070C0',cleared:true,custom:await color()});
  const rev=(await status()).revision,levels=[];
  const showSize=async()=>{
    await tabMenu('Review');await click(menu('标签字号'));await wait(menu('100%'));
    return evaluate('Array.from('+ui(menu('100%'))+'.closest("[role=menu]").querySelectorAll("button"),b=>[b.ariaLabel,b.ariaChecked])');
  };
  let previous=100;
  for(const n of [150,200,300,100]){
    const choices=await showSize();
    assert.deepEqual(choices.map(r=>r[0]),['100%','150%','200%','300%']);
    assert.deepEqual(choices.filter(r=>r[1]==='true').map(r=>r[0]),[previous+'%']);
    await click(menu(n+'%'));
    const tabSize=await measure(tab('Review'));
    assert.equal(tabSize.font,(12*n/100)+'px');
    levels.push({n,font:tabSize.font,height:tabSize.height});
    await shot('tab-scale-'+n);previous=n;
  }
  assert.ok(levels[2].height>levels[1].height&&levels[1].height>levels[0].height&&levels[0].height>levels[3].height);
  assert.equal((await status()).revision,rev);
  await prove('U-P14',{levels});
  await click(tab('Review'));await wait(active('Review'));
  await pop(tab('Sheet1'),'left',8);
  const grouped=async()=>evaluate('document.querySelectorAll(".worksheet-tab[data-grouped]").length');
  await until(async()=>await grouped()===2,'two grouped sheets');
  await until(async()=>(await measure(strip+' .worksheet-tab[aria-selected=true]')).background==='rgb(255, 255, 255)'&&
    (await measure(strip+' .worksheet-tab[aria-selected=false]')).background==='rgb(255, 255, 255)','both group backgrounds');
  const selected=await measure(strip+' .worksheet-tab[aria-selected=true]');
  const other=await measure(strip+' .worksheet-tab[aria-selected=false]');
  assert.equal(selected.background,'rgb(255, 255, 255)');assert.equal(other.background,selected.background);
  assert.equal(selected.color,await sheetOutlineColor(evaluate));assert.notEqual(other.color,selected.color);
  await shot('group-members');await pop(tab('Review'),'left',4);
  await until(async()=>await grouped()===0,'unselect sheet group');
  assert.equal((await status()).revision,rev);
  await prove('U-P15',{selected,other,after:await grouped()});
  await finish(async()=>{
    assert.equal(await order(),'Review|Sheet1');assert.equal(await color(),'FF087F77');
    assert.equal((await measure(tab('Review'))).font,'12px');
    return {order:await order(),custom:await color(),font:(await measure(tab('Review'))).font};
  });
}

export async function checkTabPositions(ctx){
  const {select,shot,pop,order,measure,create,tabMenu,menu,click,wait,gone,ui,evaluate,button,roundtrip,prove,cell,finish,call,frame,until,bar}=await setup(ctx,'tab-positions');
  const review=await measure(tab('Review'));
  const plus=await measure(add);
  assert.ok(Math.abs(plus.x-review.right)<1.5);
  assert.equal(review.background,'rgb(255, 255, 255)');assert.equal(review.color,await sheetOutlineColor(evaluate));
  await shot('one-sheet');
  await create();await select('A1');await ctx.pressEnter(bar,'917');
  await until(async()=>await cell('Sheet1')==='917','draft value entered');
  await wait(active('Sheet1'));
  const transfer=async(index,copy,before,after)=>{
    await tabMenu('Sheet1');await click(menu('移动或复制工作表…'));await wait(dialog);
    const list=dialog+' select[aria-label="下列工作表之前"]';
    const books=dialog+' select[aria-label=工作簿]';
    const names=await evaluate('Array.from('+ui(list)+'.options,o=>o.text)');
    assert.deepEqual(names,[...before.split('|'),'移至最后']);
    const check=dialog+' input[type=checkbox]';
    await ctx.valueOf(books,'other');
    assert.ok(await evaluate('!'+ui(check)+'.checked&&!'+ui(check)+'.disabled'));
    await ctx.valueOf(books,'here');
    if((await evaluate(ui(check)+'.checked'))!==copy)await click(check);
    await ctx.valueOf(list,String(index));
    await shot(copy?'transfer-copy':'transfer-position-'+index);
    await click(dialog+' '+button('确定'));await gone(dialog);
    await roundtrip(before,after,order);
  };
  const start='Review|Sheet1',moved='Sheet1|Review',copied='Sheet1 (2)|Review|Sheet1';
  await transfer(0,false,start,moved);await transfer(2,false,moved,start);await transfer(0,true,start,copied);
  assert.equal(await cell('Sheet1 (2)'),'917');
  await prove('U-P09',{start,moved,copied,localCopy:await cell('Sheet1 (2)'),external:'move-or-copy'});
  const drag=async(from,to,before,after,right)=>{
    const start=await ctx.mousePoint(tab(from)),end=await measure(tab(to));
    const x=right?end.right-5:end.x+5;
    const point={x,y:start.y};
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...start,button:'left',buttons:1,clickCount:1});
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...point,button:'left',buttons:1});
    await wait(tab(to)+'[data-drop-side='+(right?'after':'before')+']');
    await shot('drag-'+(right?'right':'left'));
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',...point,button:'left',buttons:0,clickCount:1});
    await roundtrip(before,after,order);
  };
  await drag('Review','Sheet1 (2)',copied,'Review|Sheet1 (2)|Sheet1',false);
  await drag('Review','Sheet1 (2)','Review|Sheet1 (2)|Sheet1',copied,true);
  await prove('U-P10',{before:copied,left:'Review|Sheet1 (2)|Sheet1',right:await order()});
  await finish(async()=>{
    assert.equal(await order(),copied);
    assert.equal(await cell('Sheet1 (2)'),'917');assert.equal(await cell('Review','C5'),'17.6');
    return {order:await order(),copy:await cell('Sheet1 (2)'),review:await cell('Review','C5'),reviewStyle:review,plus};
  });
}

export async function checkTabNarrow(ctx){
  const {order,click,button,ui,evaluate,wait,until,measure,select,grid,shot,call,roundtrip,prove,finish,frame,cell}=await setup(ctx,'tab-narrow',1);
  const original=await order();
  await ctx.resize(1685,880);
  const scroller=grid+' .worksheet-scroll';
  await select('B2');
  const lanes=()=>evaluate('(()=>{const s='+ui(scroller)+',r='+ui(rail)+';return {gridTrack:getComputedStyle(s,"::-webkit-scrollbar").height,width:s.clientWidth,row:s.scrollLeft,rail:r.scrollLeft,track:getComputedStyle(r,"::-webkit-scrollbar").height}})()');
  const wide=await lanes();
  assert.equal(wide.gridTrack,'0px');assert.equal(wide.track,'12px');
  await shot('tab-wide-rail');
  await ctx.resize(570,910);await frame();
  const viewport=()=>evaluate('(()=>{const s='+ui(strip)+',n='+ui(add)+',a=s.getBoundingClientRect(),b=n.getBoundingClientRect();return {position:s.scrollLeft,extent:s.scrollWidth,width:s.clientWidth,plus:b.x,edge:a.right,visible:b.right<innerWidth&&b.bottom<=innerHeight&&n.contains(document.elementFromPoint(b.x+b.width/2,b.y+b.height/2))}})()');
  const narrow=await viewport();
  assert.ok(narrow.extent>narrow.width&&narrow.visible&&Math.abs(narrow.plus-narrow.edge)<1.5);
  const arrows=await evaluate('Array.from('+ui(primary)+'.children,b=>b.ariaLabel)');
  assert.deepEqual(arrows,['第一张工作表','向左滚动工作表标签','向右滚动工作表标签','最后一张工作表']);
  await click(primary+' '+button(arrows[2]));await until(async()=>(await viewport()).position>10,'scroll tab strip to the right');
  const moved=await viewport();assert.ok(moved.visible&&moved.plus===narrow.plus);
  await click(primary+' '+button(arrows[1]));await until(async()=>(await viewport()).position===0,'scroll tab strip to the left');
  await click(primary+' '+button(arrows[3]));await wait(active('Range checks'));await shot('narrow-tabs');
  await click(primary+' '+button(arrows[0]));await wait(active('Averages'));
  await prove('U-P02',{arrows,narrow,moved});
  await prove('U-P01',{narrow,moved});
  const start=await ctx.mousePoint(splitter),end={x:start.x+43,y:start.y};
  await call('Input.dispatchMouseEvent',{type:'mousePressed',...start,button:'left',buttons:1,clickCount:1});
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...end,button:'left',buttons:1});
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',...end,button:'left',buttons:0,clickCount:1});
  const split=await viewport();
  assert.ok(split.width>narrow.width+25&&split.visible);
  await click(rail);
  // A native track click can continue to scroll after mouseup. Check the final
  // position of both scroll views before navigating back through the name box.
  let previous, stable=0;
  const right=await until(async()=>{
    const position=await lanes();
    const {row,rail}=position;
    stable=row>0 && Math.abs(row-rail)<2 && row===previous?.row && rail===previous?.rail ? stable+1 : 0;
    previous=position;
    return stable>=3 && position;
  },'grid and bottom rail finish scrolling together');
  await select('B2');
  // Column A is frozen in this workbook. B is the first scrolling column.
  const reset=await until(async()=>{
    const position=await lanes();
    return position.row<2 && position.rail<2 && position;
  },'return to the first unfrozen cell');
  await shot('narrow-return');
  await prove('U-P17',{wide,narrow,split,right,reset});
  await click(add);await wait(active('Sheet1'));
  const next=await order();
  assert.equal(next,original+'|Sheet1');
  await roundtrip(original,next,order);
  await ctx.resize(1685,880);await frame();
  await finish(async()=>{assert.equal(await order(),next);return {order:await order()}});
}
