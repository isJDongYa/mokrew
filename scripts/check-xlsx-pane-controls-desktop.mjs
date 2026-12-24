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
import { frozenEdges } from './xlsx-pane-geometry.mjs';
import { sheetOutlineColor } from './xlsx-edit-mode.mjs';
import assert from 'node:assert/strict';
import {copyFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';

const file='xlsx-04-tables-validation-review.xlsx';
export const paneControlFixtures=[file];
const grid='.worksheet-grid:not([hidden])',scroller=grid+' .worksheet-scroll';
const names='.worksheet-formula-editing > input:first-child';
const cell=ref=>grid+' td[data-cell="'+ref+'"]';
const button=name=>'.document-ribbon button[aria-label="'+name+'"]';
const menu=name=>'[role^="menuitem"][aria-label="'+name+'"]';
const tab=id=>'.document-ribbon [data-office-tab="'+id+'"]';
const progress=grid+' .worksheet-freeze-progress';
export async function checkPaneControls(context){
  try{await exercise(context)}
  catch(e){await context.shot('pane-failure').catch(()=>{});throw e}
}
export async function checkFrozenBoundaries(context){
  try{await exercise(context,false,true)}
  catch(error){await context.shot('frozen-boundary-failure').catch(()=>{});throw error}
}
export async function checkSplitSelection(context){
  try{await exercise(context,true)}
  catch(e){await context.shot('split-selection-failure').catch(()=>{});throw e}
}
async function exercise({resize,openOffice,activeDocument,host,evaluate,ui,until,shot,call,mouseClick,mousePoint,
  pressEnter,saveDocument,reopenSavedOffice,project,savedChecklistSamples},crossing=false,boundaries=false){
  const frames=()=>evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
  const wait=s=>until(()=>evaluate('!!'+ui(s)+'?.getClientRects().length'),'visible '+s);
  const gone=s=>until(()=>evaluate('!'+ui(s)+'?.getClientRects().length'),'closed '+s);
  const click=async s=>{await wait(s);await mouseClick(s);await frames()};
  const choose=async ref=>{await pressEnter(names,ref);await wait(cell(ref)+'.worksheet-active-cell');await frames()};
  const key=async(key,windowsVirtualKeyCode)=>{
    for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key,code:key,windowsVirtualKeyCode});
    await frames();
  };
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const worksheet=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'})).content.workbook.sheets[0];
  const mode=async expected=>{
    const value=await until(async()=>{
      const data=(await worksheet()).view?.pane;
      return (data?.state??'normal')===expected && {pane:data};
    },'AST pane '+expected);
    const {revision}=await status();
    await wait(grid+'[data-document-revision="'+revision+'"]');
    await frames();
    return value.pane;
  };
  const save=async name=>{
    await saveDocument();
    if(savedChecklistSamples)copyFileSync(join(project,file),join(savedChecklistSamples,name+'.xlsx'));
  };
  const read=async()=>evaluate(`(()=>{
    const g=${ui(grid)},base=g.getBoundingClientRect();
    const rect=n=>{if(!n)return null;const b=n.getBoundingClientRect();return [b.left-base.left,b.top-base.top,b.width,b.height]};
    const box=selector=>rect(g.querySelector(selector)),p=g.querySelector('.worksheet-scaled-pane');
    return {name:${ui('.worksheet-formula > input:first-child')}.value,entry:${ui('.worksheet-formula-input')}.value,
      active:g.querySelector('[data-active-pane]')?.dataset.pane,
      ranges:[...new Set([...g.querySelectorAll('td[data-cell][aria-selected=true]')].map(td=>td.dataset.cell))],
      selected:[...new Set([...g.querySelectorAll('td.worksheet-active-cell')].map(td=>td.dataset.cell))],
      origin:[base.x,base.y],viewport:[base.width,base.height],...(${frozenEdges})(p,base),
      fixed:Object.fromEntries(['A1','A3','B3','A4','B4','C3','C4','C5','D6','C49','AG49'].map(ref=>[ref,box('td[data-cell="'+ref+'"]')])),
      panes:[...g.querySelectorAll('.worksheet-pane')].map(n=>{
        const s=n.querySelector('.worksheet-scroll');
        return {pane:n.dataset.pane,box:rect(n),title:rect(n.querySelector('td[data-cell="A1"] > .worksheet-cell-content')),scroll:[s.scrollLeft,s.scrollTop],gutter:[s.offsetWidth-s.clientWidth,s.offsetHeight-s.clientHeight]};
      }),filter:g.querySelectorAll('td .worksheet-filter-button').length,
      split:[...g.querySelectorAll('.worksheet-splitter:not([hidden])')].map(n=>({axis:n.dataset.axis,box:rect(n),color:getComputedStyle(n,'::before').backgroundColor}))};
  })()`);
  const report={file,steps:[]};
  const snap=async id=>{
    await frames();
    const entry=await read();
    const state=await status();
    report.steps.push({id,...entry,view:(await worksheet()).view,revision:state.revision,cursor:state.cursor});
    if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'panes.json'),JSON.stringify(report,null,2)+'\n');
    console.log('pane',id,entry.name);
    await shot('pane-'+id);return entry;
  };
  const freeze=async name=>{
    await click(button('冻结窗格'));
    await wait(menu(name));
    await mouseClick(menu(name));
  };
  const close=async()=>{
    await freeze('取消冻结窗格');await mode('normal');
    assert.equal((await read()).x,null);assert.equal((await read()).y,null);
  };
  const enter=async()=>{
    if(!await evaluate('!!'+ui(names)))await click('button.document-mode[aria-label="编辑"]');
    await wait(names);await choose('C5');await click(tab('view'));await wait(button('冻结窗格'));
  };
  await resize(1728,1000);await openOffice(file,grid);await enter();
  if (boundaries) {
    await choose('B3');
    await freeze('冻结至第2行A列');
    const check=async label=>{
      const pane=await mode('frozen');
      assert.deepEqual([pane.xSplit,pane.ySplit,pane.topLeftCell],[1,2,'B3']);
      await choose('AG49');
      const layout=await snap(label);
      assert.ok(layout.panes[0].scroll.every(n=>n>0));
      const x=layout.origin[0]+layout.x.left+layout.x.width,y=layout.origin[1]+layout.y.top+layout.y.height;
      const hits=[];
      for(const [dx,dy] of [[-4,-4],[4,-4],[-4,4],[4,4]]){
        // Keep the fill handle of the last clicked cell off the next boundary.
        await choose('AG49');
        const point={x:x+dx,y:y+dy};
        const hit=await evaluate(`(()=>{
          const a=document.elementFromPoint(${point.x},${point.y})?.closest('td[data-cell]');
          return {cell:a?.dataset.cell,box:a?.getBoundingClientRect().toJSON(),
            layers:document.elementsFromPoint(${point.x},${point.y}).slice(0,5).map(el=>[el.className,el.dataset.cell])};
        })()`);
        assert.ok(hit.cell,JSON.stringify({point,hit}));
        const b=hit.box;
        assert.ok(b.left<=point.x&&b.right>point.x&&b.top<=point.y&&b.bottom>point.y);
        for(const type of ['mousePressed','mouseReleased'])
          await call('Input.dispatchMouseEvent',{type,...point,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1});
        await until(async()=> (await read()).name===hit.cell,'select the hit at '+JSON.stringify(point));
        const entry=await read();
        assert.deepEqual(entry.selected,[hit.cell]);assert.deepEqual(entry.ranges,[hit.cell]);
        hits.push({point,cell:hit.cell,selected:entry.selected,box:b});
      }
      const [nw,ne,sw,se]=hits.map(h=>h.cell);
      assert.equal(nw,'A2');
      assert.match(ne,/^[B-Z]+2$|^[A-Z]{2,3}2$/u);
      assert.match(sw,/^A[1-9][0-9]+$/u);
      assert.equal(se,ne.slice(0,-1)+sw.slice(1));
      report.steps.at(-1).hits=hits;
      await snap(label+'-selected');
    };
    await check('scroll');
    await click('.office-quick-actions button[aria-label="撤销"]:not(:disabled)');await mode('normal');
    await click('.office-quick-actions button[aria-label="重做"]:not(:disabled)');await mode('frozen');
    await save('frozen-two-one');await reopenSavedOffice(file,grid);
    await enter();await check('reopened');
    return;
  }
  if (crossing) {
    const base=await snap('original');
    const [left,top,width,height]=base.fixed.D6;
    const center=([x,y,w,h])=>({x:base.origin[0]+x+w/2,y:base.origin[1]+y+h/2});
    const d7=center([left,top+height,width,height]),b3=center(base.fixed.B3);
    const pointer=(type,point,buttons)=>call('Input.dispatchMouseEvent',{type,...point,button:'left',buttons,clickCount:1});
    const drag=async (name,point,delay,address,range)=>{
      await choose('C5');await click(button('拆分窗口'));await mode('split');await wait(button('取消拆分'));
      const before=await status();
      await pointer('mousePressed',d7,1);
      // Count from sending the move. Waiting for a full paint acknowledgement
      // before starting the timer adds a second hold on a busy renderer.
      const started = performance.now();
      const move = pointer('mouseMoved',point,1);
      if (delay) await new Promise(resolve => setTimeout(resolve,delay));
      const held = performance.now() - started;
      await Promise.all([move,pointer('mouseReleased',point,0)]);
      console.log('pointer hold', name, { requested:delay, sent:held });
      const r=await snap(name);
      assert.equal(r.name,'D7');assert.equal(r.entry,'Reviewed');
      assert.deepEqual(r.selected,['D7']);assert.equal(r.active,'bottomRight');
      assert.equal((await status()).revision,before.revision);
      assert.deepEqual(r.panes[0].scroll,[0,0]);
      assert.equal(r.panes[1].scroll[0],r.panes[3].scroll[0]);
      assert.equal(r.panes[2].scroll[1],r.panes[3].scroll[1]);
      await save(name);
      const result=(await worksheet()).view;
      assert.equal(result.pane.topLeftCell,address,JSON.stringify(result));
      const s=result.selections.find(item=>item.pane==='bottomRight');
      assert.equal(s.activeCell,'D7');assert.deepEqual(s.ranges,[range]);
      assert.equal((await status()).cursor,before.cursor+1);
      if(name!=='linger'){
        await click(button('取消拆分'));await mode('normal');
      }
    };
    await drag('quick',b3,0,'B4','B4:D7');
    await drag('hor',{x:b3.x,y:d7.y},0,'B5','B7:D7');
    await drag('vert',{x:d7.x,y:b3.y},265,'C3','D3:D7');
    await drag('diag',b3,265,'B3','B3:D7');
    await drag('linger',b3,1120,'A1','A1:F7');
    await reopenSavedOffice(file,grid);
    await wait(grid+' .worksheet-pane[data-pane=bottomRight]');
    const reloaded=await snap('reopened');
    assert.equal(reloaded.name,'D7');
    assert.deepEqual(reloaded.panes[3].scroll,[0,0]);
    assert.ok(reloaded.ranges.includes('A1') && reloaded.ranges.includes('F7'));
    console.log('Split pane selection and native save passed');
    return;
  }
  await click(button('冻结窗格'));await wait(menu('冻结至第4行B列'));
  await snap('menu');await click(menu('冻结至第4行B列'));
  const frozen=await mode('frozen');
  assert.deepEqual([frozen.xSplit,frozen.ySplit,frozen.topLeftCell],[2,4,'C5']);
  const base=await snap('fixed');
  const near=(a,b)=>assert.ok(Math.abs(a-b)<1.1,JSON.stringify({a,b}));
  assert.equal(base.name,'C5');assert.equal(base.entry,'17.6');
  near(base.x.left+base.x.width,base.fixed.C5[0]);near(base.y.top+base.y.height,base.fixed.C5[1]);
  assert.ok(base.x.left>base.fixed.A1[0]&&base.x.left<base.fixed.A1[0]+base.fixed.A1[2]);
  assert.equal(base.x.top,0);assert.equal(base.y.left,0);
  for(const line of [base.x,base.y])assert.equal(line.events,'none');
  await save('frozen');
  await click(button('冻结窗格'));await wait(menu('取消冻结窗格'));await snap('unfreeze-menu');await key('Escape',27);
  await click(cell('C5'));await key('PageDown',34);
  const down=await snap('page');
  assert.ok(down.panes[0].scroll[1]>0);
  await choose('C49');const row=await snap('c49');
  await choose('AG49');const far=await snap('far');
  for(const r of [down,row,far]){
    assert.deepEqual(r.fixed.B4,base.fixed.B4);
    assert.deepEqual(r.x,base.x);assert.deepEqual(r.y,base.y);
  }
  assert.ok(far.panes[0].scroll.every(n=>n>0));
  assert.ok(far.fixed.AG49[0]>far.viewport[0]/2 && far.fixed.AG49[1]>far.y.top);
  await key('F2',113);
  const editor=grid+'.worksheet-editing .worksheet-cell-input';
  await wait(editor);
  await call('Input.insertText',{text:'CT49'});
  const edit=await snap('edit');
  const editorRect=await evaluate('(()=>{const b='+ui(editor)+'.getBoundingClientRect();return [b.x,b.y,b.right,b.bottom]})()');
  assert.ok(editorRect[0]>=edit.origin[0]+edit.x.left-1 && editorRect[1]>=edit.origin[1]+edit.y.top-1 &&
    editorRect[2]<=edit.origin[0]+edit.viewport[0]+1 && editorRect[3]<=edit.origin[1]+edit.viewport[1]+1,JSON.stringify(editorRect));
  await key('Escape',27);await choose('C5');await close();await snap('unfrozen');
  const baseline=await status();
  await freeze('冻结表头');await wait(progress);
  // Capture the spinner on the successful run, so taking a screenshot never
  // consumes the time available for the cancel click.
  await mouseClick(progress+' button[aria-label="取消"]');
  await wait(progress+'[data-cancelled]');await shot('pane-cancelled');await gone(progress);
  assert.equal((await status()).revision,baseline.revision);
  await mode('normal');
  await freeze('冻结表头');await wait(progress);await shot('pane-progress');
  const header=await mode('frozen');
  assert.equal(header.topLeftCell,'A4');assert.equal(header.ySplit,3);
  const head=await snap('header');assert.equal(head.filter,0);
  near(head.fixed.A4[1],head.y.top+head.y.height);
  await save('header');
  await choose('C49');const after=await snap('header-far');
  assert.equal(after.filter,0);assert.deepEqual(head.fixed.B3,after.fixed.B3);
  await choose('C5');await close();
  await click(tab('home'));await click(button('自动筛选'));
  const filter=cell('C3')+' [data-table-filter]';
  await wait(filter);await click(tab('view'));await freeze('冻结表头');await mode('frozen');
  await wait(filter);await save('filtered');
  const filtered=await snap('filtered');assert.equal(filtered.filter,6);
  await choose('C49');const pinned=await snap('filter-far');
  assert.equal(pinned.filter,6);assert.deepEqual(filtered.fixed.C3,pinned.fixed.C3);
  await click(filter);await wait('.worksheet-filter-picker');await shot('pane-filter-list');await key('Escape',27);
  await choose('C5');await close();await click(tab('home'));await click(button('自动筛选'));await gone(filter);
  await choose('C5');await click(tab('view'));
  const open=async()=>{await click(button('拆分窗口'));await mode('split');await wait(button('取消拆分'))};
  await open();
  const split=await snap('split');
  assert.equal(split.panes.length,4);assert.equal(split.active,'bottomRight');
  assert.equal(split.split.length,2);
  const frame=split.panes[0];
  assert.deepEqual(frame.gutter,[0,0]);
  near(frame.box[2],base.fixed.C5[0]);near(frame.box[3],base.fixed.C5[1]);
  const outline = await sheetOutlineColor(evaluate);
  for(const line of split.split){
    const col=line.axis==='column';
    assert.equal(line.box[col?2:3],5);assert.equal(line.box[col?1:0],0);
    near(line.box[col?0:1]+2,frame.box[col?2:3]);assert.equal(line.color,outline);
  }
  const titles = split.panes.filter(p=>['topLeft','topRight'].includes(p.pane)).map(p=>p.title);
  assert.equal(titles.length,2);
  assert.ok(titles.every(Boolean),JSON.stringify(titles));
  for(const [i,val] of titles[0].entries())near(val,titles[1][i]);
  await save('split');await mode('split');
  const at=point=>evaluate(`document.elementFromPoint(${point.x},${point.y})?.closest('td[data-cell]')?.dataset.cell`);
  const clickAt=async (x,y)=>{for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',
    {type,x:split.origin[0]+x,y:split.origin[1]+y,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1});await frames()};
  const [x,y,w,h]=base.fixed.D6;
  const focus={x:split.origin[0]+x+w/2,y:split.origin[1]+y+h/2};
  await snap('after-save');
  console.log('split click',focus,await at(focus));
  await until(async()=>await at(focus)==='D6','D6 is interactive after saving the split');
  await clickAt(x+w/2,y+h/2);await wait(cell('D6')+'.worksheet-active-cell');
  await call('Input.insertText',{text:'TEMP'});await wait(editor);
  assert.equal(await evaluate(ui(editor)+'.value'),'TEMP');
  await snap('split-edit');
  await key('Escape',27);const escape=await snap('split-back');assert.equal(escape.entry,'Pending');
  await clickAt(x+w/2,y+h/2);await key('PageDown',34);
  await until(async()=> (await read()).panes[3].scroll[1]>split.panes[3].scroll[1],'lower band scrolls');
  const scrolled=await snap('split-page');
  assert.deepEqual(scrolled.panes[0].scroll,frame.scroll);
  assert.equal(scrolled.panes[2].scroll[1],scrolled.panes[3].scroll[1]);
  const cursor=(await status()).cursor;
  for(const axis of ['column','row']){
    const handle=grid+' .worksheet-splitter[data-axis="'+axis+'"]';
    const point=await mousePoint(handle);
    const next={x:point.x+(axis==='column'?65:0),y:point.y+(axis==='row'?66:0)};
    const pointer=(type,at,buttons)=>call('Input.dispatchMouseEvent',{type,...at,button:'left',buttons,clickCount:1});
    await pointer('mousePressed',point,1);await pointer('mouseMoved',next,1);
    const guide=grid+' .worksheet-split-guide:not([hidden])';await wait(guide);
    await shot('pane-guide-'+axis);await key('Escape',27);await wait(guide);
    await shot('pane-escape-'+axis);
    assert.equal((await status()).cursor,cursor);
    await pointer('mouseReleased',next,0);
    await gone(guide);await until(async()=> (await status()).cursor===cursor+1,'resize on release after Escape');
    await mode('split');
    const resized=await snap('moved-'+axis);
    const idx=axis==='column'?2:3;
    near(resized.panes[0].box[idx],frame.box[idx]+(idx===2?65:66));
    await click('.office-quick-actions button[aria-label="撤销"]:not(:disabled)');
    await until(async()=> (await status()).cursor===cursor,'resize undone');await mode('split');
    assert.deepEqual((await read()).panes.map(p=>p.box),split.panes.map(p=>p.box));
  }
  await click(button('取消拆分'));await mode('normal');await snap('closed');
  await choose('C5');await open();await snap('again');await save('again');
  const center=([left,top,width,height])=>({x:split.origin[0]+left+width/2,y:split.origin[1]+top+height/2});
  const from=center([x,y+h,w,h]),to=center(base.fixed.B3);
  await mode('split');
  await until(async()=>await at(from)==='D7'&&await at(to)==='B3','split panes are interactive after saving');
  console.log('split drag',from,await at(from),to,await at(to));
  for(const [type,point,buttons] of [['mousePressed',from,1],['mouseMoved',to,1],['mouseReleased',to,0]]){
    await call('Input.dispatchMouseEvent',{type,...point,button:'left',buttons,clickCount:1});
    if(type==='mousePressed')await frames();
  }
  const cross=await snap('cross');
  assert.equal(cross.name,'D7');
  assert.deepEqual(cross.selected,['D7']);
  assert.equal(cross.active,'bottomRight');
  assert.equal(cross.entry,'Reviewed');
  assert.ok(cross.ranges.includes('B4') && cross.ranges.includes('D7'));
  assert.deepEqual(cross.panes[0].scroll,[0,0]);
  assert.ok(cross.panes[3].scroll.every((n,i)=>n<split.panes[3].scroll[i]));
  assert.equal(cross.panes[1].scroll[0],cross.panes[3].scroll[0]);
  assert.equal(cross.panes[2].scroll[1],cross.panes[3].scroll[1]);
  assert.equal((await status()).cursor,cursor+2);
  await reopenSavedOffice(file,grid);
  await wait(grid+' .worksheet-pane[data-pane=bottomRight]');
  await wait(grid+' .worksheet-splitter[aria-disabled=true]:not([hidden])');
  await shot('pane-readonly');
  console.log('Freeze and split controls passed');
}

const imported=[
  ['quick','bottomRight','D7','B4:D7','B4'],
  ['diag','bottomRight','D7','B3:D7','B3'],
  ['vert','bottomRight','D7','D3:D7','C3'],
  ['hor','bottomRight','D7','B7:D7','B5'],
  ['linger','bottomRight','D7','A1:F7','A1'],
  ['reverse','topLeft','B3','B3:B9','C5'],
];
export const splitImportFixtures=imported.map(([key])=>({name:'split-'+key+'.xlsx',create(path){
  const source=process.env.MOKREW_XLSX_SPLIT_SAMPLES;
  assert.ok(source,'Set MOKREW_XLSX_SPLIT_SAMPLES to split-edges-20261216/external');
  copyFileSync(join(source,key+'.xlsx'),path);
}}));
export async function checkSplitImport({activeDocument,host,openOffice,resize,until,evaluate,ui,shot,toggleMax,savedChecklistSamples}){
  const trace={};
  await resize(1728,1000);
  for(const [key,active,cell,range,first] of imported){
    await openOffice('split-'+key+'.xlsx',grid);
    const current=grid+' .worksheet-pane[data-active-pane]';
    await until(()=>evaluate(ui(current)+'?.dataset.pane==='+JSON.stringify(active)),'imported '+key+' activates '+active);
    const id=await activeDocument();
    const book=(await host.runtime.dispatch('document.preview',{id,view:'workbench'})).content.workbook;
    const view=book.sheets[0].view;
    assert.equal(view.pane.state,'split');
    assert.equal(view.pane.topLeftCell,first);
    const sel=view.selections.find(s=>s.pane===active);
    assert.equal(sel.activeCell,cell);
    assert.deepEqual(sel.ranges,[range]);
    const read=()=>evaluate(`(()=>{
      const root=${ui(grid)}, panes=[...root.querySelectorAll('.worksheet-pane')];
      return {name:${ui('.worksheet-formula > input:first-child')}?.value,
        selected:[...new Set([...root.querySelectorAll('td[aria-selected=true]')].map(c=>c.dataset.cell))],
        panes:panes.map(p=>{const s=p.querySelector('.worksheet-scroll');return {name:p.dataset.pane,x:s.scrollLeft,y:s.scrollTop}})};
    })()`);
    const [start,end]=range.split(':');
    const row=await until(async()=>{
      const r=await read();
      return r.name===cell && [start,end].every(ref=>r.selected.includes(ref)) && r;
    },key+' displays the active address and both ends of the imported range');
    assert.equal(row.panes.length,4);
    assert.equal(row.panes[3].x,row.panes[1].x);assert.equal(row.panes[3].y,row.panes[2].y);
    assert.equal((await host.runtime.dispatch('document.status',{id})).dirty,false);
    trace[key]={...row,view};
    if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'import.json'),JSON.stringify(trace,null,2)+'\n');
    await shot('import-'+key);
    console.log('Opened split',key,active,cell,range);
    await toggleMax(false);
  }
}
