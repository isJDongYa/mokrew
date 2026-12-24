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

const fixture = 'xlsx-06-frozen-panes-merged-grid.xlsx';
export const xlsxVisualScrollFixtures = [fixture];
const sparse = 'xlsx-02-sparse-grid-last-cell.xlsx';
export const xlsxSparseScrollFixtures = [sparse];
const grid = '.worksheet-grid:not([hidden])';
const scroller = grid+' .worksheet-scroll';
const name = '.worksheet-formula-editing > input:first-child';
const formula = '.worksheet-formula-input';
const cell = ref=>grid+' td[data-cell='+JSON.stringify(ref)+']';

export async function checkXlsxTouchSelection({activeDocument,call,evaluate,hit,host,mousePoint,openOffice,
  resize,shot,ui,until}) {
  const wait=(selector,description)=>until(()=>evaluate('Boolean('+ui(selector)+')'),description);
  const select=value=>until(()=>evaluate(ui(name)+'?.value === '+JSON.stringify(value)),'the worksheet selects '+value);
  const zoom='.sheet-status-tools .zoom-controls input[data-zoom]';
  const endpoint=grid+' .worksheet-touch-handle[data-touch-endpoint="end"]';
  const touch=(type,points)=>call('Input.dispatchTouchEvent',{type,touchPoints:points.map((point,index)=>
    ({...point,id:index+1,radiusX:3,radiusY:3,force:0.7}))});
  const state=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const escape=async()=>{
    for(const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  };
  await resize(1570,970);
  await openOffice(fixture,grid);
  await hit('prepare the actual worksheet to receive touch and pen input','.document-mode[aria-label="编辑"]');
  await wait(name,'the workbook is mounted in edit mode');
  const nativePoints=await evaluate('navigator.maxTouchPoints'),revision=await state();
  await call('Emulation.setTouchEmulationEnabled',{enabled:true,maxTouchPoints:5});
  const d4=await mousePoint(cell('D4'));
  const column=grid+' .worksheet-column-heads [data-index="4"]';
  const row=grid+' .worksheet-row-heads [data-index="5"]';
  await touch('touchStart',[await mousePoint(column)]);
  await touch('touchEnd',[]);
  await wait(column+'[data-selected-heading]','touching the column title selects the column');
  await touch('touchStart',[await mousePoint(row)]);
  await touch('touchEnd',[]);
  await wait(row+'[data-selected-heading]','touching the row title selects the row');
  await touch('touchStart',[d4]);
  await touch('touchEnd',[]);
  await select('D4');
  await wait(endpoint,'a real touch event shows a separate selection endpoint');
  assert.ok(await evaluate(ui(endpoint)+'?.getBoundingClientRect().width>=20'));
  const from=await mousePoint(endpoint),to=await mousePoint(cell('F6'));
  const fill=grid+' .worksheet-fill-handle:not([hidden])';
  await wait(fill,'the worksheet still exposes its separate fill control');
  assert.notDeepEqual(from,await mousePoint(fill));
  await touch('touchStart',[from]);
  await touch('touchMove',[to]);
  await touch('touchEnd',[]);
  await select('D4:F6');
  await touch('touchStart',[d4]);
  await wait('[role=menuitem][aria-label="设置单元格格式"]','holding a touched cell opens the worksheet context menu');
  await touch('touchEnd',[]);
  await select('D4:F6');
  await escape();
  await until(()=>evaluate('!'+ui('[role=menuitem][aria-label="设置单元格格式"]')),'Escape dismisses the long-press menu');
  const center=await mousePoint(cell('D4'));
  const pair = offset=>[{x:center.x-offset,y:center.y},{x:center.x+offset,y:center.y}];
  await touch('touchStart',pair(35));
  await touch('touchMove',pair(51));
  await until(()=>evaluate('parseFloat('+ui(zoom)+'?.value)>120'),'two touches change the real worksheet scale');
  await touch('touchEnd',[]);
  await select('D4:F6');
  const scrollFrom=await mousePoint(cell('F6'));
  const oldScroll=await evaluate(ui(scroller)+'?.scrollTop');
  await touch('touchStart',[scrollFrom]);
  await touch('touchMove',[{x:scrollFrom.x,y:scrollFrom.y-145}]);
  await touch('touchEnd',[]);
  await until(()=>evaluate(ui(scroller)+'?.scrollTop > '+(oldScroll+45)),'one-finger panning scrolls without changing the range');
  await select('D4:F6');
  await shot('xlsx-visual-ui-034-touch-range-after-pinch');
  await call('Emulation.setTouchEmulationEnabled',{enabled:false});
  await wait(cell('B2'),'the frozen cell remains visible after touch panning');
  const stylus=await mousePoint(cell('B2'));
  await evaluate(`document.addEventListener('pointerdown',event=>{
    window.sheetPenSeen={type:event.pointerType,cell:event.target.closest('td')?.dataset.cell,buttons:event.buttons};
  },{capture:true,once:true})`);
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...stylus,pointerType:'pen'});
  await call('Input.dispatchMouseEvent',{type:'mousePressed',...stylus,button:'left',buttons:1,clickCount:1,pointerType:'pen',force:0.65});
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',...stylus,button:'left',clickCount:1,pointerType:'pen'});
  assert.deepEqual(await evaluate('window.sheetPenSeen'),{type:'pen',cell:'B2',buttons:1});
  await select('B2');
  assert.equal(await evaluate('Boolean('+ui(endpoint)+')'),false);
  assert.equal((await state()).revision,revision.revision);
  console.log('XLSX-UI-034: desktop pointer pipeline exercises touch selection handles, press-and-hold, pinch, single-finger scroll and pen. Native touch points before emulation '+nativePoints+'.');
}

export async function checkXlsxDragAtWorksheetLimit({activeDocument,call,evaluate,hit,host,mousePoint,openOffice,
  pressEnter,resize,shot,ui,until}) {
  const handle=grid+' .worksheet-fill-handle:not([hidden])';
  const source='XFA1048570:XFB1048572';
  const key=(type,key)=>call('Input.dispatchKeyEvent',{type,key,code:key,windowsVirtualKeyCode:27});
  const pointer=(type,at,buttons)=>call('Input.dispatchMouseEvent',{type,...at,button:'left',buttons,clickCount:1});
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const position=()=>evaluate(`(() => {
    const view=${ui(scroller)},box=view.getBoundingClientRect();
    return {x:Math.abs(view.scrollLeft),y:view.scrollTop,maxX:view.scrollWidth-view.clientWidth,maxY:view.scrollHeight-view.clientHeight,
      right:box.right,bottom:box.bottom};
  })()`);
  await resize(1550,980);
  await openOffice(sparse,grid);
  await hit('open the sparse workbook’s real editing surface','.document-mode[aria-label="编辑"]');
  await until(()=>evaluate('Boolean('+ui(name)+')'),'the editable worksheet is mounted');
  await pressEnter(name,source);
  await until(()=>evaluate(ui(name)+'?.value === '+JSON.stringify(source)+' && Boolean('+ui(handle)+')'),
    'the fill handle belongs to the genuine selection near both logical limits');
  const original=await status(),near=await position();
  const from=await mousePoint(handle),to={x:near.right+6,y:near.bottom+6};
  await pointer('mousePressed',from,1);
  await pointer('mouseMoved',to,1);
  try {
    await until(async()=>{
      const {x,y,maxX,maxY}=await position();
      return maxX-x<=1&&maxY-y<=1&&await evaluate('Boolean('+ui(cell('XFB1048576')+'[data-fill-preview]')+')');
    },'both tracks stop at their limits and the vertical fill stays attached to XFB1048576');
  } catch(error) {
    const detail=await evaluate(ui('.worksheet-entry-status')+'?.textContent');
    throw new Error(error.message+' · '+JSON.stringify({near,from,to,actual:await position(),detail}),{cause:error});
  }
  const endpoint=await position();
  await evaluate('new Promise(resolve=>setTimeout(resolve,300))');
  assert.deepEqual(await position(),endpoint);
  await key('keyDown','Escape');
  await key('keyUp','Escape');
  await pointer('mouseReleased',to,0);
  await until(()=>evaluate('!'+ui('[data-fill-preview]')+' && '+ui(name)+'?.value === '+JSON.stringify(source)),
    'Escape releases the captured drag and restores its original source range');
  assert.equal((await status()).revision,original.revision);
  await pressEnter(name,'XFD1048576');
  await until(()=>evaluate(ui(formula)+'?.value === "SPARSE END / XFD1048576"'),'the terminal authored value was not overwritten');
  await shot('xlsx-visual-069-fill-at-the-two-grid-limits');
  console.log('XLSX-069: the active fill drag reaches both native scroll limits, stops, and cancels without changing its source or the terminal value.');
}

export async function checkXlsxSparseScroll({activeDocument,call,evaluate,host,openOffice,pressEnter,resize,shot,ui,until,valueOf}) {
  const read = () => evaluate(`(() => {
    const viewport=${ui(scroller)}, box = viewport.getBoundingClientRect();
    const area = name=>Array.from(document.querySelectorAll('${grid} '+name+' [data-index]'), node=>Number(node.dataset.index));
    return {left:box.left,top:box.top,right:box.right,bottom:box.bottom,width:viewport.offsetWidth-viewport.clientWidth,
      height:viewport.offsetHeight-viewport.clientHeight,x:viewport.scrollLeft,y:viewport.scrollTop,
      endX:viewport.scrollWidth-viewport.clientWidth,endY:viewport.scrollHeight-viewport.clientHeight,
      rows:area('.worksheet-row-heads'),columns:area('.worksheet-column-heads')};
  })()`);
  const drag = async (start,end)=>{
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...start});
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...start,button:'left',buttons:1,clickCount:1});
    for (const portion of [.25,.5,.75,1]) await call('Input.dispatchMouseEvent',{type:'mouseMoved',button:'left',buttons:1,
      x:start.x+(end.x-start.x)*portion,y:start.y+(end.y-start.y)*portion});
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',...end,button:'left',clickCount:1});
  };
  await resize(1490,950);
  await openOffice(sparse,grid);
  const rails = await until(async()=>{
    const view=await read();
    return view.endY>1_000_000 && view.endX>100_000 && view.rows.includes(1) && view.columns.includes(1) ? view : undefined;
  },'the sparse file paints its first logical row and column with both scrollbar tracks');
  const x = rails.right-rails.width/2, y = rails.bottom-rails.height/2;
  try {
    await drag({x,y:rails.top+10},{x,y:rails.bottom-rails.height-1});
    await until(async()=>{
      const view=await read();
      return view.endY-view.y<=1 && view.rows.includes(1_048_576);
    },'the vertical thumb displays the last logical row');
    await drag({x:rails.left+10,y},{x:rails.right-rails.width-1,y});
    await until(async()=>{
      const view=await read();
      return view.endX-view.x<=1 && view.columns.includes(16_384);
    },'the horizontal thumb displays the last logical column');
    await until(()=>evaluate(ui(cell('XFD1048576'))+'?.textContent.includes("SPARSE END")'),'the far native value paints at the intersection');
  } catch (error) {
    await shot('xlsx-virtual-range-rail-diagnostic');
    throw new Error(error.message+' · '+JSON.stringify({rails,observed:await read()}),{cause:error});
  }
  const field = '.worksheet-formula:not([hidden]) > input:first-child';
  const formulaBar = '.worksheet-formula:not([hidden]) .worksheet-formula-input';
  assert.equal(await evaluate(ui(field)+'.value'),'A1');
  await pressEnter(field,'XFD1048576');
  await until(()=>evaluate(ui(formulaBar)+'?.value === "SPARSE END / XFD1048576" && Boolean('+ui(cell('XFD1048576')+'.worksheet-active-cell')+')'),
    'the existing far cell is selected and its complete native text is available in the formula bar');
  const nearEnd = await read();
  const zoom = '.worksheet-formula:not([hidden])';
  const control = '.document-reading-controls .zoom-controls:not([hidden]) input[data-zoom]';
  await valueOf(control,'280%');
  await until(()=>evaluate(`getComputedStyle(${ui(grid)}).zoom === "2.8" && ${ui(zoom)}.querySelector('input').value === "XFD1048576"`),
    'near the native scroll limit, zoom preserves the logical active address');
  await until(async()=>{
    const view=await read();
    return Math.abs(view.rows[0]-nearEnd.rows[0])<=1;
  },'zoom preserves the top logical row near the cap');
  await pressEnter(field,'XFD1048576');
  await until(()=>evaluate(ui(formulaBar)+'?.value === "SPARSE END / XFD1048576" && Boolean('+ui(cell('XFD1048576')+'.worksheet-active-cell')+')'),
    'at 280 percent, direct addressing still paints the logical endpoint');
  const active=await host.runtime.dispatch('document.status',{id:await activeDocument()});
  assert.equal(active.dirty,false);
  await shot('xlsx-visual-010-native-rails-at-file-end');
  console.log('XLSX-010: both native scroll thumbs reach the logical workbook limits and retrieve the sparse terminal cell.');
}

export async function checkXlsxVisualScroll({activeDocument,call,evaluate,hit,host,mouseClick,mousePoint,openOffice,pressEnter,
  resize,shot,ui,until,valueOf}) {
  const wait = (selector,label)=>until(()=>evaluate('Boolean('+ui(selector)+')'),label);
  const selected = value=>until(()=>evaluate(ui(name)+'?.value === '+JSON.stringify(value)),'the physical pointer selects '+value);
  const offsets = ()=>evaluate(`[Math.abs(${ui(scroller)}.scrollLeft),${ui(scroller)}.scrollTop]`);
  const stable = ()=>evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true)))))');
  const settled = ()=>evaluate(`new Promise(resolve=>{
    const scroller=${ui(scroller)};
    let prior=-1, unchanged=0;
    function frame() {
      const next=scroller.scrollTop;
      unchanged=prior===next?unchanged+1:0;
      prior=next;
      if (unchanged>=8) resolve(next);
      else requestAnimationFrame(frame);
    }
    requestAnimationFrame(frame);
  })`);
  const state = async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const wheel = (at,deltaX,deltaY,modifiers=0)=>call('Input.dispatchMouseEvent',{type:'mouseWheel',...at,deltaX,deltaY,modifiers});
  const pointer = (type,at,buttons)=>call('Input.dispatchMouseEvent',{type,...at,button:'left',buttons,clickCount:1});
  const atBoundary = (from,to)=>evaluate(`(() => {
    const a = ${ui(cell(from))}.getBoundingClientRect(), b = ${ui(cell(to))}.getBoundingClientRect();
    return {x:(a.right+b.left)/2,y:(a.top+a.bottom)/2,edgeDifference:Math.abs(a.right-b.left)};
  })()`);
  const locate = async value=>{
    await pressEnter(name,value);
    await selected(value);
    await wait(cell(value)+'.worksheet-active-cell',value+' paints in the active viewport');
  };

  await resize(1510,940);
  await openOffice(fixture,grid);
  await hit('edit the frozen worksheet','.document-mode[aria-label="编辑"]');
  await wait(name,'the native address field is ready');
  await locate('D4');
  const start = await state();
  const pinnedTop = () => evaluate(ui(cell('B2'))+'.getBoundingClientRect().top');
  const pinned = await pinnedTop();
  const checkPinned = async () => {
    const top = await pinnedTop();
    const scale = await evaluate('window.devicePixelRatio');
    assert.ok(Math.abs(top - pinned) * scale < 0.5 && Math.round(top * scale) === Math.round(pinned * scale),
      JSON.stringify({ pinned, top, scale }));
  };
  await wheel(await mousePoint(scroller),0,180);
  await until(async()=>(await offsets())[1]>50,'native wheel moves the sheet through its scroll viewport');
  await checkPinned();
  await selected('D4');
  await locate('D4');
  await until(async()=>(await offsets())[1]===0,'locating the active cell returns to the original scroll position');
  const geometry = await evaluate(`(() => {
    const node=${ui(scroller)}, box=node.getBoundingClientRect();
    const horizontal=${ui('.worksheet-tab-scrollbar[role=scrollbar]')};
    return {x:box.right-(node.offsetWidth-node.clientWidth)/2,y:box.top,end:box.bottom,
      width:node.offsetWidth-node.clientWidth,height:horizontal.offsetHeight-horizontal.clientHeight,
      innerHeight:node.offsetHeight-node.clientHeight, track:horizontal.getBoundingClientRect().width};
  })()`);
  assert.ok(geometry.width>=10 && geometry.height>=10 && geometry.track>0,JSON.stringify(geometry));
  assert.equal(geometry.innerHeight,0,'a single pane has just one horizontal rail in the tab strip');
  const rail = {x:geometry.x,y:geometry.y+(geometry.end-geometry.y)*.7};
  await pointer('mousePressed',rail,1);
  await pointer('mouseReleased',rail,0);
  await until(async()=>(await offsets())[1]>50,'a pointer click in the native scrollbar track moves the worksheet');
  await settled();
  await locate('D4');
  await until(async()=>(await offsets())[1]===0,'the scroll thumb returns to the track origin');
  const thumb = {x:geometry.x,y:geometry.y+10}, moved = {x:geometry.x,y:geometry.y+50};
  assert.ok(await evaluate(`!document.elementFromPoint(${thumb.x},${thumb.y})?.closest('.worksheet-column-heads')`),
    'the title strip never covers the scrollbar at the top of the track');
  await pointer('mousePressed',thumb,1);
  await pointer('mouseMoved',moved,1);
  await pointer('mouseReleased',moved,0);
  try { await until(async()=>(await offsets())[1]>10_000,'dragging the vertical native thumb moves to a distant worksheet position') }
  catch (error) { throw new Error(error.message+' · '+JSON.stringify({geometry,offsets:await offsets()}),{cause:error}) }
  await checkPinned();
  await locate('D4');

  await stable();
  const beforeShift=await offsets();
  assert.ok(Math.abs(beforeShift[1])<1,'D4 returns to the top of the scrolling area');
  await wheel(await mousePoint(scroller),0,140,8);
  await until(async()=>(await offsets())[0]>30,'Shift plus wheel scrolls horizontally');
  const shifted = await offsets();
  assert.equal(shifted[1],beforeShift[1],'horizontal wheel preserves the vertical scroll offset');
  await mouseClick('.worksheet-display');
  const popup = '[role=menu]:not([hidden])';
  await wait(popup,'the grid display menu has focus');
  await wheel(await mousePoint(popup),0,260);
  await stable();
  assert.deepEqual(await offsets(),shifted,'wheeling within the popup leaves the worksheet viewport unchanged');
  for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  await locate('B2');
  await until(async()=>(await offsets())[0]===0,'the first scrolling column is revealed against the frozen boundary');
  await locate('D4');

  const zoom = '.sheet-status-tools .zoom-controls input[data-zoom]';
  await wait(zoom,'worksheet zoom is available');
  const initialZoom = await evaluate(ui(zoom)+'.value');
  await mouseClick('.sheet-status-tools .zoom-controls button[aria-label="放大"]');
  await until(()=>evaluate(ui(zoom)+'?.value === "110%"'),'the zoom button increases the percentage of the selected worksheet');
  await wheel(await mousePoint(scroller),0,124);
  await until(async()=>(await offsets())[1]>60,'the active worksheet address stays selected while it scrolls away');
  // Zoom rounds each row height separately. Measure the same point in the
  // first scrolling row instead of comparing unscaled absolute offsets.
  const rowAnchor = () => evaluate(`(() => {
    const heads=${ui(grid)}.querySelector('.worksheet-row-heads');
    const locked=[...heads.querySelectorAll('.worksheet-fixed-heading')].at(-1);
    const edge=locked.getBoundingClientRect().bottom;
    const row=[...heads.querySelectorAll('[data-index]:not(.worksheet-fixed-heading)')]
      .find(e=>e.getBoundingClientRect().bottom>edge);
    const rect=row.getBoundingClientRect();
    return {index:Number(row.dataset.index),fraction:(edge-rect.top)/rect.height,height:rect.height};
  })()`);
  await settled();
  const zoomAnchor = await rowAnchor();
  assert.ok(zoomAnchor.index>4);
  await wheel(await mousePoint(scroller),0,-36,2);
  await until(()=>evaluate('parseFloat('+ui(zoom)+'.value)>110'),'the pinch wheel updates the current zoom control');
  await selected('D4');
  await settled();
  const afterZoom = await rowAnchor();
  const delta = afterZoom.index - zoomAnchor.index + afterZoom.fraction - zoomAnchor.fraction;
  assert.ok(Math.abs(delta)*afterZoom.height<=1.5,JSON.stringify({zoomAnchor,afterZoom}));
  await locate('D4');
  assert.equal(initialZoom,'100%');
  await valueOf(zoom,'125%');
  await until(()=>evaluate('getComputedStyle('+ui(grid)+').zoom === "1.25"'),'the actual grid uses 125% scaling');
  for (const deviceScaleFactor of [1,2]) {
    await call('Emulation.setDeviceMetricsOverride',{width:1510,height:940,screenWidth:1510,screenHeight:940,deviceScaleFactor,mobile:false});
    await until(()=>evaluate('window.devicePixelRatio === '+deviceScaleFactor),'the native renderer uses the requested device pixel scale');
    await wait(cell('E4'),'both sides of the neighboring cell border are visible');
    for (const [left,right] of [['D4','E4'],['A2','B2']]) {
      const border = await atBoundary(left,right);
      assert.ok(border.edgeDifference<=1,JSON.stringify({left,right,...border}));
      for (const [delta,ref] of [[-.7,left],[.7,right]]) {
        const point = {x:border.x+delta,y:border.y};
        const hitCell = await evaluate(`document.elementFromPoint(${point.x},${point.y})?.closest('td[data-cell]')?.dataset.cell`);
        await evaluate(`document.addEventListener('pointerdown',event=>{
          window.lastBoundaryPress={x:event.clientX,y:event.clientY,hit:event.target.closest('td[data-cell]')?.dataset.cell};
        },{capture:true,once:true})`);
        await pointer('mousePressed',point,1);
        await pointer('mouseReleased',point,0);
        try { await selected(ref) }
        catch (error) {
          throw new Error(error.message+' · '+JSON.stringify({deviceScaleFactor,point,border,hitCell,
            press:await evaluate('window.lastBoundaryPress'),selection:await evaluate(ui(name)+'?.value'),
            notice:await evaluate(ui('#notice')+'?.textContent')}),{cause:error});
        }
      }
    }
    await shot('xlsx-visual-ui-001-dpi-'+deviceScaleFactor);
  }
  await call('Emulation.setDeviceMetricsOverride',{width:1510,height:940,screenWidth:1510,screenHeight:940,deviceScaleFactor:1,mobile:false});
  await locate('D4');
  await mouseClick(formula);
  for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:'a',code:'KeyA',modifiers:4,windowsVirtualKeyCode:65});
  const expression = '=SUM(B2:E4)';
  await call('Input.insertText',{text:expression});
  const rangeCell = cell('E4')+'[data-sheet-reference-color]';
  await wait(rangeCell,'the live formula paints its reference across the frozen boundary');
  const rangeWidth = await evaluate(ui(rangeCell)+'.getBoundingClientRect().width');
  await wheel(await mousePoint(scroller),0,-40,2);
  await until(()=>evaluate(ui(rangeCell)+'?.getBoundingClientRect().width > '+(rangeWidth+3)),
    'the reference stays attached to its visible endpoint when the view scales');
  assert.equal(await evaluate(ui(formula)+'.value'),expression);
  assert.equal(await evaluate('document.activeElement === '+ui(formula)),true);
  await shot('xlsx-visual-ui-012-formula-reference-after-zoom');
  for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  assert.equal((await state()).revision,start.revision);
  console.log('XLSX-UI-001 XLSX-UI-010: physical wheel, native track click and thumb drag, popup isolation, frozen borders and 1×/2× renderer mapping verified.');
}
