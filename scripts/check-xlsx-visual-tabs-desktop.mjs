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
import {copyFileSync} from 'node:fs';
import {join} from 'node:path';

const fixture = 'xlsx-12-criteria-and-products.xlsx';
export const xlsxVisualTabFixtures = [fixture];
const grid = '.worksheet-grid:not([hidden])';
const scroller = grid+' .worksheet-scroll';
const tab = caption=>'.worksheet-tab[aria-label='+JSON.stringify(caption)+']';
const menu = caption=>'[role^=menuitem][aria-label='+JSON.stringify(caption)+']';
const tabs = '.worksheet-tabs';
const rail = '.worksheet-tab-scrollbar';
const separator = '.worksheet-tab-separator';
const zoom = '.sheet-status-tools .zoom-controls:not([hidden]) input[data-zoom]';
const name = '.worksheet-formula > input:first-child';
const formula = '.worksheet-formula-input';
const cell = ref=>grid+' td[data-cell='+JSON.stringify(ref)+']';

export async function checkXlsxVisualTabs({activeDocument,call,evaluate,gridValue,hit,host,mouseClick,mousePoint,
  openOffice,pressEnter,project,reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,ui,until,valueOf,waitForForm}) {
  const wait = (selector,label)=>until(()=>evaluate('Boolean('+ui(selector)+')'),label);
  const status = async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const sheets = async()=> (await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'})).content.workbook.sheets;
  const order = async()=> (await sheets()).map(sheet=>sheet.name);
  const displayedOrder = () => evaluate(`[...document.querySelectorAll('${tabs} .worksheet-tab')].map(tab=>tab.getAttribute('aria-label'))`);
  const ordered = (first,second)=>until(async()=>(
    (await order())[0]===first && (await displayedOrder()).slice(0,2).join(',')===first+','+second),
  'the native and rendered worksheet order begins with '+first+', '+second);
  const active = caption=>wait(tab(caption)+'[aria-selected="true"]',caption+' is the active worksheet');
  const locate = async ref=>{
    await pressEnter(name,ref);
    await wait(cell(ref)+'.worksheet-active-cell',ref+' is painted in the active worksheet');
  };
  const key = async (key,code)=>{
    for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key,code:key,windowsVirtualKeyCode:code});
  };
  const mouse = (type,point,buttons,modifiers=0,clickCount=1)=>call('Input.dispatchMouseEvent',{
    type,...point,button:'left',buttons,modifiers,clickCount});
  const history = label=>hit(label,'.office-quick-actions button[aria-label='+JSON.stringify(label)+']:not(:disabled)');
  async function native(sheet,ref) {
    const {id} = (await sheets()).find(item=>item.name===sheet);
    const [,letters,digits] = /^([A-Z]+)(\d+)$/u.exec(ref);
    const column = [...letters].reduce((n,x)=>n*26+x.charCodeAt(0)-64,0);
    const view = await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'grid',sheet:id,rowStart:Number(digits),
      rowCount:1,columnStart:column,columnCount:1});
    return view.content.rows[0]?.cells[0];
  }
  async function pick(label) {
    await mouseClick('.worksheet-tab-navigation button[aria-label="所有工作表"]');
    await wait(menu(label),label+' is visible in the worksheet list');
    await mouseClick(menu(label));
    await active(label);
  }
  async function pointer(selector,portion=.5) {
    return evaluate(`(() => {
      const bounds=${ui(selector)}.getBoundingClientRect();
      return {x:bounds.left+bounds.width*${portion},y:bounds.top+bounds.height/2};
    })()`);
  }
  async function dragTab(source,destination,copy=false) {
    // Let the ribbon and status bar settle after a window resize before measuring screen coordinates.
    await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))');
    const start = await mousePoint(tab(source)), end = await pointer(tab(destination),.84);
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...start});
    await mouse('mousePressed',start,1,copy?1:0);
    for (const fraction of [.35,.7,1]) await mouse('mouseMoved',{
      x:start.x+(end.x-start.x)*fraction,y:start.y+(end.y-start.y)*fraction,
    },1,copy?1:0);
    try {
      await wait(tabs+'[data-dragging='+(copy?'"copy"':'"move"')+'] '+tab(destination)+'[data-drop-side="after"]',
        'drag preview identifies the insertion point after '+destination);
    } catch (error) {
      throw new Error(error.message+' · '+JSON.stringify({start,end,order:await displayedOrder(),at:await pointer(tab(source)),interaction:await evaluate(
        `({mode:${ui(tabs)}.dataset.dragging,label:${ui('.worksheet-tab-drop-preview')}?.textContent,scroll:${ui(tabs)}.scrollLeft})`)}),
      {cause:error});
    }
    if (copy && process.env.MOKREW_XLSX_NATIVE_WINDOW!=='1') await shot('xlsx-visual-080-tab-copy-insertion');
    await mouse('mouseReleased',end,0,copy?1:0);
  }

  await resize(1610,930);
  await openOffice(fixture,grid);
  await hit('edit the workbook with six worksheets','button.document-mode[aria-label="编辑"]');
  await wait(zoom,'worksheet zoom is available in the editor');
  const original = ['Averages','Grades','Thresholds','Quotas','Sales','Range checks'];
  assert.deepEqual(await order(),original);
  await locate('C62');
  assert.ok(await evaluate(ui(scroller)+'.scrollTop')>400);
  await valueOf(zoom,'125%');
  const visibleCursor = async()=>evaluate(`(()=>{
    const pane=${ui(scroller)},cell=${ui(cell('C62')+'.worksheet-active-cell')};
    if(!cell || !pane) return false;
    const box=cell.getBoundingClientRect(), window=pane.getBoundingClientRect();
    return box.top>=window.top && box.bottom<=window.bottom+1 && box.left>=window.left && box.right<=window.right+1;
  })()`);
  await until(visibleCursor,'the visible cursor stays on screen after magnification');
  const offset = await evaluate(ui(scroller)+'.scrollTop');
  assert.ok(offset>400);
  await mouseClick(tab('Grades'));
  await active('Grades');
  await until(()=>evaluate(ui(zoom)+'?.value === "100%"'),'the other worksheet retains its own zoom');
  await locate('H2');
  await pressEnter(formula,"='Averages'!A2*2");
  await gridValue('Grades','H2','20');
  const originalFormula = await native('Grades','H2');
  await mouseClick(tab('Averages'));
  await active('Averages');
  await wait(cell('C62')+'.worksheet-active-cell','returning restores the active address');
  assert.equal(await evaluate(ui(zoom)+'.value'),'125%');
  await until(visibleCursor,'the restored cursor is visible at the restored magnification');
  assert.equal(await evaluate(ui(scroller)+'.scrollTop'),offset);
  await resize(570,910);
  const scrollTabs = ()=>evaluate(ui(tabs)+'.scrollLeft');
  const arrow = caption=>'.worksheet-tab-navigation button[aria-label='+JSON.stringify(caption)+']:not(:disabled)';
  await until(()=>evaluate(ui(tabs)+'.scrollWidth > '+ui(tabs)+'.clientWidth'),'worksheet names overflow the actual narrow tab strip');
  await wait(arrow('向右滚动工作表标签'),'the right worksheet arrow is enabled');
  await mouseClick(arrow('向右滚动工作表标签'));
  await until(async()=>await scrollTabs()>0,'the right arrow scrolls worksheet names');
  await mouseClick(arrow('向左滚动工作表标签'));
  await until(async()=>await scrollTabs()===0,'the left arrow returns to the initial worksheet names');
  const priorJump=await status();
  await mouseClick(arrow('最后一张工作表'));
  await active('Range checks');
  await until(async()=>await scrollTabs()>100,'jump to the last sheet exposes its tab');
  await shot('L129-last');
  await mouseClick(arrow('第一张工作表'));
  await active('Averages');
  await wait(cell('C62')+'.worksheet-active-cell','jump to the first sheet restores the active address');
  assert.equal((await status()).revision,priorJump.revision);
  await pick('Range checks');
  await until(async()=>await scrollTabs()>100,'opening the last worksheet brings its tab into view');
  await locate('B2');
  const gridWidth = await evaluate(ui(grid)+'.clientWidth');
  const tabWidth = await evaluate(ui(tabs)+'.clientWidth');
  const split = await mousePoint(separator);
  await mouse('mousePressed',split,1);
  await mouse('mouseMoved',{x:split.x+50,y:split.y},1);
  await until(()=>evaluate(ui(tabs)+'.clientWidth > '+(tabWidth+25)),'the tab divider trades width with the horizontal rail');
  await key('Escape',27);
  await mouse('mouseReleased',split,0);
  assert.equal(await evaluate(ui(tabs)+'.clientWidth'),tabWidth);
  await mouse('mousePressed',split,1);
  const target = {x:split.x+40,y:split.y};
  await mouse('mouseMoved',target,1);
  await mouse('mouseReleased',target,0);
  assert.equal(await evaluate(ui(grid)+'.clientWidth'),gridWidth);
  await mouseClick(rail);
  await until(()=>evaluate(ui(scroller)+'.scrollLeft > 50 && '+ui(rail)+'.scrollLeft > 50'),'the native footer rail and active grid scroll together');
  const positions=[];
  await until(async()=>{
    const point=await evaluate(`[${ui(rail)}.scrollLeft,${ui(scroller)}.scrollLeft,${ui(rail)}.getAttribute('aria-valuenow'),${ui(rail)}.clientWidth]`);
    positions.push(point);
    return positions.length>=6 && positions.slice(-6).every(([x,y])=>x===point[0] && Math.abs(x-y)<=1);
  },'the worksheet and the bottom scroll bar settle at the same horizontal position')
    .finally(()=>console.log('rail',JSON.stringify(positions.slice(-15))));
  await locate('B2');
  try {
    await until(()=>evaluate(ui(rail)+'.scrollLeft <= 1 && '+ui(scroller)+'.scrollLeft <= 1'),'locating the first scrolling cell returns the footer thumb');
  } catch (error) {
    throw new Error(error.message+' · '+await evaluate(`JSON.stringify({rail:${ui(rail)}.scrollLeft,
      worksheet:${ui(scroller)}.scrollLeft, zoom:${ui(zoom)}.value})`),{cause:error});
  }
  await pick('Averages');
  const beforeEdge = await status();
  const start = await mousePoint(tab('Averages'));
  const edge = await pointer(tabs,.995);
  await mouse('mousePressed',start,1);
  await mouse('mouseMoved',edge,1);
  await until(async()=>await scrollTabs()>45,'a stationary tab drag scrolls the target strip');
  await key('Escape',27);
  await mouse('mouseReleased',edge,0);
  assert.equal((await status()).revision,beforeEdge.revision);
  await shot('xlsx-visual-083-narrow-sheet-rail');
  console.log('XLSX-077 XLSX-083: independent zoom, scroll and selection, tab list, arrows, divider and synchronized horizontal rail exercised.');

  const add = '.worksheet-new-tab';
  const field = '.form-popover input[aria-label="工作表名"]';
  const addPoint = await until(async()=>{
    const at = await mousePoint(add);
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...at});
    return await evaluate(ui(add)+'?.matches(":hover")') ? at : undefined;
  },'the fixed new-sheet button remains a distinct hovered target in the narrow strip');
  await mouse('mousePressed',addPoint,1,8);
  assert.ok(await evaluate(ui(add)+'?.matches(":active")'));
  await mouse('mouseReleased',addPoint,0,8);
  await wait(field,'Shift-click opens the named sheet form while the narrow navigation arrows remain separate');
  assert.deepEqual(await evaluate(`[${ui(field)}.value,${ui(field)}.selectionStart,${ui(field)}.selectionEnd]`),['Sheet7',0,6]);
  await hit('add the default sheet in the narrow strip','.form-popover button[type=submit]');
  await waitForForm();
  await active('Sheet7');
  await until(()=>evaluate(`(() => {
    const added=${ui(tab('Sheet7'))}.getBoundingClientRect(), strip=${ui(tabs)}.getBoundingClientRect();
    return added.left>=strip.left && added.right<=strip.right+1;
  })()`),'the new sheet tab scrolls into view in the narrow tab strip');
  await shot('xlsx-visual-078-new-sheet-in-narrow-tab-strip');
  await history('撤销');
  await until(async()=>!(await order()).includes('Sheet7'),'undo removes only the newly added narrow-strip sheet');
  console.log('XLSX-078: the narrow-strip add button has independent pointer states, selects its default name, and reveals the new active sheet.');

  await until(()=>evaluate('!'+ui(tab('Sheet7'))),'after undo the tab strip has repainted without Sheet7');
  await resize(1660,950);
  await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))');
  await pick('Averages');
  await dragTab('Averages','Grades');
  await ordered('Grades','Averages');
  await active('Averages');
  assert.deepEqual(await native('Grades','H2'),originalFormula);
  await history('撤销');
  await ordered('Averages','Grades');
  await active('Averages');
  await history('重做');
  await ordered('Grades','Averages');
  await active('Averages');
  const inline = '.worksheet-tab-name';
  async function rename() {
    const at = await mousePoint(tab('Averages'));
    for (const count of [1,2]) {
      await mouse('mousePressed',at,1,0,count);
      await mouse('mouseReleased',at,0,0,count);
    }
    await wait(inline,'the tab name opens for editing at the label');
    assert.deepEqual(await evaluate(`[${ui(inline)}.value,${ui(inline)}.selectionStart,${ui(inline)}.selectionEnd]`),['Averages',0,'Averages'.length]);
  }
  await rename();
  const priorRename = await status();
  const width = () => evaluate(ui(inline)+'?.getBoundingClientRect().width');
  const shortWidth = await width();
  await call('Input.insertText',{text:'Harbor readings with a longer'});
  await until(async()=>await width()>shortWidth+24,'the name field expands with the typed text');
  await pressEnter(inline,'Invalid/Name');
  await until(()=>evaluate(ui(inline)+'?.readOnly === false && Boolean('+ui('#notice')+'?.textContent)'),
    'the invalid sheet name remains in the editable rename field');
  assert.equal((await status()).revision,priorRename.revision);
  await key('Escape',27);
  await wait(tab('Averages'),'invalid tab renaming can be cancelled');
  await rename();
  await pressEnter(inline,'Grades');
  await until(()=>evaluate(ui(inline)+'?.readOnly === false && Boolean('+ui('#notice')+'?.textContent)'),'duplicate sheet name leaves the original tab and editable field');
  await key('Escape',27);
  await wait(tab('Averages'),'Esc keeps the original worksheet name');
  assert.equal((await status()).revision,priorRename.revision);
  await rename();
  await pressEnter(inline,'Harbor averages and readings');
  await active('Harbor averages and readings');
  assert.equal((await native('Grades','H2')).formulaBarValue,"='Harbor averages and readings'!A2*2");
  await history('撤销');
  await active('Averages');
  await rename();
  await evaluate(ui(inline)+'.value = "Harbor Averages"');
  await mouseClick(name);
  await active('Harbor Averages');
  const namedFormula = await native('Grades','H2');
  assert.equal(namedFormula.formulaBarValue,"='Harbor Averages'!A2*2");
  assert.equal(namedFormula.value,'20');
  await history('撤销');
  await active('Averages');
  assert.deepEqual(await native('Grades','H2'),originalFormula);
  await history('重做');
  await active('Harbor Averages');
  assert.deepEqual(await native('Grades','H2'),namedFormula);
  console.log('XLSX-079: native label editing resizes as text grows, rejects illegal and duplicate names, and preserves the sheet identity on Enter and blur.');
  await dragTab('Harbor Averages','Grades',true);
  try { await active('Harbor Averages (2)') }
  catch (error) {
    throw new Error(error.message+' · '+JSON.stringify({order:await order(),painted:await displayedOrder(),
      notice:await evaluate(ui('#notice')+'?.textContent')}),{cause:error});
  }
  const duplicate = 'Harbor Averages (2)';
  assert.deepEqual((await order()).slice(0,3),['Grades',duplicate,'Harbor Averages']);
  assert.equal((await native(duplicate,'A2')).value,'10');
  await history('撤销');
  await until(async()=>!(await order()).includes(duplicate),'undo removes the duplicated tab');
  await history('重做');
  await active(duplicate);
  const more=await mousePoint(add);
  await mouse('mousePressed',more,1,8);await mouse('mouseReleased',more,0,8);
  await wait(field,'the fixed add button opens the default sheet name');
  assert.deepEqual(await evaluate(`[${ui(field)}.value,${ui(field)}.selectionStart,${ui(field)}.selectionEnd]`),['Sheet8',0,6]);
  await hit('submit the default new worksheet','.form-popover button[type=submit]');
  await waitForForm();
  await active('Sheet8');
  await wait(cell('A1')+'.worksheet-active-cell','the new sheet opens on its first cell');
  await history('撤销');
  await until(async()=>!(await order()).includes('Sheet8'),'undo removes the new sheet');
  await history('重做');
  await active('Sheet8');
  await saveDocument();
  await reopenSavedOffice(fixture,grid);
  assert.ok((await order()).includes('Sheet8'));
  assert.deepEqual((await order()).slice(0,3),['Grades',duplicate,'Harbor Averages']);
  assert.deepEqual(await native('Grades','H2'),namedFormula);
  assert.equal((await native('Harbor Averages','A2')).value,'10');
  assert.equal((await native(duplicate,'A2')).value,'10');
  if (savedChecklistSamples) copyFileSync(join(project,fixture),join(savedChecklistSamples,'xlsx-visual-tabs-reopened.xlsx'));
  console.log('XLSX-078 XLSX-079 XLSX-080: fixed add control, duplicate-name recovery, rename on blur, move and copy, native references, history and reopening checked.');
}
