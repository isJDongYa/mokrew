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
import {copyFileSync,readFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync} from 'fflate';

const fixture = 'xlsx-57-retention-fill-series.xlsx';
const dispatch='xlsx-46-retention-grid-workbench.xlsx';
export const xlsxFillSeriesFixtures = [fixture];
export const dispatchFillFixtures = [dispatch];
export const checkDispatchFill = context => checkXlsxFillSeries(context,true);
const grid = '.worksheet-grid:not([hidden])';
const cell = ref => grid+' td[data-cell='+JSON.stringify(ref)+']';
const handle = grid+' .worksheet-fill-handle:not([hidden])';
const name = '.worksheet-formula-editing > input:first-child';
const tool = caption => '.document-ribbon button[aria-label='+JSON.stringify(caption)+']';
const form = '.form-popover';
const selector = title => form+' [aria-label='+JSON.stringify(title)+']';
const sheetTab = title => '.worksheet-tab[aria-label='+JSON.stringify(title)+']';

export async function checkXlsxFillSeries({openOffice,reopenSavedOffice,saveDocument,activeDocument,evaluate,until,shot,hit,resize,project,
  savedChecklistSamples,host,call,pressEnter,valueOf,ui,passed,mouseClick,gridValue},dispatchOnly=false) {
  const wait = (selector,caption) => until(()=>evaluate('Boolean('+ui(selector)+')'),caption);
  const history = caption => hit(caption,'.office-quick-actions button:not(:disabled)[aria-label='+JSON.stringify(caption)+']');
  const shown = (ref,value) => until(()=>evaluate(ui(cell(ref))+'?.textContent.trim() === '+JSON.stringify(String(value))),ref+' renders '+value);
  const frame = () => evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))');
  async function select(ref) {
    await pressEnter(name,ref);
    await wait(cell(ref.split(':')[0])+'.worksheet-active-cell','active selection '+ref);
    await frame();
  }
  const point = selector => evaluate(`(() => {
    const item=${ui(selector)};
    const rect=item.getBoundingClientRect();
    const x=(rect.left+rect.right)/2, y=(rect.top+rect.bottom)/2;
    if(!item.contains(document.elementFromPoint(x,y))) throw new Error('Fill pointer target obscured: '+${JSON.stringify(selector)});
    return {x,y};
  })()`);
  async function drag(from,to,whileHeld) {
    await select(from);
    await wait(handle,'actual fill handle appears at the selection edge');
    const a=await point(handle), b=await point(cell(to));
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...a});
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...a,button:'left',buttons:1,clickCount:1});
    for(let i=1;i<=4;i++) await call('Input.dispatchMouseEvent',{type:'mouseMoved',button:'left',buttons:1,
      x:a.x+(b.x-a.x)*i/4,y:a.y+(b.y-a.y)*i/4});
    await whileHeld?.();
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',...b,button:'left',clickCount:1});
  }
  async function dragBetween(from,to,modifiers=0,whileHeld) {
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...from,button:'left',buttons:1,clickCount:1,modifiers});
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...to,button:'left',buttons:1,modifiers});
    await whileHeld?.();
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',...to,button:'left',clickCount:1,modifiers});
  }
  async function key(key,windowsVirtualKeyCode,character) {
    await call('Input.dispatchKeyEvent',{type:'keyDown',key,windowsVirtualKeyCode,text:character});
    await call('Input.dispatchKeyEvent',{type:'keyUp',key,windowsVirtualKeyCode});
  }
  async function rightClick(selector) {
    const at = await point(selector);
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...at,button:'right',buttons:2,clickCount:1});
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',...at,button:'right',clickCount:1});
  }
  async function series(range,mode,step,{unit='day',visibleOnly=false}={}) {
    await select(range);
    await hit('show native fill series controls',tool('填充序列'));
    await wait(form,'the fill form is available');
    await valueOf(selector('序列类型'),mode);
    await valueOf(selector('步长或倍率'),String(step));
    await valueOf(selector('日期单位'),unit);
    await valueOf(selector('填充范围'),visibleOnly?'visible':'all');
    await hit('apply native series',form+' button[type=submit]');
  }
  const read = async sheet => {
    const data=await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'grid',sheet,
      rowStart:1,columnStart:1,rowCount:8,columnCount:10});
    return Object.fromEntries(data.content.rows.flatMap(row=>row.cells.map(cell=>[cell.ref,cell])));
  };
  const first='workbook:sheet:1', second='workbook:sheet:2';
  const awaitRevision = () => until(async() => {
    const status = await host.runtime.dispatch('document.status',{id:await activeDocument()});
    return await evaluate(ui(grid)+'?.dataset.documentRevision') === String(status.revision);
  },'the grid displays the current native revision');

  await resize(1710,1000);
  if (dispatchOnly) {
    await openOffice(dispatch,grid);
    await hit('edit two adjacent series','.document-mode[aria-label="编辑"]');
    await wait(name,'edit Dispatch');
    const source=await host.runtime.dispatch('document.status',{id:await activeDocument()});
    await drag('B6:C6','C9',()=>shot('L093-drag'));
    const pair=async(a,b,total)=>{
      await shown('B9',a);
      await shown('C9',b);
      await shown('B6',16);
      await shown('C6',14);
      await until(()=>evaluate(ui('[data-summary=sum]')+'?.dataset.value==='+JSON.stringify(String(total))),'sum '+total);
      assert.equal((await host.runtime.dispatch('document.status',{id:await activeDocument()})).cursor,source.cursor+1);
    };
    await pair(19,17,132);
    await shot('L093-series');
    for(const mode of ['复制单元格','以序列方式填充']){
      await hit('change gesture result','.worksheet-fill-options:not([hidden])');
      await hit(mode,'[role=menuitemradio][aria-label='+JSON.stringify(mode)+']');
      if (mode==='复制单元格') {
        await pair(16,14,120);
        await shot('L094-repeat');
      } else await pair(19,17,132);
    }
    await history('撤销');
    await until(()=>evaluate(ui(name)+'?.value==="B6:C6"'),'restore the two-cell seed');
    await shown('B6',16);
    await shown('C6',14);
    assert.equal((await host.runtime.dispatch('document.status',{id:await activeDocument()})).cursor,source.cursor);
    await shot('L093-undo');
    passed('XLSX-L-093','XLSX-L-094');
    return;
  }
  await openOffice(fixture,grid);
  await hit('edit the native series workbook','.document-mode[aria-label="编辑"]');
  await wait(name,'editing mode is ready');
  await select('B2');
  await hit('use the Home ribbon for the format seed','[role=tab][aria-label="开始"]');
  await hit('make the fill source bold',tool('加粗')+':not(:disabled)');
  await until(async()=>Number((await read(first)).B2?.style?.fontWeight)>=600,'the source has an authored bold format');
  const status = async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const beforeOptions = await status();
  await drag('B2','B5');
  await shown('B3',19);
  await shown('B5',21);
  const choices = '.worksheet-fill-options:not([hidden])';
  const option = label=>'[role=menuitemradio][aria-label='+JSON.stringify(label)+']';
  async function changeFill(label,expected) {
    await hit('open options at the filled selection',choices);
    await hit('replace the last fill with '+label,option(label));
    await shown('B3',expected);
    assert.equal((await status()).cursor,beforeOptions.cursor+1);
  }
  await changeFill('仅填充格式','');
  assert.ok(Number((await read(first)).B3?.style?.fontWeight)>=600);
  await changeFill('不带格式填充',19);
  assert.ok(!(Number((await read(first)).B3?.style?.fontWeight)>=600));
  await changeFill('复制单元格',18);
  await shown('B3',18);
  await shown('B5',18);
  assert.equal((await read(first)).B4.textKind,'number');
  assert.ok(Number((await read(first)).B3?.style?.fontWeight)>=600);
  await hit('reopen the selected fill mode',choices);
  assert.equal(await evaluate(ui(option('复制单元格'))+'.getAttribute("aria-checked")'),'true');
  await key('Escape',27);
  await until(()=>evaluate('!'+ui(option('复制单元格'))),'Escape closes the active fill options');
  await history('撤销');
  await shown('B3','');
  await shown('B5','');
  assert.equal((await status()).cursor,beforeOptions.cursor);
  await history('重做');
  await shown('B3',18);
  await shown('B5',18);
  console.log('XLSX-058: copying, series, formatting and unformatted fill all replace the same undo step.');
  passed('XLSX-E069');

  async function doubleFill(ref) {
    await select(ref);
    await wait(handle,'double-clickable fill handle on '+ref);
    const seed = await point(handle);
    for (const clicks of [1,2]) {
      await call('Input.dispatchMouseEvent',{type:'mousePressed',...seed,button:'left',buttons:1,clickCount:clicks});
      await call('Input.dispatchMouseEvent',{type:'mouseReleased',...seed,button:'left',clickCount:clicks});
    }
  }
  const doubleBase = await status();
  await doubleFill('C2');
  await shown('C5',5);
  await shown('C6','');
  assert.equal((await status()).cursor,doubleBase.cursor+1);
  await history('撤销');
  await shown('C5','');
  await history('重做');
  await shown('C5',5);
  await select('H20');
  await pressEnter('.worksheet-formula-input','250');
  await shown('H20',250);
  const isolated = await status();
  await doubleFill('H20');
  await shown('H21','');
  await frame();
  assert.equal((await status()).cursor,isolated.cursor);
  await history('撤销');
  await shown('H20','');
  assert.equal((await status()).cursor,isolated.cursor-1);
  console.log('XLSX-057: double-click applies one fill to the adjacent data boundary and preserves an isolated seed.');
  await series('C2:C5','linear',3);
  await shown('C3',5);
  await shown('C4',8);
  await shown('C5',11);
  passed('XLSX-E070');
  await series('D2:D5','growth',2);
  await shown('D3',6);
  await shown('D4',12);
  await shown('D5',24);
  passed('XLSX-E071');
  await series('E2:E5','date',1,{unit:'month'});
  await shown('E3','2026/02/28');
  await shown('E4','2026/03/31');
  await shown('E5','2026/04/30');
  assert.equal((await read(first)).E4.style.numberFormat,'yyyy/mm/dd');
  passed('XLSX-E072');

  await drag('F2','F5');
  await shown('F3',36);
  await shown('F5',36);
  assert.deepEqual(['F2','F3','F4','F5'].map((ref,index)=>'B'+(index+2)+'*2'),Object.values(
    Object.fromEntries(Object.entries(await read(first)).filter(([ref])=>/^F[2-5]$/u.test(ref)))).map(cell=>cell.formula));
  await shot('xlsx-57-formula-and-calendar-series');
  passed('XLSX-E073');

  await dragBetween(await point(cell('B2')),await point(cell('C3')));
  const quickBold = '.worksheet-quick-format button[aria-label="加粗"]';
  await wait(quickBold,'mouse selection opens quick formatting');
  assert.equal(await evaluate(ui(quickBold)+'.getAttribute("aria-pressed")'),'mixed');
  await mouseClick(quickBold);
  await until(async()=>Number((await read(first)).C3?.style?.fontWeight) >= 600,'quick formatting writes through the native style edit');
  await awaitRevision();
  await rightClick(cell('B2'));
  await wait('[role=menuitem][aria-label="剪切"]','cell context offers native editing actions');
  await wait('.menu-with-toolbar '+quickBold,'cell context has a formatting toolbar');
  await shot('xlsx-direct-cell-menu');
  await key('Escape',27);
  await select('B2:C3');
  const boundary = () => evaluate('(() => {const box='+ui(cell('B2'))+'.getBoundingClientRect(); return {x:box.left+2,y:box.top+box.height/2};})()');
  await dragBetween(await boundary(),await point(cell('G6')),process.platform==='darwin'?4:2,
    ()=>wait(grid+'[data-range-dragging="copy"]','the platform copy modifier sets the live drag mode'));
  await shown('G6',18);
  await shown('H7',5);
  await shown('B2',18);
  await select('G6:H7');
  const copyBorder = await evaluate('(() => {const box='+ui(cell('G6'))+'.getBoundingClientRect(); return {x:box.left+2,y:box.top+box.height/2};})()');
  await dragBetween(copyBorder,await point(cell('G9')),0,
    ()=>wait(grid+'[data-range-dragging="move"]','the ordinary pointer sets the live move mode'));
  await shown('G9',18);
  await shown('H10',5);
  await shown('G6','');

  await mouseClick(cell('H2'));
  await key('7',55,'7');
  await key('Tab',9);
  await shown('H2',7);
  await wait(cell('I2')+'.worksheet-active-cell','Tab advances to the next column');
  await key('8',56,'8');
  await key('Tab',9);
  await shown('I2',8);
  await wait(cell('J2')+'.worksheet-active-cell','continuous typing keeps grid focus');

  await select('J5');
  await pressEnter('.worksheet-formula-input','40');
  await shown('J5',40);
  const revision = async () => (await host.runtime.dispatch('document.status',{id:await activeDocument()})).revision;
  const initial = await revision();
  await drag('J5','J2',async () => {
    await wait(cell('J2')+'[data-fill-preview]','upward fill previews the target while the pointer is held');
    const feedback = caption=>until(()=>evaluate(ui('.worksheet-entry-status')+'?.textContent.includes('+JSON.stringify(caption)+')'),caption);
    await feedback('向上 填充 J2:J5 3 格');
    const control = process.platform==='darwin' ? {key:'Meta',code:'MetaLeft',windowsVirtualKeyCode:91,modifiers:4}
      : {key:'Control',code:'ControlLeft',windowsVirtualKeyCode:17,modifiers:2};
    await call('Input.dispatchKeyEvent',{type:'keyDown',...control});
    await feedback('向上 复制 J2:J5 3 格');
    await call('Input.dispatchKeyEvent',{type:'keyUp',...control,modifiers:0});
    await feedback('向上 填充 J2:J5 3 格');
    await key('Escape',27);
  });
  await shown('J2','');
  assert.equal(await revision(),initial);
  await drag('J5','J2');
  await shown('J2',37);
  await shown('J3',38);
  await shown('J4',39);
  await shown('J5',40);
  await history('撤销');
  await shown('J2','');
  await history('重做');
  await shown('J2',37);
  const filled = await read(first);
  await drag('J2:J5','J3',async () => {
    await wait(cell('J4')+'[data-fill-shrink]','the contracted series previews clearing the tail');
    await wait(cell('J5')+'[data-fill-shrink]','only the removed tail is marked');
    assert.equal(await evaluate('Boolean('+ui(cell('J3')+'[data-fill-shrink]')+')'),false);
    await shot('xlsx-visual-056-fill-shrink-preview');
  });
  await shown('J2',37);
  await shown('J3',38);
  await shown('J4','');
  await shown('J5','');
  await history('撤销');
  await shown('J4',39);
  await shown('J5',40);
  await history('重做');
  await shown('J4','');
  assert.deepEqual((await read(first)).I2,filled.I2);

  const head = (axis,index) => grid+' [data-axis='+JSON.stringify(axis)+'][data-index='+JSON.stringify(String(index))+']';
  const column = index => head('column',index);
  const row = index => head('row',index);
  const sizes = (first,second,dimension) => evaluate('['+ui(first)+'?.getBoundingClientRect().'+dimension+','+ui(second)+'?.getBoundingClientRect().'+dimension+']');
  async function resizePair(first,second,dimension) {
    await dragBetween(await point(first),await point(second));
    const before = await sizes(first,second,dimension);
    const start = await point(first+' .worksheet-heading-resize');
    const finish = {x:start.x+(dimension==='width'?25:0),y:start.y+(dimension==='height'?10:0)};
    const showGuide = async () => {
      const guide = '.worksheet-resize-guide:not([hidden]) .worksheet-resize-readout';
      await wait(guide,'the resize line has a live readout');
      assert.match(await evaluate(ui(guide)+'.value'),dimension==='width'?/B:C.*字符/u:/6:7.*磅/u);
    };
    const beforeDrag = await revision();
    await dragBetween(start,finish,0,async () => { await showGuide(); await key('Escape',27) });
    assert.deepEqual(await sizes(first,second,dimension),before);
    assert.equal(await revision(),beforeDrag);
    await dragBetween(start,finish,0,showGuide);
    await until(async()=>{
      const current = await sizes(first,second,dimension);
      return current.every((size,index)=>size>before[index]+4) && Math.abs(current[0]-current[1])<2;
    },'both selected headings resize in one gesture');
    const resized = await sizes(first,second,dimension);
    const checkSizes = expected => until(async()=>{
      const actual = await sizes(first,second,dimension);
      return actual.every((value,index)=>Math.abs(value-expected[index])<2);
    },'the current headings display the exact resize history');
    await history('撤销');
    await checkSizes(before);
    await history('重做');
    await checkSizes(resized);
  }
  await resizePair(column(2),column(3),'width');
  await resizePair(row(6),row(7),'height');
  await rightClick(column(2));
  for (const title of ['插入列','删除列','列宽','按内容调整列宽','隐藏列']) {
    await wait('[role=menuitem][aria-label='+JSON.stringify(title)+']','column context action '+title);
  }
  await key('Escape',27);
  await shot('xlsx-direct-grid-gestures');

  await hit('switch to the worksheet with a real filter',sheetTab('Visible service only'));
  await shown('A5','Return');
  assert.equal(await evaluate('!'+ui(cell('B4'))),true);
  const filter = cell('C1')+' .worksheet-filter-button';
  const openFilter = async (selector = filter) => {
    await wait(selector,'the current grid has a filter control');
    await mouseClick(selector);
  };
  const filterDialog = '.worksheet-filter-picker';
  const search = filterDialog+' input[type=search]';
  const choice = label => filterDialog+' .worksheet-filter-choice[title='+JSON.stringify(label)+'] input';
  await openFilter();
  await wait(choice('Ready'),'filter loads the real values in the column');
  assert.equal(await evaluate(ui(filter)+'?.getAttribute("aria-expanded")'),'true');
  await shot('xlsx-direct-filter-values');
  assert.equal(await evaluate(ui(choice('Ready'))+'.checked'),true);
  assert.equal(await evaluate(ui(choice('Excluded'))+'.checked'),false);
  await valueOf(search,'Excl');
  await evaluate(ui(search)+'.dispatchEvent(new Event("input",{bubbles:true}))');
  await wait(choice('Excluded'),'filter search finds matching values');
  assert.equal(await evaluate('!'+ui(choice('Ready'))),true);
  assert.ok(await evaluate(ui(filterDialog+' .worksheet-filter-all')+'?.textContent.includes("全选匹配项")'));
  assert.equal(await evaluate(ui(choice('Excluded'))+'.checked'),true);
  await mouseClick(filterDialog+' .worksheet-filter-add input');
  await hit('apply the checked values in the filter',filterDialog+' button[aria-label="确定"]');
  await until(()=>evaluate(ui(filter)+'?.dataset.filtered === "false"'),'selecting every value clears the active criterion');
  assert.equal(await evaluate(ui(filter)+'?.getAttribute("aria-expanded")'),'false');
  assert.equal(await evaluate('!'+ui(cell('B4'))),true,'clearing an imported filter preserves rows with unknown visibility provenance');
  await openFilter();
  await wait(choice('Ready'),'open the actual values after clearing');
  await mouseClick(choice('Ready'));
  await hit('exclude the Ready records',filterDialog+' button[aria-label="确定"]');
  await until(()=>evaluate('!'+ui(cell('A2'))),'unchecked values are filtered out');
  await openFilter();
  await wait(choice('Ready'),'filtered values stay available for selecting again');
  await mouseClick(choice('Ready'));
  await mouseClick(choice('Excluded'));
  await hit('reapply the original selection of filter values',filterDialog+' button[aria-label="确定"]');
  await shown('A2','Intake');
  await until(()=>evaluate('!'+ui(cell('B4'))),'the excluded row stays hidden');
  await series('B2:B6','linear',5,{visibleOnly:true});
  await shown('B3',10);
  await shown('B5',15);
  await shown('B6',20);
  assert.equal(Number((await read(second)).B4.rawValue),777);
  await shot('xlsx-57-visible-only-filled-series');
  passed('XLSX-E074');

  await saveDocument();
  const path=join(project,fixture);
  const files=unzipSync(readFileSync(path));
  assert.match(Buffer.from(files['xl/worksheets/sheet1.xml']).toString(),/<(?:\w+:)?f>B5\*2<\/(?:\w+:)?f>/u);
  assert.match(Buffer.from(files['xl/worksheets/sheet2.xml']).toString(),/<(?:\w+:)?row[^>]*r="4"[^>]*hidden="1"/u);
  await reopenSavedOffice(fixture,grid);
  await hit('show persisted fill formula sheet',sheetTab('Calibration series'));
  await shown('B5',18);
  await shown('C5',11);
  await shown('D5',24);
  await shown('E5','2026/04/30');
  await shown('F5',36);
  await shown('J2',37);
  await shown('J3',38);
  await shown('J4','');
  await shown('J5','');
  await hit('show persisted filtered series sheet',sheetTab('Visible service only'));
  await shown('B6',20);
  assert.equal(Number((await read(second)).B4.rawValue),777);
  if (savedChecklistSamples) copyFileSync(path,join(savedChecklistSamples,'xlsx57-fill-series-reopened.xlsx'));
  await shot('xlsx-57-fill-series-reopened');
  await hit('enter editing to sort directly from a filter header','.document-mode[aria-label="编辑"]');
  await wait(name,'editing mode is restored');
  await openFilter(cell('A1')+' .worksheet-filter-button');
  await hit('sort the active filter range from its dropdown',filterDialog+' button[aria-label="降序"]');
  await shown('A2','Return');
  assert.equal(Number((await read(second)).B4.rawValue),777);
  const sortedFilter=cell('A1')+' .worksheet-filter-button[data-sorted="descending"]';
  await wait(sortedFilter,'the native sort appears on the correct column button');
  await hit('undo the filter-header sort','.office-quick-actions button[aria-label="撤销"]:not(:disabled)');
  await shown('A2','Intake');
  await hit('redo the filter-header sort','.office-quick-actions button[aria-label="重做"]:not(:disabled)');
  await shown('A2','Return');
  await saveDocument();
  await reopenSavedOffice(fixture,grid);
  await gridValue('Visible service only','A2','Return');
  assert.equal(Number((await read(second)).B4.rawValue),777);
  await shot('xlsx-visual-084-native-filter-sort-icon-reopened');
}
