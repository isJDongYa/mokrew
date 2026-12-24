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

const fixture='xlsx-93-native-range-rules.xlsx';
export const xlsxRangeRuleFixtures=[fixture];
const ruleManagerFixture='xlsx-31-cold-chain-rule-priorities.xlsx';
export const xlsxConditionalManagerFixtures=[ruleManagerFixture];
const filterFixture='xlsx-57-retention-fill-series.xlsx';
export const xlsxValidationOverlayFixtures=[fixture,filterFixture];
const grid='.worksheet-grid:not([hidden])';
const nameBox='.worksheet-formula-editing > input:first-child';
const cutButton='.document-ribbon button[aria-label="剪切选区"]';
const tab=name=>'.worksheet-tab[aria-label='+JSON.stringify(name)+']';
const cell=ref=>grid+' td[data-cell='+JSON.stringify(ref)+']';
const bars=ref=>cell(ref)+' .worksheet-conditional-bar';
const pick=grid+' .sheet-validation-picker:not([hidden])';
const option=value=>'[role=menuitem][aria-label='+JSON.stringify(value)+']';
const clipboardType='web application/x-mokrew-sheet-selection';
const input='workbook:sheet:1';
const reserve='workbook:sheet:2';
const report='workbook:sheet:3';

export async function checkXlsxConditionalManager({activeDocument,call,evaluate,gridValue,hit,host,openOffice,pressEnter,project,
  reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,ui,until}) {
  const panel = '.sheet-conditional-manager';
  const command = label=>panel+' button[aria-label='+JSON.stringify(label)+']:not(:disabled)';
  const optionAt = priority=>panel+' [role=option][data-rule-priority='+JSON.stringify(String(priority))+']';
  const tool = '.document-ribbon button[aria-label="条件格式"]:not(:disabled)';
  const firstSheet = 'Cold chain',secondSheet = 'Carrier scorecard';
  const file = join(project,ruleManagerFixture);
  const original = unzipSync(readFileSync(file));
  const status = async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const wait = (selector,description)=>until(()=>evaluate('Boolean('+ui(selector)+')'),description);
  const cells = async()=>{
    const {content} = await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'grid',sheet:input,
      rowStart:5,rowCount:10,columnStart:2,columnCount:4});
    return content.rows.flatMap(row=>row.cells).map(({ref,value,rawValue,textKind,formula,styleId})=>({ref,value,rawValue,textKind,formula,styleId}));
  };
  const rules = async()=>{
    const {content} = await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'});
    return content.workbook.sheets.map(sheet=>sheet.conditionalFormattingRules);
  };
  const key = async(key,windowsVirtualKeyCode)=>{
    for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key,code:key,windowsVirtualKeyCode});
  };
  const select = async sheet=>{
    await hit('select '+sheet,tab(sheet));
    await wait(tab(sheet)+'[aria-selected=true]',sheet+' is the active worksheet');
  };
  const showManager=async()=>{
    await hit('open the rule manager','.document-ribbon [role=tab][aria-label="开始"]');
    await hit('view native conditional formatting',tool);
    await wait(optionAt(1),'native rule priority is displayed');
  };
  const color = ref=>evaluate('getComputedStyle('+ui(cell(ref))+').backgroundColor');
  await resize(1620,970);
  await openOffice(ruleManagerFixture,grid);
  await hit('enable edits in the conditional formatting copy','.document-mode[aria-label="编辑"]');
  await wait(nameBox,'worksheet edit controls are available');
  await select(firstSheet);
  await pressEnter(nameBox,'D5');
  await gridValue(firstSheet,'D5','10.2');
  const before = await status(),scope = await cells(),baseline = await rules();
  assert.equal(await color('D5'),'rgb(245, 182, 177)');
  await showManager();
  const stop = optionAt(1)+'[data-stop]';
  await wait(stop,'the first rule displays Stop if true');
  const description = await evaluate(ui(stop)+'?.getAttribute("aria-label")');
  assert.match(description,/优先级 1.*D5:D11 D13:D14.*为真则停止/u);
  await hit('preview the authored disconnected rule scope',command('预览规则范围'));
  await wait(cell('D5')+'[data-conditional-preview="applied"]','the first rule applies to D5');
  assert.equal(await evaluate(ui(cell('D12'))+'?.hasAttribute("data-conditional-preview")'),false);
  await hit('select the overlapping second rule',optionAt(2));
  await wait(cell('D5')+'[data-conditional-preview="blocked"]','the stop rule blocks the later match at D5');
  await wait(cell('D6')+'[data-conditional-preview="applied"]','D6 applies the same later rule');
  await shot('xlsx-visual-101-overlap-priority-and-stop');
  await key('Escape',27);
  await until(()=>evaluate('!'+ui(panel)+' && !'+ui(grid+' [data-conditional-preview]')),'closing the preview restores the ordinary worksheet');
  assert.equal((await status()).revision,before.revision);
  assert.deepEqual(await rules(),baseline);

  await select(secondSheet);
  await gridValue(secondSheet,'B9','100');
  const visualPaint = ()=>evaluate(`(() => {
    const bar=${ui(bars('B8'))},icon=${ui(cell('D9')+' .worksheet-conditional-icon')},paint=${ui(cell('C9'))};
    return bar&&icon&&paint&&{bar:bar.dataset.percentage,gradient:getComputedStyle(bar).backgroundImage,
      scale:getComputedStyle(paint).backgroundColor,icon:icon.outerHTML};
  })()`);
  const visual = await until(visualPaint,'the scorecard shows native bars, color scales and icons');
  for (const theme of ['dark','light']) {
    await host.runtime.dispatch('settings.set',{values:{appearance:{theme}}});
    await until(()=>evaluate('document.documentElement.dataset.theme === '+JSON.stringify(theme)),theme+' application palette is active');
    assert.deepEqual(await visualPaint(),visual);
  }
  await shot('xlsx-visual-101-native-bars-scales-and-icons');
  await select(firstSheet);
  await showManager();
  await hit('inspect the second overlapping rule',optionAt(2));
  await hit('move the second rule before the stopping rule',command('提高优先级'));
  await until(async()=>await color('D5')==='rgb(255, 224, 155)','the new priority changes the native overlap result');
  const revised = await rules();
  assert.equal(revised[0][0].id,baseline[0][1].id);
  assert.equal(revised[0][1].id,baseline[0][0].id);
  assert.equal(revised[0][1].stopIfTrue,true);
  assert.deepEqual(await cells(),scope);
  assert.deepEqual(revised[1],baseline[1]);
  const history = label=>hit(label,'.office-quick-actions button[aria-label='+JSON.stringify(label)+']:not(:disabled)');
  await history('撤销');
  await until(async()=>await color('D5')==='rgb(245, 182, 177)','undo restores the stop rule and original paint');
  await history('重做');
  await until(async()=>await color('D5')==='rgb(255, 224, 155)','redo restores the new paint');
  await saveDocument();
  const saved = unzipSync(readFileSync(file));
  assert.deepEqual(saved['xl/worksheets/sheet2.xml'],original['xl/worksheets/sheet2.xml']);
  await reopenSavedOffice(ruleManagerFixture,grid);
  await gridValue(firstSheet,'D5','10.2');
  assert.equal(await color('D5'),'rgb(255, 224, 155)');
  assert.deepEqual(await rules(),revised);
  assert.deepEqual(await cells(),scope);
  if (savedChecklistSamples) copyFileSync(file,join(savedChecklistSamples,'xlsx-visual-101-priority-reopened.xlsx'));
  console.log('XLSX-101: legacy priority and stopping rules, overlap preview and cancellation, workbook palettes, and native priority history and reopen checked.');
}

export async function checkXlsxRangeRules({openOffice,reopenSavedOffice,saveDocument,activeDocument,evaluate,until,shot,hit,resize,
  project,savedChecklistSamples,host,call,pressEnter,mouseClick,ui,passed}) {
  const wait=(selector,caption)=>until(()=>evaluate('Boolean('+ui(selector)+')'),caption);
  const visible=(ref,value)=>until(()=>evaluate(ui(cell(ref))+'?.textContent.trim() === '+JSON.stringify(value)),ref+' renders '+value);
  const percentage=ref=>evaluate('Number('+ui(bars(ref))+'?.dataset.percentage)');
  async function select(ref) {
    await until(()=>evaluate(`new Promise(resolve=>{
      const selector=${JSON.stringify(nameBox)};
      const entry=document.querySelector(selector);
      requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(entry?.isConnected
          && entry===document.querySelector(selector) && entry.getBoundingClientRect().width>0)));
    })`),'worksheet name box is mounted and stable');
    await pressEnter(nameBox,ref);
    await wait(cell(ref.split(':')[0])+'.worksheet-active-cell','worksheet selected '+ref);
    await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))');
  }
  async function clickReady(selector,caption) {
    await until(()=>evaluate(`new Promise(resolve=>{
      const entry=${ui(selector)};
      requestAnimationFrame(()=>requestAnimationFrame(()=>{
        if (!entry?.isConnected || entry!==${ui(selector)} || entry.closest('.menu')?.getAnimations().some(item=>item.playState==='running')) {
          resolve(false);
          return;
        }
        const bounds=entry.getBoundingClientRect();
        const pointer=document.elementFromPoint(bounds.left+bounds.width/2,bounds.top+bounds.height/2);
        resolve(!!pointer && entry.contains(pointer));
      }));
    })`),caption+' can receive pointer input');
    await mouseClick(selector);
  }
  async function shortcut(key) {
    const modifiers=process.platform==='darwin'?4:2;
    await call('Input.dispatchKeyEvent',{type:'rawKeyDown',key,code:'Key'+key.toUpperCase(),modifiers,
      windowsVirtualKeyCode:key.toUpperCase().charCodeAt(0)});
    await call('Input.dispatchKeyEvent',{type:'keyUp',key,code:'Key'+key.toUpperCase(),modifiers});
  }
  let lastMarker;
  async function cut(ref) {
    await select(ref);
    await clickReady(cutButton,'cut selected worksheet cells');
    lastMarker=await until(async()=>{
      const value=await evaluate(`navigator.clipboard.read().then(async items=>{
        const item=items.find(item=>item.types.includes(${JSON.stringify(clipboardType)}));
        return item ? (await item.getType(${JSON.stringify(clipboardType)})).text():'';
      })`).catch(()=>'');
      return value && value!==lastMarker ? value:false;
    },'cut placed a native pending move on the clipboard');
  }
  async function paste(ref) {
    await select(ref);
    await clickReady(cell(ref),'the destination cell '+ref);
    await shortcut('v');
  }
  const workbook=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'})).content.workbook;
  const info=async id=>(await workbook()).sheets.find(sheet=>sheet.id===id);
  const reportFormulas=async()=> (await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'grid',sheet:report,
    rowStart:2,columnStart:1,rowCount:1,columnCount:2})).content.rows[0].cells.map(item=>item.formula);
  async function edit() {
    await hit('enter worksheet edit mode','.document-mode[aria-label="编辑"]');
    await wait(nameBox,'worksheet formula editing controls are mounted');
  }
  async function showSheet(name) {
    await clickReady(tab(name),name+' tab');
    await wait(tab(name)+'[aria-selected=true]',name+' selected');
  }
  async function openList(ref,first,second) {
    await select(ref);
    await clickReady(pick,'show validation choices for '+ref);
    await wait(option(first),first+' is presented by the transferred rule');
    await clickReady(option(second),second+' is selectable');
  }

  await resize(1740,1000);
  await openOffice(fixture,grid);
  await visible('A2','10');
  await until(()=>percentage('A5').then(value=>value===100),'original grouped data bar reaches 100%');
  await edit();
  await cut('A3:C4');
  await paste('G4');
  await visible('G4','30');
  await visible('G5','50');
  await until(async()=>await percentage('G4')<await percentage('G5'),'partial cut retained one variable-width data bar group');
  assert.deepEqual((await info(input)).conditionalFormattingRules[0].ranges,['A2','A5','G4:G5']);
  assert.ok((await info(input)).dataValidations.some(item=>item.ranges.join(' ')==='H4:H5'));
  await shot('xlsx-93-partial-cut-grouped-data-bars');
  await hit('undo the partial move','.office-quick-actions button[aria-label="撤销"]');
  await visible('A3','30');
  await cut('A2:C5');
  await showSheet('Reserve line');
  await visible('E8','Before');
  await paste('D8');
  await visible('F11','180');
  await until(async()=>await percentage('D8')<await percentage('D10') && await percentage('D10')<await percentage('D11'),
    'destination draws different data-bar widths from the native range');
  const originalRules = (await info(reserve)).conditionalFormattingRules;
  const paintedBars = () => evaluate(`['D8','D10','D11'].map(ref => {
    const cell = document.querySelector('td[data-cell="'+ref+'"]');
    const bar = cell.querySelector('.worksheet-conditional-bar');
    const paint = getComputedStyle(bar);
    return [bar.dataset.percentage,paint.backgroundImage,paint.backgroundColor,getComputedStyle(cell).backgroundColor];
  })`);
  const originalPaint = await paintedBars();
  for (const theme of ['light','dark']) {
    await host.runtime.dispatch('settings.set',{values:{appearance:{theme}}});
    await until(() => evaluate('document.documentElement.dataset.theme === ' + JSON.stringify(theme)),theme+' worksheet theme is active');
    assert.deepEqual(await paintedBars(), originalPaint, 'authored data bars and fills retain the same paint across application themes');
    assert.deepEqual((await info(reserve)).conditionalFormattingRules, originalRules);
    await shot('xlsx-visual-038-native-conditional-bars-'+theme);
  }
  assert.deepEqual(await reportFormulas(),["'Reserve line'!$D$9","SUM('Reserve line'!D8:D11)"]);
  assert.deepEqual((await info(reserve)).dataValidations.map(item=>[item.source,item.ranges]),
    [['base',['E12']],['base',['E8:E11']],['x14',['F8:F11']]]);
  await select('E8');
  await clickReady(pick,'open the moved list');
  await wait(option('Ready'),'Ready choice renders');
  await until(()=>evaluate(`(() => { const menu=${ui(option('Hold'))}?.closest('.menu'); return !!menu && Number(getComputedStyle(menu).opacity)===1 })()`),
    'validation choices have painted');
  await shot('xlsx-93-moved-validation-choices-and-bars');
  await clickReady(option('Hold'),'select the moved Hold choice');
  await visible('E8','Hold');
  await openList('E12','Before','After');
  await visible('E12','After');
  await saveDocument();
  const saved=join(project,fixture);
  const packageXml=unzipSync(readFileSync(saved));
  const reserveXml=Buffer.from(packageXml['xl/worksheets/sheet2.xml']).toString();
  assert.match(reserveXml,/sqref="D8:D11"/u);
  assert.match(reserveXml,/<xm:sqref>F8:F11<\/xm:sqref>/u);
  assert.doesNotMatch(Buffer.from(packageXml['xl/worksheets/sheet1.xml']).toString(),/conditionalFormatting|dataValidation/u);
  await reopenSavedOffice(fixture,grid);
  await showSheet('Reserve line');
  await visible('E8','Hold');
  await visible('E12','After');
  await until(async()=>await percentage('D8')<await percentage('D11'),'reopened native file renders the grouped data bars');
  await shot('xlsx-93-native-cut-rules-reopened');
  if(savedChecklistSamples) copyFileSync(saved,join(savedChecklistSamples,'xlsx93-native-cut-rules-reopened.xlsx'));
  passed('XLSX-E136','XLSX-E137');
}

export async function checkXlsxValidationOverlay({activeDocument,call,evaluate,hit,host,mouseClick,mousePoint,openOffice,
  pressEnter,project,reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,toggleMax,ui,until,valueOf}) {
  const wait=(selector,caption)=>until(()=>evaluate('Boolean('+ui(selector)+')'),caption);
  const revision=async()=> (await host.runtime.dispatch('document.status',{id:await activeDocument()})).revision;
  const state=async()=> (await host.runtime.dispatch('document.status',{id:await activeDocument()}));
  const read=async()=> (await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'grid',sheet:input,
    rowStart:2,rowCount:4,columnStart:1,columnCount:3})).content.rows.flatMap(row=>row.cells);
  const view=async()=> (await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'})).content.workbook
    .sheets.find(item=>item.id===input).view;
  const active=ref=>wait(cell(ref)+'.worksheet-active-cell','the worksheet selected '+ref);
  const focus=selector=>until(()=>evaluate('document.activeElement === '+ui(selector)),'focus returns to '+selector);
  const keyboard=async (key,code,modifiers=0)=>{
    await call('Input.dispatchKeyEvent',{type:'keyDown',key,code:key,windowsVirtualKeyCode:code,modifiers,
      ...(key==='Enter'?{text:'\r',unmodifiedText:'\r'}:{})});
    await call('Input.dispatchKeyEvent',{type:'keyUp',key,code:key,windowsVirtualKeyCode:code,modifiers});
  };
  const rectangle=selector=>evaluate(ui(selector)+'?.getBoundingClientRect().toJSON()');
  const css=selector=>evaluate('getComputedStyle('+ui(selector)+').backgroundColor');
  const editor=grid+' .worksheet-cell-input';
  const handle=grid+' .worksheet-fill-handle:not([hidden])';
  const menu= '.menu:has('+option('Hold')+')';
  const setting=async theme=>{
    await host.runtime.dispatch('settings.set',{values:{appearance:{theme}}});
    await until(()=>evaluate('document.documentElement.dataset.theme === '+JSON.stringify(theme)),theme+' theme is active');
  };
  async function contrast(foreground,background) {
    const colors = await evaluate(`(() => {
      const canvas=document.createElement('canvas');
      canvas.width=canvas.height=1;
      const context=canvas.getContext('2d',{willReadFrequently:true});
      const luminance=color=>{
        context.clearRect(0,0,1,1);
        context.fillStyle=color;
        context.fillRect(0,0,1,1);
        const values=Array.from(context.getImageData(0,0,1,1).data).slice(0,3)
          .map(value=>value/255).map(value=>value<=0.04045?value/12.92:((value+0.055)/1.055)**2.4);
        return 0.2126*values[0]+0.7152*values[1]+0.0722*values[2];
      };
      const text=getComputedStyle(${ui(foreground)}).color;
      const surface=getComputedStyle(${ui(background)}).backgroundColor;
      const ink=luminance(text),paper=luminance(surface);
      return {text,surface,contrast:(Math.max(ink,paper)+0.05)/(Math.min(ink,paper)+0.05)};
    })()`);
    assert.ok(colors.contrast>=4.5,JSON.stringify(colors));
  }
  const edit=()=>hit('edit a workbook copy','.document-mode[aria-label="编辑"]');
  const history=label=>hit(label,'.office-quick-actions button[aria-label='+JSON.stringify(label)+']:not(:disabled)');
  const ready=()=>until(()=>evaluate(ui(cell('B4'))+'?.textContent.trim() === "Ready"'),'B4 displays its original value');
  await resize(1520,920);
  await openOffice(fixture,grid);
  await edit();
  await wait(nameBox,'the name box is ready');
  await pressEnter(nameBox,'B4');
  await active('B4');
  await hit('open the View ribbon','.document-ribbon [role=tab][aria-label="视图"]');
  await hit('open freeze options','.document-ribbon button[aria-label="冻结窗格"]');
  await hit('freeze above and left of the selected cell',option('冻结至第3行A列'));
  await until(async()=> (await view()).pane?.topLeftCell==='B4','the first column and first three rows are frozen');
  await active('B4');
  const initial=await state(), original=await read();
  await wait(pick,'the frozen boundary validation button is visible');
  await wait(handle,'the same cell has an independent fill grip');
  assert.ok((await rectangle(pick)).left>(await rectangle(cell('B4'))).right);
  assert.notDeepEqual(await mousePoint(pick),await mousePoint(handle));
  await setting('light');
  await mouseClick(pick);
  await wait(option('Hold'),'the pointer opened only the validation choices');
  await until(()=>evaluate('Number(getComputedStyle('+ui(menu)+').opacity)===1'),'the validation menu has finished animating');
  const light=await css(menu);
  await contrast(option('Hold'),menu);
  await shot('xlsx-visual-089-frozen-validation-light');
  await setting('dark');
  await wait(option('Hold'),'the same list survives the theme change');
  assert.notEqual(await css(menu),light);
  await shot('xlsx-visual-089-frozen-validation-dark');
  await contrast(option('Hold'),menu);
  await active('B4');
  assert.equal(await revision(),initial.revision);
  await keyboard('Escape',27);
  await until(()=>evaluate('!'+ui(menu)),'Escape closes only the validation menu');
  await focus(editor);
  await ready();
  assert.deepEqual(await read(),original);

  const zoom='.sheet-status-tools input[data-zoom]';
  await resize(640,760);
  let flipped=false;
  const probes=[];
  for (let scale=150;scale<=260;scale+=5) {
    await valueOf(zoom,scale+'%');
    await until(()=>evaluate('Number(getComputedStyle('+ui(grid)+').zoom) === '+scale/100),'the scaled validation anchor updates');
    await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)))');
    const [button,target]=await Promise.all([rectangle(pick),rectangle(cell('B4'))]);
    probes.push([scale,button?.left,button?.right,target?.left,target?.right]);
    if (button && target && button.right<target.left) { flipped=true; break }
  }
  assert.ok(flipped,'the validation button flips inside the owning viewport '+JSON.stringify(probes));
  await mousePoint(pick);
  await keyboard('ArrowDown',40,1);
  await wait(option('Ready'),'Alt+Down opens the selected cell list');
  await focus(option('Ready'));
  await keyboard('ArrowDown',40);
  await focus(option('Hold'));
  await shot('xlsx-visual-089-validation-flipped-at-edge');
  await keyboard('Enter',13);
  try {
    await until(()=>evaluate(ui(cell('B4'))+'?.textContent.trim() === "Hold"'),'Enter writes the focused native option');
  } catch (error) {
    const observed=await evaluate(`({active:document.activeElement?.outerHTML.slice(0,240),menu:Boolean(${ui(menu)}),
      value:${ui(cell('B4'))}?.textContent,notice:${ui('#notice')}?.textContent})`);
    throw new Error(error.message+' · '+JSON.stringify({observed,native:(await read()).find(item=>item.ref==='B4')}),{cause:error});
  }
  await active('B4');
  await focus(editor);
  const changed=await read();
  assert.equal((await state()).cursor,initial.cursor+1);
  const codec=item=>[item.textKind==='text' ? item.formulaBarValue : item.rawValue,item.value,item.textKind,item.formula,item.style];
  const before=new Map(original.map(item=>[item.ref,codec(item)]));
  const after=new Map(changed.map(item=>[item.ref,codec(item)]));
  assert.deepEqual(after.get('B4').slice(1,4),['Hold','text',undefined]);
  for (const [ref,value] of before) if (ref!=='B4') assert.deepEqual(after.get(ref),value,ref);
  assert.deepEqual(after.get('B4').at(-1),before.get('B4').at(-1));
  await resize(1520,920);
  await history('撤销');
  await ready();
  assert.deepEqual(await read(),original);
  await history('重做');
  await until(async()=>JSON.stringify(await read())===JSON.stringify(changed),'one redo restores the result and surrounding cells');
  await saveDocument();
  await reopenSavedOffice(fixture,grid);
  assert.equal((await view()).pane?.topLeftCell,'B4');
  for (const item of await read()) assert.deepEqual(codec(item),after.get(item.ref),item.ref);
  if (savedChecklistSamples) copyFileSync(join(project,fixture),join(savedChecklistSamples,'xlsx-visual-089-validation-reopened.xlsx'));

  await toggleMax(false);
  await openOffice(filterFixture,grid);
  await edit();
  await hit('show the worksheet with an authored filter',tab('Visible service only'));
  const filter=cell('C1')+' .worksheet-filter-button';
  const picker='.worksheet-filter-picker';
  const search=picker+' input[type=search]:not(:disabled)';
  await wait(filter,'the worksheet filter button is visible');
  await pressEnter(nameBox,'C5');
  await active('C5');
  const filterBefore=await state();
  await mouseClick(filter);
  await wait(search,'the filter list reads its native values');
  await focus(search);
  const filterDark=await css(picker);
  await contrast(picker,picker);
  await shot('xlsx-visual-ui-038-filter-dark');
  await setting('light');
  await focus(search);
  await contrast(picker,picker);
  assert.notEqual(await css(picker),filterDark);
  await active('C5');
  assert.equal(await revision(),filterBefore.revision);
  await shot('xlsx-visual-ui-038-filter-light');
  await keyboard('Escape',27);
  await until(()=>evaluate('!'+ui(picker)),'Escape closes the filter without changing the selected cell');
  await active('C5');
  assert.equal(await revision(),filterBefore.revision);
  console.log('XLSX-UI-002 XLSX-UI-038 XLSX-089: validation and fill hit zones, frozen anchor and edge flip, keyboard selection, both overlays in both themes, native undo/redo and reopen checked.');
}
