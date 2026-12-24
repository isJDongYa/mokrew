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
import { startContinuousPainter } from './xlsx-edit-mode.mjs';
import { selectNameBoxRange } from './xlsx-name-box-selection.mjs';
import assert from 'node:assert/strict';
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

const name = 'xlsx-48-coating-register-styles.xlsx';
export const xlsxStyleFixtures = [name];
const address = ref => `.worksheet-grid td[data-cell="${ref}"]`;
const command = caption => `.document-ribbon [data-office-command=${JSON.stringify(caption)}]:not(:disabled)`;
const menu = caption => `[role=menuitem][aria-label=${JSON.stringify(caption)}]`;

export async function checkXlsxFormatPickers({activeDocument,call,evaluate,hit,host,mouseClick,mousePoint,openOffice,
  pressEnter,project,reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,tree,ui,until}) {
  const grid = '.worksheet-grid:not([hidden])';
  const field = '.worksheet-formula-editing > input:first-child';
  const popup = '.sheet-picker[role=dialog]';
  const picker = caption=>'.document-ribbon button[aria-label='+JSON.stringify(caption)+']:not(:disabled)';
  const choice = value=>popup+' [data-style-choice='+JSON.stringify(value)+']';
  const chip = value=>popup+' [data-color-choice='+JSON.stringify(value)+']';
  const wait = (selector,description)=>until(()=>evaluate('Boolean('+ui(selector)+')'),description);
  const status = async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const catalog = async()=> (await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'})).content.workbook;
  const read = async()=>Object.fromEntries((await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'grid',
    sheet:'workbook:sheet:1',rowStart:2,rowCount:2,columnStart:1,columnCount:4})).content.rows.flatMap(item=>item.cells.map(cell=>[cell.ref,cell])));
  const key = async(key,code,number)=>{
    for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key,code,windowsVirtualKeyCode:number,
      ...(key==='Enter' && type==='keyDown' ? {text:'\r',unmodifiedText:'\r'} : {})});
  };
  const history = label=>hit(label,'.office-quick-actions button[aria-label='+JSON.stringify(label)+']:not(:disabled)');
  const select = async reference=>{
    await pressEnter(field,reference);
    await wait(address(reference)+'.worksheet-active-cell','the existing cell '+reference+' owns the format tools');
  };
  const open = async label=>{
    await wait(picker(label),'format button '+label+' is ready');
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
    await evaluate(`window.pickerClicks = [];document.addEventListener('click',event=>{
      window.pickerClicks.push([event.target.closest('button')?.getAttribute('aria-label'),
        event.target.isConnected,document.activeElement?.className]);
    },{capture:true,once:true})`);
    await mouseClick(picker(label));
    try { await wait(popup,'show '+label+' using the current workbook') }
    catch(error) {
      const diagnostic = await evaluate(`({clicks:window.pickerClicks,button:${ui(picker(label))}?.outerHTML,notice:${ui('#notice')}?.textContent})`);
      throw new Error(error.message+' · '+JSON.stringify(diagnostic),{cause:error});
    }
  };
  const close = async()=>{
    await key('Escape','Escape',27);
    await until(()=>evaluate('!'+ui(popup)),'Escape closes the format picker');
  };
  const hover = async selector=>{
    const at = await mousePoint(selector);
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...at});
  };
  const preview = address('B2')+' .worksheet-style-preview';
  await resize(1640,960);
  await openOffice(name,grid);
  await hit('enable XLSX format editing','.document-mode[aria-label="编辑"]');
  await wait(field,'the grid owns an editable selection');
  await hit('show Home styling','.document-ribbon [data-office-tab=home]');
  await select('B2');
  const before=await read(), unchanged=await status();
  await open('字体');
  assert.equal(await evaluate(ui(popup+' [role=option][aria-selected=true]')+'?.dataset.styleChoice'),before.B2.style.fontFamily);
  await call('Input.insertText',{text:'Cambria'});
  await wait(choice('Cambria'),'filter the font options by name');
  await key('ArrowDown','ArrowDown',40);
  try {
    await until(()=>evaluate(ui(preview+' .worksheet-cell-text')+'?.style.fontFamily.includes("Cambria")'),
      'arrow navigation previews Cambria inside the selected cell');
  } catch(error) {
    const state=await evaluate(`({
      focus:document.activeElement?.outerHTML.slice(0,360),
      option:${ui(choice('Cambria'))}?.outerHTML,
      previews:[...document.querySelectorAll('.worksheet-style-preview')].slice(0,4).map(node=>[node.parentNode.dataset.cell,node.outerHTML.slice(0,380)]),
    })`);
    throw new Error(error.message+' · '+JSON.stringify(state),{cause:error});
  }
  assert.equal((await status()).revision,unchanged.revision);
  await close();
  await until(()=>evaluate('!'+ui(preview)+' && document.activeElement === '+ui(picker('字体'))),'Escape restores the original paint and picker focus');
  await open('字体');
  await call('Input.insertText',{text:'Cambria'});
  await key('Enter','Enter',13);
  await until(async()=>(await read()).B2.style.fontFamily==='Cambria','Enter commits only the typed font');
  assert.equal((await status()).cursor,unchanged.cursor+1);
  await history('撤销');
  await until(async()=>(await read()).B2.style.fontFamily===before.B2.style.fontFamily,'undo restores the authored font');
  await history('重做');
  await until(async()=>(await read()).B2.style.fontFamily==='Cambria','redo restores the chosen font');
  await open('字号');
  await call('Input.insertText',{text:'410'});
  await key('Enter','Enter',13);
  await until(()=>evaluate(ui(popup+' [role=status]')+'?.textContent.includes("409")'),'a value beyond the native size bound is explained');
  assert.equal((await status()).cursor,unchanged.cursor+1);
  await close();
  await open('字号');
  await call('Input.insertText',{text:'13.5'});
  await wait(choice('13.5'),'fractional size is an editable combo option');
  await key('Enter','Enter',13);
  await until(async()=>(await read()).B2.style.fontSize===13.5,'the fractional size commits without coercion');
  const theme = (await catalog()).theme.palette.find(slot=>slot.index===6);
  assert.ok(theme?.color);
  await open('填充颜色');
  await wait(chip('theme:6'),'the workbook theme supplies its own slot');
  assert.equal(await evaluate(ui(chip('theme:6')+' .sheet-picker-swatch')+'?.style.getPropertyValue("--sheet-picker-color")'),theme.color);
  const beforeColor = await status();
  await hover(chip('theme:6'));
  await until(()=>evaluate('Boolean('+ui(preview)+')'),'hover paints the workbook color on the selected cell');
  assert.equal((await status()).revision,beforeColor.revision);
  await hover(popup+' .sheet-color-custom input');
  await until(()=>evaluate('!'+ui(preview)),'leaving the swatch restores authored fill');
  await mouseClick(chip('theme:6'));
  await until(async()=>(await read()).B2.style.fillColorSource?.index===6,'click stores the theme index');
  await history('撤销');
  await until(async()=>(await read()).B2.style.fillColorSource?.index!==6,'undo restores the prior fill');
  await history('重做');
  await until(async()=>(await read()).B2.style.fillColorSource?.index===6,'redo restores the selected theme slot');
  await open('字体颜色');
  const custom=popup+' .sheet-color-custom input';
  await mouseClick(custom);
  await call('Input.dispatchKeyEvent',{type:'keyDown',key:'a',code:'KeyA',windowsVirtualKeyCode:65,
    modifiers:process.platform==='darwin'?4:2,...(process.platform==='darwin'?{commands:['selectAll']}:{})});
  await call('Input.dispatchKeyEvent',{type:'keyUp',key:'a',code:'KeyA',windowsVirtualKeyCode:65});
  await call('Input.insertText',{text:'#6751CA'});
  await mouseClick(popup+' .sheet-color-custom button[type=submit]');
  await until(async()=>(await read()).B2.style.fontColorSource?.rgb==='FF6751CA','custom color stores the precise ARGB');
  await open('字体颜色');
  await wait(popup+' [aria-label="最近使用的颜色"] [data-color-choice="rgb:FF6751CA"][aria-pressed=true]',
    'recent colors show the current explicit color with a check');
  await wait(chip('auto'),'the automatic text option remains available');
  await shot('xlsx-visual-ui-019-theme-recent-and-custom');
  await close();
  await select('B3');
  assert.ok(before.B3.style.backgroundColor);
  await open('填充颜色');
  await mouseClick(chip('none'));
  await until(async()=>!(await read()).B3.style.backgroundColor,'No fill clears the cell fill');
  await open('字体颜色');
  await mouseClick(chip('auto'));
  await until(async()=>(await read()).B3.style.fontColorSource?.kind==='auto','Automatic stores XLSX automatic color');
  const after = await read();
  const values = records=>Object.fromEntries(Object.entries(records).map(([reference,cell])=>
    [reference,[cell.value,cell.rawValue,cell.formula,cell.textKind]]));
  assert.deepEqual(values(after),values(before));
  for(const reference of Object.keys(before).filter(ref=>ref!=='B2'&&ref!=='B3')) assert.deepEqual(after[reference],before[reference]);
  const filename = join(project,name), original=unzipSync(readFileSync(filename));
  await saveDocument();
  await reopenSavedOffice(name,grid);
  const saved=readFileSync(filename), packageParts=unzipSync(saved);
  for (const entry of Object.keys(original).filter(part=>!['xl/styles.xml','xl/worksheets/sheet1.xml'].includes(part))) {
    assert.deepEqual(packageParts[entry],original[entry],entry);
  }
  const {createXlsxDocumentSession}=await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')).href);
  const native = [...createXlsxDocumentSession(name,saved).ast().worksheets.values()][0].cellPresentations;
  const savedFont=native.get('B2').resolvedStyle.font;
  assert.deepEqual([savedFont.name,savedFont.size,savedFont.color.kind,savedFont.color.rgb],['Cambria',13.5,'rgb','FF6751CA']);
  assert.equal(native.get('B2').resolvedStyle.fill.foreground.index,6);
  assert.equal(native.get('B3').resolvedStyle.fill.pattern,'none');
  assert.equal(native.get('B3').resolvedStyle.font.color.kind,'auto');
  assert.deepEqual(values(await read()),values(after));
  if (savedChecklistSamples) copyFileSync(filename,join(savedChecklistSamples,'xlsx-visual-format-pickers-reopened.xlsx'));
  console.log('XLSX-UI-017 XLSX-UI-019: filter, arrows and Enter, fractional size and bounded input, hover/cancel, theme, automatic, no fill and RGB round trip checked.');
}

export async function checkXlsxQuickFormat({activeDocument,call,evaluate,hit,host,mouseClick,mousePoint,openOffice,
  project,reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,ui,until}) {
  const grid='.worksheet-grid:not([hidden])';
  const field='.worksheet-formula-editing > input:first-child';
  const editor=grid+' .worksheet-cell-input';
  const toolbar='.worksheet-quick-format[role=toolbar]';
  const bold=toolbar+' button[aria-label="加粗"]:not(:disabled)';
  const current=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const read=async()=>Object.fromEntries((await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'grid',
    sheet:'workbook:sheet:1',rowStart:2,rowCount:8,columnStart:1,columnCount:4})).content.rows
    .flatMap(row=>row.cells).map(cell=>[cell.ref,cell]));
  const wait=(selector,description)=>until(()=>evaluate('Boolean('+ui(selector)+')'),description);
  const same=expected=>until(async()=>JSON.stringify(await read())===JSON.stringify(expected),'the native cell styles match the expected state');
  const key=async(key,windowsVirtualKeyCode)=>{
    for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key,code:key,windowsVirtualKeyCode});
  };
  const history=label=>hit(label,'.office-quick-actions button[aria-label='+JSON.stringify(label)+']:not(:disabled)');
  async function drag() {
    await mouseClick(address('B7'));
    await until(()=>evaluate('!'+ui(toolbar)),'selection elsewhere clears prior quick format');
    const first=await mousePoint(address('B2')), last=await mousePoint(address('C3'));
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...first,button:'left',buttons:1,clickCount:1});
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...last,button:'left',buttons:1});
    assert.equal(await evaluate('Boolean('+ui(toolbar)+')'),false);
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',...last,button:'left',buttons:0,clickCount:1});
    await wait(bold,'the stable worksheet selection reveals the quick format bar');
    await until(()=>evaluate(ui(field)+'?.value === "B2:C3"'),'the toolbar targets the selected cells');
    await until(()=>evaluate('Number(getComputedStyle('+ui(toolbar)+').opacity)===1'),'the quick-format controls have settled');
  }
  await resize(1580,940);
  await openOffice(name,grid);
  await hit('enable worksheet formatting','.document-mode[aria-label="编辑"]');
  await wait(field,'the worksheet is in edit mode');
  const original=await read(), baseline=await current();
  await drag();
  const frame=await evaluate(`(() => {
    const tools=${ui(toolbar)}.getBoundingClientRect();
    const selection=${ui(address('B2'))}.getBoundingClientRect();
    return {bottom:tools.bottom,top:selection.top};
  })()`);
  assert.ok(frame.bottom<=frame.top,JSON.stringify(frame));
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...await mousePoint(bold)});
  await wait(bold,'the floating formatting bar remains while the pointer crosses onto it');
  assert.equal((await current()).revision,baseline.revision);
  await shot('xlsx-visual-ui-022-quick-format-hover');
  await key('Escape',27);
  await until(()=>evaluate('!'+ui(toolbar)+' && document.activeElement === '+ui(editor)),'Esc clears the mini toolbar and restores grid focus');
  assert.equal(await evaluate(ui(field)+'?.value'),'B2:C3');
  await same(original);
  await drag();
  await key('F2',113);
  await until(()=>evaluate('!'+ui(toolbar)+' && '+ui(grid)+'?.dataset.entryMode === "edit"'),'inline editing gets focus without the toolbar');
  await key('Escape',27);
  assert.equal((await current()).revision,baseline.revision);

  await drag();
  const weight=await evaluate(ui(bold)+'?.getAttribute("aria-pressed") === "true"') ? 400 : 700;
  await mouseClick(bold);
  const refs=['B2','B3','C2','C3'];
  await until(async()=>{
    const cells=await read();
    return refs.every(ref=>cells[ref]?.style?.fontWeight===weight);
  },'quick formatting applies the indicated weight to the four selected cells');
  const changed=await read();
  assert.equal((await current()).cursor,baseline.cursor+1);
  assert.deepEqual(changed.B7,original.B7);
  const contents=item=>[item?.rawValue,item?.textKind,item?.formula,item?.occupied ?? false];
  for (const ref of refs) assert.deepEqual(contents(changed[ref]),contents(original[ref]));
  await history('撤销');
  await same(original);
  await history('重做');
  await same(changed);
  await saveDocument();
  await reopenSavedOffice(name,grid);
  const native=await read();
  for (const ref of [...refs,'B7']) assert.deepEqual(native[ref].style,changed[ref].style,ref);
  if (savedChecklistSamples) copyFileSync(join(project,name),join(savedChecklistSamples,'xlsx-visual-ui-022-quick-format-reopened.xlsx'));
  console.log('XLSX-UI-022: stable selection, live hover, Escape and edit dismissal, real formatting, history and native reopen verified.');
}

export async function checkXlsxStyleContext({openOffice,activeDocument,reopenSavedOffice,saveDocument,evaluate,until,
  shot,hit,valueOf,resize,project,savedChecklistSamples,host,ui,pressEnter,call,mouseClick}) {
  const grid = '.worksheet-grid:not([hidden])';
  const field = '.worksheet-formula-editing > input:first-child';
  const status = async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const native = async()=>{
    const view = await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'grid',sheet:'workbook:sheet:1',
      rowStart:2,rowCount:7,columnStart:2,columnCount:4});
    return Object.fromEntries(view.content.rows.flatMap(row=>row.cells).map(cell=>[cell.ref,cell]));
  };
  const select = async ref=>{
    const revision=String((await status()).revision);
    await until(()=>evaluate(ui(grid)+'?.dataset.documentRevision === '+JSON.stringify(revision)),'the current style projection has painted');
    await pressEnter(field,ref);
    await until(()=>evaluate(ui(field)+'?.value === '+JSON.stringify(ref)),'the selected style range is '+ref);
  };
  const output = async(label,expected)=>until(()=>evaluate(`(() => {
    const field=${ui(command(label))};
    return (field?.selectedOptions?.[0]?.textContent ?? field?.getAttribute('aria-description'))===${JSON.stringify(expected)};
  })()`),
    label+' displays the selection style '+expected);
  const key = async (key,code,windowsVirtualKeyCode,modifiers=0)=>{
    await call('Input.dispatchKeyEvent',{type:'keyDown',key,code,windowsVirtualKeyCode,modifiers});
    await call('Input.dispatchKeyEvent',{type:'keyUp',key,code,windowsVirtualKeyCode,modifiers});
  };
  const format = '.sheet-cell-format[open]';
  const gridInput=grid+' .worksheet-cell-input';
  const gridFocus=()=>until(()=>evaluate('document.activeElement === '+ui(gridInput)),'focus returns to the selected worksheet range');
  const formatShortcut=async()=>{
    await key('1','Digit1',49,process.platform==='darwin'?4:2);
    await until(()=>evaluate('Boolean('+ui(format)+')'),'the current worksheet opens its Format Cells dialog');
    assert.ok(await evaluate(ui(format+' header small')+'?.textContent.includes("B2, D2")'));
    assert.ok(await evaluate(ui(format)+'?.contains(document.activeElement)'));
    assert.equal(await evaluate(ui(field)+'?.value'),'B2,D2');
  };
  const history = label=>hit(label,'.office-quick-actions button[aria-label='+JSON.stringify(label)+']:not(:disabled)');
  await resize(1760,960);
  await openOffice(name,grid);
  await hit('edit formatting in the copied fixture','.document-mode[aria-label="编辑"]');
  await hit('open the Home ribbon','.document-ribbon [role=tab][aria-label="开始"]');
  await select('D2');
  await output('字体','Courier New');
  const authored = await native();
  await valueOf(command('数字格式'),'0.00');
  try { await until(async()=> (await native()).D2.style.numberFormat==='0.00','the second selected cell has its native number format') }
  catch (error) {
    throw new Error(error.message+' · '+JSON.stringify({numberFormat:(await native()).D2?.style?.numberFormat,
      notice:await evaluate(ui('#notice')+'?.textContent'),selected:await evaluate(ui(field)+'?.value')}),{cause:error});
  }
  const seeded = await native();
  await history('撤销');
  await until(async()=> (await native()).D2.style.numberFormat===authored.D2.style.numberFormat,'undo restores the authored format');
  await history('重做');
  await until(async()=> (await native()).D2.style.numberFormat==='0.00','redo restores the applied number format');
  await select('B2,D2');
  await output('字体','混合');
  await output('数字格式','混合');
  await until(()=>evaluate('Boolean('+ui('.document-ribbon .office-color[data-sheet-mixed]')+')'),'mixed color uses a distinct swatch state');
  await shot('xlsx-visual-ui-013-mixed-style-disjoint-range');
  const prepared = await status();
  await gridFocus();
  const inactive=grid+' td[aria-selected=true]:not(.worksheet-active-cell)';
  await until(()=>evaluate('Boolean('+ui(inactive)+')'),'one selected cell is distinct from the active cell');
  const outline=await evaluate('getComputedStyle('+ui(inactive)+').boxShadow');
  await formatShortcut();
  await until(()=>evaluate('getComputedStyle('+ui(inactive)+').boxShadow !== '+JSON.stringify(outline)),
    'the grid displays inactive selection while the format dialog has focus');
  await shot('xlsx-visual-ui-004-disjoint-range-in-format-dialog');
  await key('Escape','Escape',27);
  await gridFocus();
  assert.equal((await status()).revision,prepared.revision);
  assert.deepEqual(await native(),seeded);
  await formatShortcut();
  await until(()=>evaluate('Boolean('+ui(format+' button[type=submit]:not(:disabled)')+')'),'native format preview is ready');
  await mouseClick(format+' button[type=submit]');
  await gridFocus();
  assert.equal((await status()).revision,prepared.revision);
  assert.equal(await evaluate(ui(field)+'?.value'),'B2,D2');
  const baseline = await status();
  await hit('align only the two selected cells',command('居中'));
  await until(async()=>{
    const cells=await native();
    return ['B2','D2'].every(ref=>cells[ref].style.textAlign==='center');
  },'center alignment applies to both disjoint cells');
  const changed=await native();
  assert.equal((await status()).cursor,baseline.cursor+1);
  for (const ref of ['B2','D2']) assert.deepEqual([changed[ref].value,changed[ref].textKind,changed[ref].formula],
    [seeded[ref].value,seeded[ref].textKind,seeded[ref].formula]);
  for (const ref of ['C2','B7']) assert.deepEqual(changed[ref],seeded[ref]);
  await history('撤销');
  await until(async()=>JSON.stringify(await native())===JSON.stringify(seeded),'undo restores both distinct original cell styles');
  await history('重做');
  await until(async()=>JSON.stringify(await native())===JSON.stringify(changed),'redo restores the disjoint format transaction');
  await select('B2,D2');
  await until(()=>evaluate(ui(command('居中'))+'?.getAttribute("aria-pressed") === "true"'),'the ribbon indicates the shared alignment');
  const bold = command('加粗');
  const pressed = value=>until(()=>evaluate(ui(bold)+'?.getAttribute("aria-pressed") === '+JSON.stringify(value)),
    'the native bold control shows '+value);
  await pressed('mixed');
  const beforeBold = await status();
  await gridFocus();
  await key('b','KeyB',66,process.platform==='darwin' ? 4 : 2);
  await pressed('true');
  const boldCells = await native();
  assert.equal((await status()).cursor,beforeBold.cursor+1);
  assert.deepEqual([boldCells.B2.style.fontWeight,boldCells.D2.style.fontWeight],[700,700]);
  await hit('toggle the same formatting through the ribbon',bold);
  await pressed('false');
  const plain = await native();
  assert.equal((await status()).cursor,beforeBold.cursor+2);
  assert.deepEqual([plain.B2.style.fontWeight,plain.D2.style.fontWeight],[400,400]);
  await history('撤销');
  await pressed('true');
  await history('重做');
  await pressed('false');
  for (const ref of ['C2','B7']) assert.deepEqual(plain[ref],changed[ref]);
  await saveDocument();
  await reopenSavedOffice(name,grid);
  const disk=await native();
  for (const ref of ['B2','D2','C2','B7']) assert.deepEqual([disk[ref].value,disk[ref].textKind,disk[ref].formula,disk[ref].style],
    [plain[ref].value,plain[ref].textKind,plain[ref].formula,plain[ref].style]);
  if (savedChecklistSamples) copyFileSync(join(project,name),join(savedChecklistSamples,'xlsx-style-context-reopened.xlsx'));
  console.log('XLSX-UI-004 XLSX-UI-005 XLSX-UI-013 XLSX-UI-016: focus, format dialog scope and cancellation, native mixed styles and a disjoint alignment transaction with undo/redo and reopen checked.');
}

export async function checkXlsxStyles({ openOffice, activeDocument, reopenSavedOffice, saveDocument, evaluate, until, shot, passed,
  hit, click, mouseClick, mousePoint, call, valueOf, resize, project, savedChecklistSamples, host, ui, waitForForm, pressEnter, tree }) {
  const { createXlsxDocumentSession } = await import(pathToFileURL(join(tree, 'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')).href);
  const file = join(project, name);
  const reopen = () => createXlsxDocumentSession(file, readFileSync(file));
  const model = session => [...session.ast().worksheets.values()][0];
  const cellStyle = (session, ref) => model(session).cellPresentations.get(ref).resolvedStyle;
  const cellSource = (session, ref) => model(session).cellPresentations.get(ref).styleSource;
  const styleBook = session => session.ast().textResources.styles;
  const before = reopen();
  assert.deepEqual(before.ast().parseDiagnostics, []);
  assert.equal(styleBook(before).cellStyleFormats[1].fontId, 3);
  assert.equal(styleBook(before).cellFormats[4].fontId, 4);
  assert.equal(styleBook(before).cellFormats[4].applyFont, false);
  assert.equal(styleBook(before).cellFormats[5].applyFont, true);
  assert.deepEqual(styleBook(before).namedStyles.map(style => style.name), ['Normal', 'Coating approved']);
  assert.equal(model(before).layout.normalFont.name, 'Carlito');
  assert.deepEqual(cellSource(before, 'D3'), { kind: 'row', cell: undefined, row: 4, column: 5 });
  assert.deepEqual(cellSource(before, 'C3'), { kind: 'cell', cell: 0, row: 4, column: undefined });
  assert.deepEqual(cellSource(before, 'D2'), { kind: 'column', cell: undefined, row: undefined, column: 5 });
  assert.equal(cellSource(before, 'A2').kind, 'default');
  assert.equal(cellStyle(before, 'B7').protection.hidden, true);
  assert.equal(cellStyle(before, 'C7').protection.locked, false);
  assert.equal(cellStyle(before, 'D2').protection.locked, true);
  assert.equal(model(before).cells.find(cell => cell.reference === 'B7').formula.text, 'B10+B11+39');
  assert.equal(cellStyle(before, 'B8').fill.foreground.tint, 0.4);
  assert.equal(cellStyle(before, 'C8').font.color.index, 0);
  assert.equal(before.ast().textResources.theme.fonts.major.latin, 'Arial');
  assert.equal(before.ast().textResources.theme.fonts.minor.latin, 'Menlo');
  assert.equal(cellStyle(before, 'D8').font.name, 'Arial');
  const tableStyle = styleBook(before).tableStyles.styles[0];
  assert.equal(tableStyle.table && tableStyle.pivot, true);
  assert.deepEqual(tableStyle.elements, [{ type: 'wholeTable', dxfId: 0 }, { type: 'firstRowStripe', size: 2, dxfId: 0 },
    { type: 'firstSubtotalRow', dxfId: 0 }]);
  const native = reopen();
  const sheetId = model(native).id;
  const edit = { kind: 'sheet.setRangeStyle', sheetId, range: 'B9', style: { font: { bold: true } } };
  assert.deepEqual(native.apply(edit).changedNodeIds, [`xlsx:range-format:${sheetId}:B9`]);
  assert.equal(cellStyle(native, 'B9').font.bold, true);
  assert.equal(native.undo(), true);
  assert.equal(cellStyle(native, 'B9').font.bold, false);
  assert.equal(native.redo(), true);
  assert.equal(cellStyle(createXlsxDocumentSession(file, native.save()), 'B9').font.bold, true);

  await resize(1780, 1040);
  await openOffice(name, address('D9'));
  const paint = ref => evaluate(`(() => {
    const cell = ${ui(address(ref))};
    const text = cell.querySelector('.worksheet-cell-text');
    const css = getComputedStyle(cell), font = getComputedStyle(text);
    return { value: text.textContent, color: font.color, family: font.fontFamily, size: font.fontSize,
      weight: font.fontWeight, slant: font.fontStyle, decoration: font.textDecorationLine,
      background: css.backgroundColor, image: css.backgroundImage, line: cell.style.borderLeftWidth,
      stroke: css.borderLeftWidth, strokeStyle: css.borderLeftStyle, zoom: cell.currentCSSZoom,
      lines: text.childElementCount, left: parseFloat(text.style.left), top: parseFloat(text.style.top),
      align: text.firstElementChild.dataset.alignment, transform: text.style.transform, script: text.dataset.fontScript,
      diagonals: [...cell.querySelectorAll('.worksheet-cell-diagonal line')].map(line => line.dataset.direction) };
  })()`);
  // The desktop driver can emulate a different pixel ratio from the native display.
  // Compare against the browser's rendering of an independent edge at the same CSS zoom.
  const border = async ({ line, stroke, strokeStyle, zoom }, width) => {
    if (line !== width + 'px' || !(parseFloat(stroke) > 0) || strokeStyle !== 'solid') return false;
    const expected = await evaluate(`(() => {
      const control = document.createElement('span');
      control.style.cssText = 'position:fixed;visibility:hidden;pointer-events:none;zoom:${zoom};border-left:${width}px solid';
      document.body.append(control);
      try { return getComputedStyle(control).borderLeftWidth } finally { control.remove() }
    })()`);
    return expected === stroke;
  };
  const originalPaint = async () => {
    assert.deepEqual((await paint('B2')).diagonals, ['up', 'down']);
    assert.equal((await paint('B2')).background, 'rgb(216, 238, 231)');
    assert.match((await paint('B2')).family, /Georgia/);
    assert.match((await paint('C2')).family, /Courier New/);
    assert.match((await paint('D2')).family, /Courier New/);
    assert.match((await paint('D3')).family, /Georgia/);
    assert.match((await paint('C3')).family, /Carlito/);
    assert.match((await paint('B4')).image, /repeating-linear-gradient/);
    assert.match((await paint('C4')).image, /linear-gradient/);
    const medium = await paint('B5');
    assert.ok(await border(medium, 2), JSON.stringify(medium));
    assert.ok((await paint('B6')).left > 18);
    assert.equal((await paint('B6')).align, 'left');
    assert.match((await paint('C6')).transform, /rotate\(-45deg\)/);
    assert.equal((await paint('B7')).value, '124');
    assert.equal((await paint('B8')).background, 'rgb(70, 177, 225)');
    assert.equal((await paint('C8')).color, 'rgb(56, 107, 42)');
    assert.match((await paint('D8')).family, /^["']?Arial["']?,/);
  };
  await originalPaint();
  await shot('xlsx-48-source-style-inheritance');
  await hit('open the native cell style editor', 'button.document-mode[aria-label="编辑"]');
  await until(() => evaluate('Boolean(' + ui('.worksheet-formula-editing') + ')'), 'the cell editor is ready');
  await hit('Home ribbon', '.document-ribbon-tabs [role=tab][aria-label="开始"]');
  const selectCell = async ref => {
    const field = '.worksheet-formula-editing > input:first-child';
    const revision = String((await host.runtime.dispatch('document.status',{id:await activeDocument()})).revision);
    await until(()=>evaluate(`Boolean(${ui(field)}) && ${ui('.worksheet-grid:not([hidden])')}?.dataset.documentRevision === ${JSON.stringify(revision)}`),
      'the native style grid is ready for '+ref);
    await pressEnter(field,ref);
    await until(() => evaluate('Boolean(' + ui(address(ref) + '.worksheet-active-cell') + ')'), 'the active style range is ' + ref);
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
  };
  const mutate = async (label, action, test) => {
    const id = await activeDocument();
    const initial = await host.runtime.dispatch('document.status', { id });
    await action();
    try {
      await until(async () => (await host.runtime.dispatch('document.status', { id })).revision > initial.revision && await test(), label);
    }catch(e){
      console.log(label,await paint('B9'),await evaluate(ui('.sheet-picker input')+'?.value'),await evaluate(ui(command(label))+'?.outerHTML'));
      throw e;
    }
    await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))');
  };
  const choose = (label, value, test) => mutate(label, async () => {
    await until(() => evaluate('Boolean(' + ui(command(label)) + ')'), label + ' is available in the ribbon');
    await mouseClick(command(label));
    const picker='.sheet-picker[role=dialog]';
    const custom=label.endsWith('颜色');
    const entry=picker+(custom?' .sheet-color-custom input':' input[role=combobox]');
    await until(()=>evaluate('Boolean('+ui(entry)+')'),label+' is editable');
    await evaluate(ui(entry)+'.select()');
    await call('Input.insertText',{text:value});
    if (custom) await hit('apply '+label,picker+' .sheet-color-custom button[type=submit]');
    else for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'Enter',code:'Enter',windowsVirtualKeyCode:13});
  }, test);
  const toggle = (label, test) => mutate(label, () => hit(label, command(label)), test);
  const pick = (label, option, test) => mutate(option, async () => {
    await hit(label, command(label));
    await hit(option, menu(option));
  }, test);
  const b9 = () => paint('B9');
  await selectCell('B9');
  await choose('字体', 'Arial', async () => (await b9()).family.includes('Arial'));
  await choose('字号', '18', async () => (await b9()).size === '24px');
  await toggle('加粗', async () => (await b9()).weight === '700');
  await toggle('斜体', async () => (await b9()).slant === 'italic');
  await toggle('下划线', async () => (await b9()).decoration.includes('underline'));
  await pick('更多字体格式', '删除线', async () => (await b9()).decoration.includes('line-through'));
  await pick('更多字体格式', '上标', async () => (await b9()).script === 'superscript');
  await choose('字体颜色', '#912d38', async () => (await b9()).color === 'rgb(145, 45, 56)');
  await choose('填充颜色', '#edf5e6', async () => (await b9()).background === 'rgb(237, 245, 230)');
  await toggle('边框', async () => border(await b9(), 1));
  await toggle('右对齐', async () => (await b9()).align === 'right');
  const previousTop = (await b9()).top;
  await toggle('顶部对齐', async () => (await b9()).top < previousTop);
  const previousLeft = (await b9()).left;
  await toggle('增加缩进', async () => (await b9()).left < previousLeft);
  await toggle('自动换行', async () => (await b9()).lines > 1);
  await toggle('锁定单元格', async () => await evaluate(ui(command('锁定单元格')) + '?.getAttribute("aria-pressed")') === 'false');
  await selectCell('C9');
  const palette = (await host.runtime.dispatch('document.preview', { id: await activeDocument(), view: 'workbench' })).content.workbook;
  assert.ok(palette.namedStyles?.some(style => style.name === 'Coating approved'), 'the live workbench exposes this workbook’s named style');
  assert.equal(await evaluate(ui(command('单元格样式'))+'?.disabled'),false,'the named style gallery is enabled');
  await choose('单元格样式', 'Coating approved', async () => (await paint('C9')).family.includes('Georgia'));
  await pick('更多字体格式', '下标', async () => (await paint('C9')).script === 'subscript');
  await pick('文字方向', '向上旋转 45°', async () => (await paint('C9')).transform.includes('rotate(-45deg)'));
  await selectCell('C4');
  await choose('填充颜色', '#ffeadc', async () => (await paint('C4')).image === 'none' && (await paint('C4')).background === 'rgb(255, 234, 220)');

  await selectCell('B9');
  await mutate('the format painter copies only formatting from B9 to D9', async () => {
    await hit('format painter', command('格式刷'));
    await until(()=>evaluate('Boolean('+ui('.worksheet-grid[data-format-painter]')+')'),'grid enters paint mode');
    await mouseClick(address('D9'));
  }, async () => (await paint('D9')).background === 'rgb(237, 245, 230)' && (await paint('D9')).value === 'Top coat pending');
  const history = label=>hit(label,'.office-quick-actions button[aria-label='+JSON.stringify(label)+']:not(:disabled)');
  const region = async()=>{
    const preview = await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'grid',sheet:sheetId,
      rowStart:9,rowCount:4,columnStart:2,columnCount:5});
    return Object.fromEntries(preview.content.rows.flatMap(row=>row.cells).map(cell=>[cell.ref,cell]));
  };
  const beforePaint = await region();
  await selectNameBoxRange({ pressEnter, evaluate, ui, until }, '.worksheet-formula-editing > input:first-child', 'B9:C9');
  await startContinuousPainter({ mousePoint, call, evaluate, until, ui });
  await until(()=>evaluate('Boolean('+ui(address('B9')+' .worksheet-paint-source')+')'),'the source range has its own visible marker');
  assert.equal(await evaluate('getComputedStyle('+ui(address('B9')+' .worksheet-paint-source')+').borderTopStyle'),'dotted');
  assert.match(await evaluate('getComputedStyle('+ui(address('D11'))+').cursor'),/paintbrush/u);
  await shot('xlsx-visual-068-continuous-format-brush');
  for (const row of [10,11]) {
    await mutate('the same brush applies the patterned formatting to row '+row,async()=>{
      const revision = String((await host.runtime.dispatch('document.status',{id:await activeDocument()})).revision);
      await until(()=>evaluate('Boolean('+ui(address('D'+row))+' && '+ui(address('E'+row))+') && '
        +ui('.worksheet-grid')+'?.dataset.documentRevision === '+JSON.stringify(revision)),
      'the current grid has painted the next brush destination');
      const start = await mousePoint(address('D'+row)), end = await mousePoint(address('E'+row));
      await call('Input.dispatchMouseEvent',{type:'mousePressed',...start,button:'left',buttons:1,clickCount:1});
      await call('Input.dispatchMouseEvent',{type:'mouseMoved',...end,button:'left',buttons:1});
      await call('Input.dispatchMouseEvent',{type:'mouseReleased',...end,button:'left',buttons:0,clickCount:1});
    },async()=>{
      const cells = await region();
      return cells['D'+row]?.styleId===beforePaint.B9.styleId && cells['E'+row]?.styleId===beforePaint.C9.styleId;
    });
    assert.equal(await evaluate(ui('.worksheet-grid')+'.dataset.formatPainter'),'persistent');
  }
  const paintedRegion = await region();
  assert.deepEqual([paintedRegion.D10.value,paintedRegion.D10.textKind,paintedRegion.D11.value,paintedRegion.D11.textKind],
    [beforePaint.D10.value,beforePaint.D10.textKind,beforePaint.D11.value,beforePaint.D11.textKind]);
  await history('撤销');
  await until(async()=>(await region()).D11.styleId===beforePaint.D11.styleId,'undo restores the second target without touching its value');
  await history('重做');
  await until(async()=>(await region()).D11.styleId===paintedRegion.D11.styleId,'redo restores the second brush stroke');
  await evaluate(ui('.worksheet-grid [data-active-pane] .worksheet-scroll')+'.focus({preventScroll:true})');
  for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  await until(()=>evaluate('!'+ui('.worksheet-grid[data-format-painter]')+' && !'+ui('.worksheet-paint-source')),'Escape disarms the brush and removes only its source overlay');
  await saveDocument();
  if (savedChecklistSamples) copyFileSync(file, join(savedChecklistSamples, 'xlsx-48-ui-format-painted.xlsx'));
  const painted = reopen();
  assert.equal(model(painted).cells.find(cell => cell.reference === 'D9').styleIndex, model(painted).cells.find(cell => cell.reference === 'B9').styleIndex);
  for (const row of [10,11]) for (const [destination,source] of [['D','B'],['E','C']]) {
    assert.equal(model(painted).cells.find(cell=>cell.reference===destination+row).styleIndex,
      model(painted).cells.find(cell=>cell.reference===source+'9').styleIndex);
  }
  await reopenSavedOffice(name,'.worksheet-grid:not([hidden])');
  await gridValueAfterPaint();
  if (!await evaluate('Boolean('+ui('.worksheet-formula-editing')+')')) {
    await hit('resume editing the reopened style workbook','button.document-mode[aria-label="编辑"]');
  }
  async function gridValueAfterPaint() {
    await until(async()=> (await paint('D11')).value === paintedRegion.D11.value && (await paint('D11')).weight === '700',
      'the reopened desktop worksheet shows the original value and the painted format');
  }
  await selectCell('D9');
  await toggle('清除格式', async () => (await paint('D9')).family.includes('Courier New') && (await paint('D9')).value === 'Top coat pending');
  await shot('xlsx-48-native-cell-style-editor');
  await mutate('the edited differential format paints only the matched cell', async () => {
    await hit('conditional formatting manager', command('条件格式'));
    await hit('edit the authored rule', '.sheet-conditional-manager button[aria-label="编辑规则"]');
    for (const [label, value] of [['粗体','off'], ['斜体','on'], ['下划线','double']]) {
      await valueOf(`.sheet-conditional-manager select[aria-label="${label}"]`, value);
    }
    await evaluate(`(() => { const fill = ${ui('.sheet-conditional-manager input[aria-label="填充颜色"]')};
      fill.value = '#f7dc9e'; fill.dispatchEvent(new Event('input', {bubbles:true})); })()`);
    await evaluate(ui('.sheet-conditional-editor form') + '.requestSubmit()');
    await waitForForm();
  }, async () => (await paint('C10')).background === 'rgb(247, 220, 158)' && (await paint('C10')).slant === 'italic');
  assert.equal((await paint('C10')).color, 'rgb(25, 76, 76)');
  assert.equal((await paint('C10')).weight, '400');
  assert.match((await paint('C10')).decoration, /underline/);
  await pressEnter('.worksheet-formula > input:first-child', 'B10:B12');
  await mutate('native expression rules stripe the selected record range', async () => {
    await hit('alternating row formatting', command('交替行色'));
    await valueOf('.form-popover [aria-label="行填充颜色"]', '#dcebf8');
    await evaluate(ui('.form-popover form') + '.requestSubmit()');
    await waitForForm();
  }, async () => (await paint('B10')).background === 'rgb(220, 235, 248)' && (await paint('B12')).background === 'rgb(220, 235, 248)');
  assert.notEqual((await paint('B11')).background, 'rgb(220, 235, 248)');
  await hit('Page layout ribbon', '.document-ribbon-tabs [role=tab][data-office-tab=layout]');
  const selectPalette=async name=>{
    await hit('theme menu',command('主题'));
    await hit('palette menu',menu('配色主题'));
    await hit(name,menu(name));
  };
  await mutate('暖土',()=>selectPalette('暖土'), async () => (await paint('B2')).color === 'rgb(165, 83, 55)');
  assert.notEqual((await paint('B8')).background, 'rgb(70, 177, 225)');
  assert.equal((await paint('C8')).color, 'rgb(56, 107, 42)');
  await mutate('the custom palette updates inherited font and fill', async () => {
    await selectPalette('自定义主题颜色');
    assert.equal(await evaluate(ui('.form-popover [aria-label="强调色 1"]') + '.value'), '#a55337');
    await valueOf('.form-popover [aria-label="颜色方案名称"]', 'Coating release');
    await valueOf('.form-popover [aria-label="强调色 1"]', '#6e397c');
    await evaluate(ui('.form-popover form') + '.requestSubmit()');
    await waitForForm();
  }, async () => (await paint('B2')).color === 'rgb(110, 57, 124)');
  const finalTint = (await paint('B8')).background;
  await saveDocument();

  const after = reopen();
  assert.deepEqual(after.ast().parseDiagnostics, []);
  const edited = cellStyle(after, 'B9');
  assert.deepEqual([edited.font.name, edited.font.size, edited.font.bold, edited.font.italic, edited.font.underline, edited.font.strike,
    edited.font.verticalAlignment, edited.font.color.rgb], ['Arial', 18, true, true, 'single', true, 'superscript', 'FF912D38']);
  assert.equal(edited.fill.foreground.rgb, 'FFEDF5E6');
  for (const side of ['left', 'right', 'top', 'bottom']) assert.equal(edited.border[side].style, 'thin');
  assert.deepEqual([edited.alignment.horizontal, edited.alignment.vertical, edited.alignment.indent, edited.alignment.wrapText], ['right', 'top', 1, true]);
  assert.equal(edited.protection.locked, false);
  assert.equal(cellStyle(after, 'C9').namedStyle.name, 'Coating approved');
  assert.equal(cellStyle(after, 'C9').font.verticalAlignment, 'subscript');
  assert.equal(cellStyle(after, 'C9').alignment.textRotation, 45);
  assert.equal(cellSource(after, 'D9').kind, 'column');
  assert.deepEqual(styleBook(after).cellStyleFormats, styleBook(before).cellStyleFormats);
  assert.deepEqual(styleBook(after).tableStyles, styleBook(before).tableStyles);
  assert.deepEqual(styleBook(after).differentialFormats[0], styleBook(before).differentialFormats[0]);
  const revisedRule = model(after).conditionalFormattingRules.find(rule => rule.ranges[0] === 'C10');
  assert.notEqual(revisedRule.dxfId, 0);
  assert.equal(revisedRule.differentialStyle.font.color.rgb, 'FF194C4C');
  assert.equal(revisedRule.differentialStyle.font.underline, 'double');
  assert.equal(revisedRule.differentialStyle.font.italic, true);
  assert.equal(revisedRule.differentialStyle.font.bold, false);
  assert.equal(revisedRule.differentialStyle.fill.background.rgb, 'FFF7DC9E');
  assert.equal(model(after).conditionalFormattingRules.find(rule => rule.ranges[0] === 'B10:B12').formulas[0], 'MOD(ROW()-10,2)=0');
  assert.deepEqual(after.ast().textResources.theme.fonts, before.ast().textResources.theme.fonts);
  assert.equal(after.ast().textResources.theme.colorSchemeName, 'Coating release');
  assert.equal(after.ast().textResources.theme.colors.accent1.rgb, 'FF6E397C');
  const resultingParts = unzipSync(readFileSync(file));
  const sourceParts = unzipSync(before.serialize());
  for (const part of Object.keys(sourceParts).filter(part => !['xl/styles.xml', 'xl/worksheets/sheet1.xml', 'xl/theme/theme1.xml'].includes(part))) {
    assert.deepEqual(resultingParts[part], sourceParts[part], part);
  }
  assert.match(Buffer.from(resultingParts['xl/styles.xml']).toString('utf8'), /<x:vertAlign val="superscript"/);
  await reopenSavedOffice(name, address('D9'));
  assert.equal((await b9()).script, 'superscript');
  assert.equal((await b9()).color, 'rgb(145, 45, 56)');
  assert.ok((await b9()).lines > 1);
  assert.equal((await paint('C9')).script, 'subscript');
  assert.match((await paint('C9')).transform, /rotate\(-45deg\)/);
  assert.match((await paint('D9')).family, /Courier New/);
  assert.equal((await paint('B7')).value, '124');
  assert.equal((await paint('B2')).color, 'rgb(110, 57, 124)');
  assert.equal((await paint('B8')).background, finalTint);
  assert.equal((await paint('C10')).background, 'rgb(247, 220, 158)');
  assert.equal((await paint('B12')).background, 'rgb(220, 235, 248)');
  assert.notEqual((await paint('B11')).background, 'rgb(220, 235, 248)');
  if (savedChecklistSamples) copyFileSync(file, join(savedChecklistSamples, 'xlsx-48-ui-native-style-roundtrip.xlsx'));
  await shot('xlsx-48-native-style-reopened');
  passed('XLSX-P117', 'XLSX-P118', 'XLSX-P119', 'XLSX-P121', 'XLSX-P122', 'XLSX-P123', 'XLSX-P124', 'XLSX-P125',
    'XLSX-P126', 'XLSX-P127', 'XLSX-P128', 'XLSX-P129', 'XLSX-P131', 'XLSX-P132', 'XLSX-P133', 'XLSX-P284',
    ...Array.from({ length: 16 }, (_, index) => 'XLSX-E' + String(76 + index).padStart(3, '0')),
    'XLSX-E093', 'XLSX-E094', 'XLSX-E095', 'XLSX-E096', 'XLSX-E098', 'XLSX-E099', 'XLSX-E100');
}
