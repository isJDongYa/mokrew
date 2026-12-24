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
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const sample = 'xlsx-57-localized-selection-conversions.xlsx';
export const xlsxSelectionInputFixtures = [sample];
const grid = '.worksheet-grid:not([hidden])';
const nameBox = '.worksheet-formula-editing > input:first-child';
const formula = '.worksheet-formula-editing > .worksheet-formula-input';
const cell = ref => grid + ' td[data-cell=' + JSON.stringify(ref) + ']';
const tool = label => '.document-ribbon button[aria-label=' + JSON.stringify(label) + ']';
const menu = label => '[role=menuitem][aria-label=' + JSON.stringify(label) + ']';
const view = '.document-ribbon [data-office-tab="view"]';
const home = '.document-ribbon [data-office-tab="home"]';
const roleRow = row => '.worksheet-row-heads [data-index=' + JSON.stringify(String(row)) + ']';
const roleColumn = column => '.worksheet-column-heads [data-index=' + JSON.stringify(String(column)) + ']';

export async function checkXlsxSelectionInput({openOffice,reopenSavedOffice,saveDocument,activeDocument,evaluate,until,shot,hit,click,resize,project,
  savedChecklistSamples,host,call,pressEnter,valueOf,ui,passed,mouseClick}) {
  const wait = (selector,caption) => until(() => evaluate('Boolean('+ui(selector)+')'),caption);
  const frame = () => evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))');
  const active = ref => cell(ref)+'.worksheet-active-cell';
  const select = async (ref) => {
    await pressEnter(nameBox,ref);
    await wait(active(ref.split(':')[0]),'selection reaches '+ref);
    await frame();
  };
  const shown = (ref,text) => until(() => evaluate(ui(cell(ref))+'?.textContent.trim() === '+JSON.stringify(text)),ref+' shows '+text);
  const name = () => evaluate(ui(nameBox)+'?.value');
  const selection = () => evaluate(ui(nameBox)+'.getAttribute("aria-description")');
  const change = async (ref,value,display=value) => {
    await select(ref);
    await pressEnter(formula,value);
    await shown(ref,display);
  };
  const key = async key => {
    const codes = {ArrowLeft:37,ArrowUp:38,ArrowRight:39,ArrowDown:40,F2:113,Escape:27,Enter:13};
    await call('Input.dispatchKeyEvent',{type:'keyDown',key,code:key,windowsVirtualKeyCode:codes[key]});
    await call('Input.dispatchKeyEvent',{type:'keyUp',key,code:key,windowsVirtualKeyCode:codes[key]});
  };
  const read = async () => {
    const snapshot = await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'grid',sheet:'workbook:sheet:1',
      rowStart:1,columnStart:1,rowCount:12,columnCount:6});
    return Object.fromEntries(snapshot.content.rows.flatMap(row=>row.cells.map(cell=>[cell.ref,cell])));
  };
  const serial = (month,day) => (Date.UTC(2026,month-1,day)-Date.UTC(1904,0,1))/86400000;

  await resize(1550,960);
  await openOffice(sample,grid);
  await hit('edit the locale test workbook','.document-mode[aria-label="编辑"]');
  await wait(nameBox,'editing mode has loaded before interacting with the worksheet headers');
  await shown('B2','00125');
  await mouseClick(cell('B2'));
  await wait(active('B2'),'click selects one real worksheet cell');
  assert.equal(await name(),'B2');
  assert.deepEqual(await evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(grid + ' td[aria-selected="true"]')}),
    cell => cell.dataset.cell)`),['B2']);
  passed('XLSX-E043');

  const status = async () => host.runtime.dispatch('document.status',{id:await activeDocument()});
  const before = (await status()).revision;
  const inlineEditor = ref => '.worksheet-editing .worksheet-cell-input[data-cell=' + JSON.stringify(ref) + ']';
  await key('F2');
  await wait(inlineEditor('B2'),'F2 anchors the editor at the active cell');
  assert.equal(await evaluate(ui(inlineEditor('B2')) + '.value'),'00125');
  await evaluate(ui(inlineEditor('B2')) + '.value = "Discard this draft"');
  await key('Escape');
  await until(() => evaluate('!' + ui(inlineEditor('B2'))),'Escape closes the uncommitted cell editor');
  await shown('B2','00125');
  assert.equal((await status()).revision,before);
  passed('XLSX-E050','XLSX-E051');

  await mouseClick(cell('E10'));
  await wait(active('E10'),'select the empty cell for input');
  await key('F2');
  await wait(inlineEditor('E10'),'the empty cell is ready for in-place input');
  await evaluate(ui(inlineEditor('E10')) + `.value = "'00087"`);
  await key('Enter');
  await shown('E10','00087');
  assert.equal(await evaluate('Boolean(' + ui(inlineEditor('E10')) + ')'),false);
  assert.equal(await name(),'E11');
  assert.deepEqual([(await read()).E10.textKind,(await read()).E10.value],['text','00087']);
  await shot('xlsx-57-keyboard-entry-explicit-text');
  await mouseClick(roleRow(2));
  await until(async () => await selection() === 'A2:XFD2','row heading selects the complete logical row');
  assert.equal(await evaluate(ui(cell('F2'))+'.getAttribute("aria-selected")'),'true');
  assert.equal(await evaluate(ui(cell('F3'))+'.hasAttribute("aria-selected")'),false);
  passed('XLSX-E046');
  await mouseClick(roleColumn(2));
  await until(async () => await selection() === 'B1:B1048576','column heading selects the complete logical column');
  assert.equal(await evaluate(ui(cell('B10'))+'.getAttribute("aria-selected")'),'true');
  assert.equal(await evaluate(ui(cell('C10'))+'.hasAttribute("aria-selected")'),false);
  passed('XLSX-E047');

  await select('B3');
  await key('ArrowDown');
  await wait(active('B5'),'arrow navigation skips the authored hidden row');
  await key('ArrowRight');
  await wait(active('C5'),'right arrow advances to next visible column');
  await key('ArrowUp');
  await wait(active('C3'),'up arrow skips the hidden row in the other direction');
  await key('ArrowLeft');
  await wait(active('B3'),'left arrow returns to the original native cell');
  passed('XLSX-E049');

  await hit('activate workbook view for date input preference',view);
  await hit('select date entry locale order','.worksheet-date-entry');
  await hit('choose day, month, year',menu('日 / 月 / 年'));
  await change('D2','03/04/2026');
  await change('D5','23/07/2026');
  assert.equal(Number((await read()).D2.rawValue),serial(4,3));
  await hit('open date entry locale order','.worksheet-date-entry');
  await hit('choose month, day, year',menu('月 / 日 / 年'));
  await change('D3','03/04/2026');
  const [dayFirst,monthFirst] = [(await read()).D2,(await read()).D3];
  assert.deepEqual([Number(dayFirst.rawValue),Number(monthFirst.rawValue)],[serial(4,3),serial(3,4)]);
  assert.deepEqual([dayFirst.style.numberFormat,monthFirst.style.numberFormat],['dd/mm/yyyy','mm/dd/yyyy']);
  passed('XLSX-E054');

  await hit('activate worksheet editing commands',home);
  const conversions = async () => {
    const label = '转换与批量填写';
    const visible = selector => evaluate('Boolean('+ui(selector)+'?.getClientRects().length && !'+ui(selector)+'?.closest("[inert]"))');
    if (await visible(tool(label))) return hit('open native selection conversion commands',tool(label));
    const trigger = '.office-group-trigger[aria-label="编辑"]:not([hidden])';
    if (await visible(trigger)) await hit('expand the compact Editing group',trigger);
    else {
      await hit('show remaining workbook action groups','.office-group-overflow:not([hidden])');
      await hit('open the overflow Editing group',menu('编辑'));
    }
    await hit('open conversion commands from Editing', '.office-group-popup button[aria-label="转换与批量填写"]');
  };
  await select('B2:B5');
  await conversions();
  await shot('xlsx-57-native-conversion-menu');
  const beforeConversion = await host.runtime.dispatch('document.status',{id:await activeDocument()});
  await hit('inspect the type conversion',menu('文本转换成数值'));
  await wait(menu('确认转换'),'typed changes and excluded text are shown');
  const proposal = await evaluate(ui(menu('确认转换'))+'.parentElement.textContent');
  assert.match(proposal,/转换会更改数据类型.*B2 → 125.*B3 → 3456\.75.*无法转换 B5/u);
  await shot('L017-preview');
  await hit('leave the numeric text intact',menu('取消'));
  await shown('B2','00125');
  assert.equal((await host.runtime.dispatch('document.status',{id:await activeDocument()})).revision,beforeConversion.revision);
  await conversions();
  await hit('convert numeric text only',menu('文本转换成数值'));
  await hit('review and confirm type changes',menu('确认转换'));
  await shown('B2','125');
  await shown('B3','3456.75');
  const converted = await read();
  assert.deepEqual(['B2','B3','B4'].map(ref=>[converted[ref].textKind,Number(converted[ref].rawValue)]),
    [['number',125],['number',3456.75],['number',420]]);
  assert.equal(converted.B5.value,'Review needed');
  passed('XLSX-E055','XLSX-L-017');

  await select('C8:D9');
  await conversions();
  await hit('insert uniform text in selected cells',menu('批量插入文字'));
  const entry = '.form-popover textarea';
  await wait(entry,'insert text form is open');
  await valueOf(entry,'Checked for operations');
  await hit('apply the native batch insert','.form-popover button[type=submit]');
  await shown('C8','Checked for operations');
  await shown('D9','Checked for operations');
  const inserted = await read();
  for (const ref of ['C8','D8','C9','D9']) assert.equal(inserted[ref].value,'Checked for operations');
  assert.equal(inserted.B9.value,'Ready');
  passed('XLSX-E056');

  await select('D2:D3');
  await conversions();
  await hit('convert displayed dates without losing formatting text',menu('数字和日期转换成文本'));
  await hit('review and confirm type changes',menu('确认转换'));
  await until(async () => (await read()).D2.textKind === 'text','date range has native text content');
  await select('C2:C3');
  await conversions();
  await hit('convert displayed numeric cells to text',menu('数字和日期转换成文本'));
  await hit('review and confirm type changes',menu('确认转换'));
  await until(async () => (await read()).C2.textKind === 'text','numeric range has native text content');
  const flattened = await read();
  assert.deepEqual(['D2','D3','C2','C3'].map(ref=>[flattened[ref].textKind,flattened[ref].value]),
    [['text','03/04/2026'],['text','03/04/2026'],['text','126.25'],['text','3455']]);
  passed('XLSX-E057');

  await shot('xlsx-57-localized-native-input-editing');
  await saveDocument();
  const path = join(project,sample);
  const archive = unzipSync(readFileSync(path));
  const workbook = Buffer.from(archive['xl/workbook.xml']).toString();
  const worksheet = Buffer.from(archive['xl/worksheets/sheet1.xml']).toString();
  assert.match(workbook,/\bdate1904="1"/u);
  assert.match(worksheet,/<(?:\w+:)?row[^>]+\br="4"[^>]+hidden="1"/u);
  assert.match(worksheet,/Checked for operations/u);
  await reopenSavedOffice(sample,grid);
  await shown('D5','23/07/2026');
  await shown('D2','03/04/2026');
  await shown('C8','Checked for operations');
  const reopened = await read();
  assert.equal(reopened.D2.textKind,'text');
  assert.equal(reopened.C2.textKind,'text');
  assert.equal(reopened.D5.textKind,'number');
  assert.equal(Number(reopened.D5.rawValue),serial(7,23));
  assert.equal(reopened.B4.textKind,'number');
  await shown('E10','00087');
  assert.deepEqual([reopened.E10.textKind,reopened.E10.value],['text','00087']);
  passed('XLSX-E052','XLSX-E053');
  if (savedChecklistSamples) copyFileSync(path,join(savedChecklistSamples,'xlsx57-native-selection-input-reopened.xlsx'));
  await shot('xlsx-57-localized-native-input-reopened');
}
