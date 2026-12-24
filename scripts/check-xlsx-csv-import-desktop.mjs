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
import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const filename = 'xlsx-77-harbor-tabular-intake.xlsx';
const source = 'xlsx-77-harbor-readings-gb18030.csv';
const dateSource = 'xlsx-visual-116-dated-observations.csv';
const packageDialog = '.workbook-package-dialog[open]';
const dialog = 'dialog.worksheet-csv-import[open]';
const picker = '.path-picker[open]';
const grid = '.worksheet-grid';
export const xlsxCsvImportFixtures = [filename,source];

export async function checkXlsxCsvImport(context) {
  const { openOffice,reopenSavedOffice,saveDocument,evaluate,until,shot,hit,valueOf,
    toggleMax,project,savedChecklistSamples,ui,passed,gridValue,pressEnter,resize,activeDocument,host } = context;
  const path = join(project,filename);
  const originalBytes = readFileSync(path);
  const original = unzipSync(originalBytes);
  writeFileSync(join(project,dateSource),[
    'Station,Sample date,Level,Retest date,Label',
    '0014,2024-2-29,27.50,2024/3/1,2025-2-29',
    '0022,2025/1/9,3.25,,Pending',
  ].join('\n'));
  const edit = () => hit('show spreadsheet editing tools','.document-mode[aria-label="编辑"]');
  const revision = async()=> (await host.runtime.dispatch('document.status',{id:await activeDocument()})).revision;
  const history = label=>hit(label,'button[aria-label='+JSON.stringify(label)+']:not(:disabled)');
  const dataAt = async()=> (await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'grid',sheet:'workbook:sheet:1',
    rowStart:3,rowCount:4,columnStart:8,columnCount:4})).content.rows;
  const display = (selector,value) => until(()=>evaluate(ui(selector)+'?.textContent.includes('+JSON.stringify(value)+')'),'show '+value);
  const sheetId = async name => {
    const view = await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'});
    return view.content.workbook.sheets.find(sheet=>sheet.name===name)?.id;
  };
  async function dateRegion(sheet,rowStart,columnStart) {
    const view = await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'grid',sheet,rowStart,
      rowCount:3,columnStart,columnCount:6});
    return Object.fromEntries(view.content.rows.flatMap(row=>row.cells).map(cell=>[cell.ref,cell]));
  }
  function checkDate(c,value,shown) {
    assert.equal(c.textKind,'number');
    assert.equal(c.temporal.kind,'calendar');
    assert.equal(Number(c.rawValue),value);
    assert.equal(c.value,shown);
    assert.equal(c.style.numberFormat,'yyyy/mm/dd');
  }
  async function observeDate(sheet,ref,shown) {
    await hit('select the worksheet containing the imported date','.worksheet-tab[aria-label='+JSON.stringify(sheet)+']');
    await pressEnter('.worksheet-formula > input:first-child',ref);
    const cell = ui(grid+' td[data-cell='+JSON.stringify(ref)+']');
    try {
      await until(()=>evaluate(`Boolean(${cell}?.dataset.temporalKind==='calendar'
        && (${cell}.textContent.trim()===${JSON.stringify(shown)} || ${cell}.dataset.cellDisplay==='width-overflow'))`),
      'the real grid receives the imported date '+sheet+'!'+ref);
    } catch (error) {
      const visual = await evaluate(`({address:${ui('.worksheet-formula > input:first-child')}?.value,
        shown:${cell}?.textContent,temporal:${cell}?.dataset.temporalKind,display:${cell}?.dataset.cellDisplay})`);
      throw new Error(error.message+' · '+JSON.stringify(visual),{cause:error});
    }
  }

  async function inspectCache() {
    await hit('open workbook File actions','.document-ribbon:not([hidden]) .office-file-menu');
    await hit('open workbook package inspection','[role=menuitem][aria-label="检查工作簿封装"]');
    await hit('open data sources and analysis',packageDialog+' [data-workbook-package-section="data-sources"]');
    const report = packageDialog + ' .workbook-package-records';
    const saved = report+' [data-workbook-data-source="external-book"][data-cache-state="saved"]';
    const pending = report+' [data-workbook-data-source="external-book"][data-cache-state="unavailable"]';
    for (const term of ['North Station Readings.xlsx','已保存缓存','file:///fixture/absent/North%20Station%20Readings.xlsx'])
      await display(saved,term);
    for (const term of ['Forecast Feed.xlsx','依赖待载入，缓存缺失','file:///fixture/absent/Forecast%20Feed.xlsx'])
      await display(pending,term);
    await display(report+' [data-workbook-data-source="external-cell"]','27.625');
  }

  async function chooseFile(sample=source) {
    const tabs = '.document-ribbon:not([hidden])';
    await hit('open data tab',tabs+' [role=tab][aria-label="数据"]');
    await hit('open authorized tabular file picker',tabs+' button[aria-label="导入文本或 CSV"]');
    const address = picker+' .path-picker-toolbar input';
    await until(()=>evaluate('Boolean('+ui(address)+')'),'open tabular file picker');
    await evaluate(`(() => { const address = ${ui(address)}; address.value = ${JSON.stringify(project)}; address.form.requestSubmit() })()`);
    await until(()=>evaluate('Boolean('+ui(picker+' .path-picker-list[aria-busy="false"]')+') && '
      +ui(address)+'.title === '+JSON.stringify(project)),'the fixture folder finishes loading');
    await hit('select the import fixture',picker+' .path-picker-row[data-path='+JSON.stringify(join(project,sample))+']');
    await hit('accept the selected CSV',picker+' .path-picker-accept:not(:disabled)');
    await until(()=>evaluate('Boolean('+ui(dialog)+') && !'+ui(picker)),'open the tabular import preview');
  }

  async function set(label,value) {
    const selector = dialog+' select[aria-label='+JSON.stringify(label)+']';
    await until(()=>evaluate('Boolean('+ui(selector)+')'),'show '+label+' control');
    await evaluate(`(() => { const option = ${ui(selector)}; option.value = ${JSON.stringify(value)}; option.dispatchEvent(new Event('change',{bubbles:true})); })()`);
  }

  async function setup() {
    await chooseFile();
    await display(dialog+' [role=status]','无法读取');
    await set('引号规则',"'");
    await set('分隔符',';');
    await set('编码','gb18030');
    await display(dialog+' [role=status]','4 行 × 4 列');
    await display(dialog+' thead','站号');
    await set('A 列数据类型','number');
    await set('A 列数据类型','text');
    await set('B 列数据类型','number');
    await set('C 列数据类型','text');
    await set('D 列数据类型','boolean');
    for (const label of ["北岸;复核 '通过'",'0014','27.5','两行\n记录','false','=1+1'])
      await display(dialog+' tbody',label);
  }

  async function apply() {
    await hit('import rows into the workbook',dialog+' button[aria-label="导入"]:not(:disabled)');
    try { await until(()=>evaluate('!'+ui(dialog)),'finish the native import') }
    catch (error) { throw new Error(error.message+' · '+await evaluate(ui(dialog+' [role=status]')+'?.textContent'),{cause:error}) }
  }
  async function intakeCell(ref,value) {
    await hit('select the original import worksheet','.worksheet-tab[aria-label="Intake Ledger"]');
    await pressEnter('.worksheet-formula > input:first-child',ref);
    try { await gridValue('Intake Ledger',ref,value) }
    catch (error) {
      const match = /^([A-Z]+)(\d+)$/u.exec(ref);
      const column = [...match[1]].reduce((index,letter)=>index*26+letter.charCodeAt(0)-64,0);
      const result = await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'grid',sheet:'workbook:sheet:1',
        rowStart:Number(match[2]),rowCount:1,columnStart:column,columnCount:1});
      throw new Error(error.message+' · '+JSON.stringify(result.content.rows),{cause:error});
    }
  }

  await resize(1550,940);
  await openOffice(filename,grid);
  await gridValue('Intake Ledger','A1','HARBOR TABULAR INTAKE');
  await edit();
  await inspectCache();
  await shot('checklist-xlsx-77-saved-and-pending-external-sources');
  await hit('close external data inspection',packageDialog+' button[aria-label="关闭"]');
  await setup();
  await valueOf(dialog+' input[aria-label="起始单元格"]','H3');
  await display(dialog+' .worksheet-csv-extent','写入范围 H3:K6');
  const cancelRevision = await revision();
  await hit('cancel the prepared import',dialog+' button[aria-label="关闭"]');
  assert.equal(await revision(),cancelRevision);
  assert.deepEqual(readFileSync(path),originalBytes);
  await setup();
  await valueOf(dialog+' input[aria-label="起始单元格"]','H3');
  await display(dialog+' .worksheet-csv-extent','写入范围 H3:K6');
  const unchanged = await dataAt();
  await shot('checklist-xlsx-77-typed-gb18030-semicolon-preview');
  await apply();
  await intakeCell('H4','0014');
  await intakeCell('I4','27.5');
  await intakeCell('J6','=1+1');
  const imported = await dataAt();
  await history('撤销');
  await until(async()=>JSON.stringify(await dataAt())===JSON.stringify(unchanged),'undo restores the entire original range');
  await history('重做');
  await until(async()=>JSON.stringify(await dataAt())===JSON.stringify(imported),'redo restores the full typed matrix');

  await setup();
  await set('导入位置','sheet');
  await valueOf(dialog+' input[aria-label="新工作表名"]','接收记录');
  await display(dialog+' .worksheet-csv-extent','写入范围 接收记录!A1:D4');
  await apply();
  await gridValue('接收记录','A1','站号');
  await gridValue('接收记录','A2','0014');
  await gridValue('接收记录','B2','27.5');
  await gridValue('接收记录','C4','=1+1');
  await gridValue('接收记录','D3','FALSE');
  await history('撤销');
  await until(()=>evaluate('!'+ui('.worksheet-tab[aria-label="接收记录"]')),'undo removes the imported worksheet');
  await history('重做');
  await gridValue('接收记录','A2','0014');
  await gridValue('接收记录','D3','FALSE');

  const intake = await sheetId('Intake Ledger');
  await hit('return to the original worksheet','.worksheet-tab[aria-label="Intake Ledger"]');
  await chooseFile(dateSource);
  const typedRevision = await revision();
  await set('E 列数据类型','date');
  await display(dialog+' [role=status]','E2');
  assert.equal(await evaluate(ui(dialog+' button[aria-label="导入"]')+'.disabled'),true);
  assert.equal(await revision(),typedRevision);
  await set('E 列数据类型','text');
  await set('B 列数据类型','date');
  await set('D 列数据类型','date');
  await valueOf(dialog+' input[aria-label="起始单元格"]','M3');
  await display(dialog+' .worksheet-csv-extent','写入范围 M3:Q5');
  for (const example of ['0014','2024/02/29','27.5','2024/03/01','2025/01/09','2025-2-29']) await display(dialog+' tbody',example);
  await shot('xlsx-visual-116-date-and-leading-zero-preview');
  const originalDates = await dateRegion(intake,3,13);
  await apply();
  await observeDate('Intake Ledger','N4','2024/02/29');
  await observeDate('Intake Ledger','P4','2024/03/01');
  const importedDates = await dateRegion(intake,3,13);
  checkDate(importedDates.N4,45351,'2024/02/29');
  checkDate(importedDates.P4,45352,'2024/03/01');
  checkDate(importedDates.N5,45666,'2025/01/09');
  assert.equal(importedDates.M4.value,'0014');
  assert.equal(importedDates.M4.textKind,'text');
  assert.equal(importedDates.O4.textKind,'number');
  assert.equal(importedDates.Q4.value,'2025-2-29');
  assert.equal(importedDates.N3.value,'Sample date');
  assert.deepEqual(importedDates.R4,originalDates.R4);
  await history('撤销');
  await until(async()=>JSON.stringify(await dateRegion(intake,3,13))===JSON.stringify(originalDates),'undo restores both formatted columns and the complete original area');
  await history('重做');
  await until(async()=>JSON.stringify(await dateRegion(intake,3,13))===JSON.stringify(importedDates),'redo restores the typed ranges with their date formats');

  await chooseFile(dateSource);
  await set('B 列数据类型','date');
  await set('D 列数据类型','date');
  await set('导入位置','sheet');
  await valueOf(dialog+' input[aria-label="新工作表名"]','日期记录');
  await display(dialog+' .worksheet-csv-extent','写入范围 日期记录!A1:E3');
  await apply();
  await observeDate('日期记录','B2','2024/02/29');
  await observeDate('日期记录','D2','2024/03/01');
  await history('撤销');
  await until(()=>evaluate('!'+ui('.worksheet-tab[aria-label="日期记录"]')),'undo removes the whole dated worksheet');
  await history('重做');
  await observeDate('日期记录','B2','2024/02/29');
  const datedSheet = await sheetId('日期记录');
  assert.ok(datedSheet);
  checkDate((await dateRegion(datedSheet,1,1)).D2,45352,'2024/03/01');
  await saveDocument();

  const saved = unzipSync(readFileSync(path));
  for (const part of Object.keys(original).filter(part=>part.includes('/externalLinks/')))
    assert.deepEqual(saved[part],original[part],part);
  const created = Object.keys(saved).find(part=>!Object.hasOwn(original,part) && /\/worksheets\/.+\.xml$/u.test(part));
  assert.ok(created);
  const xml = new TextDecoder().decode(saved[created]);
  assert.match(xml,/<c r="A2" t="inlineStr"><is><t>0014<\/t><\/is><\/c>/u);
  assert.match(xml,/<c r="D3" t="b"><v>0<\/v><\/c>/u);
  assert.doesNotMatch(xml,/<f[ >]/u);

  await reopenSavedOffice(filename,grid);
  await intakeCell('H4','0014');
  await intakeCell('I4','27.5');
  await intakeCell('J6','=1+1');
  await gridValue('接收记录','A2','0014');
  await gridValue('接收记录','B2','27.5');
  await gridValue('接收记录','C4','=1+1');
  await gridValue('接收记录','D3','FALSE');
  await observeDate('Intake Ledger','N4','2024/02/29');
  const reopenedDates = await dateRegion(intake,3,13);
  checkDate(reopenedDates.N4,45351,'2024/02/29');
  checkDate(reopenedDates.P4,45352,'2024/03/01');
  assert.deepEqual(reopenedDates.R4,originalDates.R4);
  await observeDate('日期记录','B2','2024/02/29');
  const reopenedSheet = await dateRegion(datedSheet,1,1);
  checkDate(reopenedSheet.D2,45352,'2024/03/01');
  assert.equal(reopenedSheet.A2.value,'0014');
  assert.equal(reopenedSheet.C2.textKind,'number');
  assert.equal(reopenedSheet.B1.value,'Sample date');
  await shot('checklist-xlsx-77-imported-sheet-reopened');
  await edit();
  await inspectCache();
  await hit('close saved workbook inspection',packageDialog+' button[aria-label="关闭"]');
  await toggleMax(false);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(path,join(savedChecklistSamples,'xlsx-77-desktop-csv-intake-reopened.xlsx'));
  }
  passed('XLSX-R055','XLSX-R056','XLSX-E219','XLSX-E220','XLSX-E221','XLSX-E222');
  console.log('XLSX-116: GB18030 quoting and data types, date preview and invalid date recovery, single-step range/sheet imports and reopened serials verified.');
}
