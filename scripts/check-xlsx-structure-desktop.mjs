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
import { strFromU8, unzipSync } from 'fflate';

const source = 'xlsx-44-retention-workbook-structure.xlsx';
const legacy = 'xlsx-44-legacy-macrosheet-identities.xlsm';
export const xlsxStructureFixtures = [source,legacy];

const grid = '.worksheet-grid:not([hidden])';
const plot = '.worksheet-special[data-sheet-kind="chartSheet"] .office-chart';
const mode = 'button.document-mode[aria-label="编辑"]';
const formula = '.worksheet-formula-input';
const cell = '[data-cell="B3"].worksheet-active-cell';
const fileMenu = '.document-ribbon button[aria-label="文件"]';
const customViews = 'select.worksheet-custom-views';
const tab = name => '.worksheet-tab[aria-label="' + name + '"]';

export async function checkXlsxStructure({ openOffice,reopenSavedOffice,saveDocument,activeDocument,evaluate,until,shot,
  passed,hit,mouseClick,mousePoint,call,pressEnter,valueOf,toggleMax,resize,project,savedChecklistSamples,host,ui }) {
  const original = name => unzipSync(readFileSync(join(project,name)));
  const current = async () => (await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'})).content.workbook;
  const textVisible = (selector,value) => until(() => evaluate(`${ui(selector)}?.textContent.includes(${JSON.stringify(value)})`),value + ' is shown');
  const bookProperties = contents => until(() => evaluate(`(() => {
    const pane = ${ui('.office-properties:not([hidden])')};
    return ${JSON.stringify(contents)}.every(value=>pane?.innerText.includes(value));
  })()`), 'workbook properties are displayed');
  const chartValues = async () => (await current()).sheets[1].drawings[0].chart.plots[0].series[0].values.map(Number);
  const chartSeries = () => evaluate(`(() => {
    const canvas = ${ui(plot)};
    if (canvas?.getAttribute('aria-label') !== 'Reservoir capacity by valve' || !canvas.clientWidth) return;
    const { width, height } = canvas;
    const { data } = canvas.getContext('2d').getImageData(0, 0, width, height);
    let pixels = 0;
    for (let index = 0; index < data.length; index += 4) {
      if (data[index] === 66 && data[index + 1] === 121 && data[index + 2] === 181 && data[index + 3] === 255) pixels++;
    }
    return pixels > 0 ? { width, height, pixels } : undefined;
  })()`);
  const chartPainted = () => until(chartSeries, 'the standalone chart canvas paints the native capacity series');
  async function openProps() {
    await hit('open workbook File menu',fileMenu);
    await hit('view workbook properties','[role=menuitem][aria-label="文档属性"]');
  }
  async function editCell(value) {
    await hit('edit workbook',mode);
    await until(()=>evaluate('Boolean('+ui('.worksheet-formula-editing')+')'),'the workbook is in native edit mode');
    await hit('select the readings tab',tab('Retention readings'));
    const id = await activeDocument();
    const revision = (await host.runtime.dispatch('document.status',{id})).revision;
    await until(()=>evaluate(ui(grid)+'?.dataset.documentRevision === '+JSON.stringify(String(revision))),
      'the normal grid is from the current workbook revision');
    await pressEnter('.worksheet-formula-editing > input:first-child','B3');
    await until(() => evaluate('Boolean(' + ui('[data-cell="B3"].worksheet-active-cell') + ')'),'editable capacity cell B3');
    await pressEnter(formula,String(value));
    try {
      await until(async()=> (await host.runtime.dispatch('document.status',{id})).revision>revision,'the native capacity edit is recorded');
      await until(()=>evaluate(`Boolean(${ui(grid)}) && ${ui(grid)}.dataset.documentRevision !== ${JSON.stringify(String(revision))}`),
        'the renderer paints the edited capacity revision');
      await pressEnter('.worksheet-formula-editing > input:first-child','B3');
      await textVisible(cell,String(value));
    }
    catch (error) {
      const result = await host.runtime.dispatch('document.preview',{id,view:'grid',sheet:'workbook:sheet:1',rowStart:3,rowCount:1,columnStart:2,columnCount:1});
      const editor = await evaluate(`({
        formula:${ui(formula)}?.value, mode:${ui(grid)}?.dataset.entryMode,
        notice:${ui('#notice')}?.textContent, focus:document.activeElement?.outerHTML.slice(0,200),
        active:[...document.querySelectorAll('.worksheet-active-cell')].map(node=>[node.dataset.cell,node.textContent]),
      })`);
      await shot('xlsx-44-native-capacity-edit-diagnostic');
      throw new Error(error.message+' · '+JSON.stringify({native:result.content.rows?.[0]?.cells?.[0],editor}),{cause:error});
    }
  }
  await resize(1512,954);
  const start = original(source);
  await openOffice(source,grid);
  const initial = await current();
  assert.deepEqual(initial.sheets.map(sheet=>sheet.kind),['worksheet','chartSheet','dialogSheet','worksheet','worksheet']);
  assert.deepEqual(initial.sheets.slice(-2).map(sheet=>sheet.state),['hidden','veryHidden']);
  assert.equal(await evaluate(`${ui(tab('Retention readings'))}.style.getPropertyValue('--sheet-tab-color')`),'#126A75');
  assert.ok(await evaluate(`${ui(tab('Capacity chart'))}.style.getPropertyValue('--sheet-tab-color').startsWith('#')`));
  assert.deepEqual(initial.sheets[0].paneOrigins.map(({row,column})=>[row,column]), [[2,2],[2,6],[8,2],[8,6]]);
  assert.equal(await evaluate('document.querySelectorAll(".worksheet-pane").length'),4);
  await hit('open standalone native chart sheet',tab('Capacity chart'));
  const originalBars = await chartPainted();
  assert.ok(await evaluate(`${ui('.worksheet-grid')}.hidden && ${ui('.worksheet-formula')}.hidden`));
  assert.deepEqual(await chartValues(),[76,42,91]);
  await shot('xlsx-44-native-capacity-chartsheet');
  await hit('open legacy dialog sheet',tab('Inspection dialog'));
  await textVisible('.worksheet-special[data-sheet-kind="dialogSheet"]','旧式对话表');
  await hit('back to workbook readings',tab('Retention readings'));
  const viewId = initial.customWorkbookViews.find(view=>view.name==='Tidal inspection').guid.toUpperCase();
  await valueOf(customViews,viewId);
  await until(() => evaluate(`Boolean(${ui(grid + '[data-gridlines="false"][data-headings="false"]')}) && document.querySelectorAll('.worksheet-pane').length===1`),
    'native custom workbook view shows its linked custom sheet view');
  assert.equal(initial.sheets[0].customViews[0].topLeftCell,'D6');
  await shot('xlsx-44-native-custom-sheet-view');
  await valueOf(customViews,'');
  await editCell(81);
  await openProps();
  await bookProperties(['Reservoir Retention Register','Bay Survey Team','Tidal reading workflow','Fixture workbook lab','Bay Engineering',
    'InspectionBatch','44','WitnessSigned','true','GaugeCalibrationReceipt','xl/customProperty/readings.bin','B2 · F2 · B8 · F8']);
  await shot('xlsx-44-workbook-and-sheet-properties');
  await saveDocument();
  const saved = original(source);
  for (const part of ['xl/customProperty/readings.bin','xl/chartsheets/sheet1.xml','xl/dialogsheets/sheet1.xml',
    'docProps/core.xml','docProps/app.xml','docProps/custom.xml']) assert.deepEqual(saved[part],start[part],part);
  assert.match(strFromU8(saved['xl/worksheets/sheet1.xml']),/<x:customSheetView\b[^>]*topLeftCell="D6"/u);
  await reopenSavedOffice(source,grid);
  const reopened = await current();
  assert.deepEqual(reopened.customWorkbookViews,initial.customWorkbookViews);
  assert.deepEqual(reopened.sheets[0].customProperties,initial.sheets[0].customProperties);
  assert.deepEqual(reopened.sheets[0].paneOrigins,initial.sheets[0].paneOrigins);
  await hit('reopen saved native chart sheet',tab('Capacity chart'));
  const revisedBars = await chartPainted();
  assert.deepEqual(await chartValues(),[81,42,91]);
  assert.deepEqual([revisedBars.width, revisedBars.height], [originalBars.width, originalBars.height]);
  assert.ok(revisedBars.pixels > originalBars.pixels,
    'the first source value increases the area of its genuinely painted chart series');
  await shot('xlsx-44-reopened-capacity-chartsheet');
  passed('XLSX-R415', 'XLSX-C019');
  if (savedChecklistSamples) copyFileSync(join(project,source),join(savedChecklistSamples,'xlsx44-structure-reopened.xlsx'));
  passed('XLSX-P065','XLSX-P071','XLSX-P072','XLSX-P073','XLSX-P074','XLSX-P076','XLSX-P077','XLSX-P079','XLSX-R002');

  const tabMenu = label=>'[role=menuitem][aria-label='+JSON.stringify(label)+']';
  const context = async label=>{
    const target = await until(()=>mousePoint(tab(label)),'the native tab menu target is visible for '+label);
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...target,button:'right',buttons:2,clickCount:1});
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',...target,button:'right',clickCount:1});
    await until(()=>evaluate('Boolean('+ui(tabMenu('隐藏工作表'))+')'),'the worksheet tab shows its own context actions');
  };
  const tabState = (label,state)=>until(async()=> (await current()).sheets.find(item=>item.name===label)?.state===state,
    label+' has native visibility '+state);
  const activeLabel = () => evaluate(ui('.worksheet-tab[aria-selected="true"]')+'?.getAttribute("aria-label")');
  const hide = async label=>{
    await context(label);
    await hit('hide '+label,tabMenu('隐藏工作表')+':not(:disabled)');
    await tabState(label,'hidden');
    await until(()=>evaluate('!'+ui(tab(label))),label+' is removed from the visible tab strip');
  };
  const history = label=>hit(label,'.office-quick-actions button[aria-label='+JSON.stringify(label)+']:not(:disabled)');
  await hit('return to the original authored-color worksheet',tab('Retention readings'));
  if (!await evaluate('Boolean('+ui('.worksheet-formula-editing')+')')) await hit('edit the tab metadata',mode);
  await until(()=>evaluate('Boolean('+ui('.worksheet-formula-editing')+')'),'context actions are mounted in the editor');
  await context('Retention readings');
  assert.ok(await evaluate('Boolean('+ui(tabMenu('重命名'))+' && '+ui(tabMenu('向右移动工作表'))+' && '+ui(tabMenu('复制工作表'))+')'));
  await hit('hide the active sheet',tabMenu('隐藏工作表')+':not(:disabled)');
  await tabState('Retention readings','hidden');
  await until(async()=>['Capacity chart','Inspection dialog'].includes(await activeLabel()),'hiding the current sheet activates a legal visible tab');
  await history('撤销');
  await until(()=>evaluate('Boolean('+ui(tab('Retention readings'))+')'),'undo restores the original worksheet tab');
  await hit('make the restored tab active',tab('Retention readings'));
  const decoration = await evaluate(`(() => {
    const selected=${ui(tab('Retention readings'))}, style=getComputedStyle(selected);
    return {active:selected.getAttribute('aria-selected'),color:style.getPropertyValue('--sheet-tab-color'),shadow:style.boxShadow};
  })()`);
  assert.equal(decoration.active,'true');
  assert.equal(decoration.color.trim(),'#126A75');
  assert.equal((decoration.shadow.match(/inset/gu) ?? []).length,2);
  await hide('Inspection dialog');
  await hide('Capacity chart');
  await context('Retention readings');
  assert.ok(await evaluate(ui(tabMenu('隐藏工作表'))+'.disabled && '+ui('.menu-label')+'?.textContent.includes("至少保留一张")'));
  await shot('xlsx-visual-082-last-visible-workbook-tab');
  for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  await history('撤销');
  await until(()=>evaluate('Boolean('+ui(tab('Capacity chart'))+')'),'undo restores the chart sheet alone');
  await history('重做');
  await tabState('Capacity chart','hidden');
  await history('撤销');
  await until(()=>evaluate('Boolean('+ui(tab('Capacity chart'))+')'),'the chart sheet is kept visible when saving');
  await saveDocument();
  await reopenSavedOffice(source,grid);
  await tabState('Inspection dialog','hidden');
  assert.equal(await evaluate(ui(tab('Retention readings'))+'.style.getPropertyValue("--sheet-tab-color")'),'#126A75');
  assert.ok(await chartValues().then(values=>values[0]===81));
  if (savedChecklistSamples) copyFileSync(join(project,source),join(savedChecklistSamples,'xlsx-visual-082-tab-state-reopened.xlsx'));
  console.log('XLSX-082: native tab actions, authored color, independent active decoration, hiding, last-visible prevention and saved state checked.');

  await toggleMax(false);
  const macrosBefore = original(legacy);
  await openOffice(legacy,grid);
  assert.equal((await current()).identity,'xlsm');
  await hit('open local legacy macro sheet',tab('Historical records'));
  await textVisible('.worksheet-special[data-sheet-kind="macroSheet"]','宏处于停用状态');
  await hit('open international legacy macro sheet',tab('International records'));
  await textVisible('.worksheet-special[data-sheet-kind="macroSheet"]','旧式宏表');
  const macroSheets = (await current()).sheets.slice(-2);
  assert.deepEqual(macroSheets.map(sheet=>[sheet.kind,sheet.macroLocale,sheet.capabilities.execution]),[
    ['macroSheet','local','blocked'],['macroSheet','international','blocked'],
  ]);
  await shot('xlsx-44-inert-international-macro-sheet');
  await editCell(84);
  await saveDocument();
  const macrosAfter = original(legacy);
  for (const part of macroSheets.map(sheet=>sheet.partPath)) assert.deepEqual(macrosAfter[part],macrosBefore[part],part);
  assert.match(strFromU8(macrosAfter['[Content_Types].xml']),/sheet\.macroEnabled\.main\+xml/u);
  await reopenSavedOffice(legacy,grid);
  assert.equal((await current()).identity,'xlsm');
  if (savedChecklistSamples) copyFileSync(join(project,legacy),join(savedChecklistSamples,'xlsx44-macro-sheets-reopened.xlsm'));
  passed('XLSX-P066');
  await toggleMax(false);
  await resize(1280,900);
}
