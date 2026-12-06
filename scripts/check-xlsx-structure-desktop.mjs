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
const formula = '.worksheet-formula > input:last-child';
const cell = '[data-cell="B3"].worksheet-active-cell';
const fileMenu = '.document-ribbon button[aria-label="文件"]';
const customViews = 'select.worksheet-custom-views';
const tab = name => '.worksheet-tab[aria-label="' + name + '"]';

export async function checkXlsxStructure({ openOffice,reopenSavedOffice,saveDocument,activeDocument,evaluate,until,shot,
  passed,hit,mouseClick,pressEnter,valueOf,toggleMax,resize,project,savedChecklistSamples,host,ui }) {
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
    await pressEnter('.worksheet-formula-editing > input:first-child','B3');
    await until(() => evaluate('Boolean(' + ui('[data-cell="B3"].worksheet-active-cell') + ')'),'editable capacity cell B3');
    await pressEnter(formula,String(value));
    await textVisible(cell,String(value));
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
