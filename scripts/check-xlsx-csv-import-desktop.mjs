import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const filename = 'xlsx-77-harbor-tabular-intake.xlsx';
const source = 'xlsx-77-harbor-readings-gb18030.csv';
const packageDialog = '.workbook-package-dialog[open]';
const dialog = 'dialog.worksheet-csv-import[open]';
const picker = '.path-picker[open]';
const grid = '.worksheet-grid';
export const xlsxCsvImportFixtures = [filename,source];

export async function checkXlsxCsvImport(context) {
  const { openOffice,reopenSavedOffice,saveDocument,evaluate,until,shot,hit,valueOf,
    toggleMax,project,savedChecklistSamples,ui,passed,gridValue } = context;
  const path = join(project,filename);
  const original = unzipSync(readFileSync(path));
  const edit = () => hit('show spreadsheet editing tools','.document-mode[aria-label="编辑"]');
  const display = (selector,value) => until(()=>evaluate(ui(selector)+'?.textContent.includes('+JSON.stringify(value)+')'),'show '+value);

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

  async function chooseFile() {
    const tabs = '.document-ribbon:not([hidden])';
    await hit('open data tab',tabs+' [role=tab][aria-label="数据"]');
    await hit('open authorized tabular file picker',tabs+' button[aria-label="导入文本或 CSV"]');
    const address = picker+' .path-picker-toolbar input';
    await until(()=>evaluate('Boolean('+ui(address)+')'),'open tabular file picker');
    await evaluate(`(() => { const address = ${ui(address)}; address.value = ${JSON.stringify(project)}; address.form.requestSubmit() })()`);
    await hit('select the GB18030 fixture',picker+' .path-picker-row[data-path='+JSON.stringify(join(project,source))+']');
    await hit('accept the selected CSV',picker+' .path-picker-accept');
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
    await until(()=>evaluate('!'+ui(dialog)),'finish the native import');
  }

  await openOffice(filename,grid);
  await gridValue('Intake Ledger','A1','HARBOR TABULAR INTAKE');
  await edit();
  await inspectCache();
  await shot('checklist-xlsx-77-saved-and-pending-external-sources');
  await hit('close external data inspection',packageDialog+' button[aria-label="关闭"]');
  await setup();
  await valueOf(dialog+' input[aria-label="起始单元格"]','H3');
  await shot('checklist-xlsx-77-typed-gb18030-semicolon-preview');
  await apply();
  await gridValue('Intake Ledger','H4','0014');
  await gridValue('Intake Ledger','I4','27.5');
  await gridValue('Intake Ledger','J6','=1+1');

  await setup();
  await set('导入位置','sheet');
  await valueOf(dialog+' input[aria-label="新工作表名"]','接收记录');
  await apply();
  await gridValue('接收记录','A1','站号');
  await gridValue('接收记录','A2','0014');
  await gridValue('接收记录','B2','27.5');
  await gridValue('接收记录','C4','=1+1');
  await gridValue('接收记录','D3','FALSE');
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
  await gridValue('Intake Ledger','H4','0014');
  await gridValue('Intake Ledger','I4','27.5');
  await gridValue('Intake Ledger','J6','=1+1');
  await gridValue('接收记录','A2','0014');
  await gridValue('接收记录','B2','27.5');
  await gridValue('接收记录','C4','=1+1');
  await gridValue('接收记录','D3','FALSE');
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
}
