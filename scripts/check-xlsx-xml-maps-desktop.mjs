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
import { copyFileSync,existsSync,mkdirSync,readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const filename = 'xlsx-81-harbor-xml-maps.xlsx';
const input = 'xlsx-81-harbor-xml-import.xml';
const dialog = '.worksheet-xml-maps[open]';
const picker = '.path-picker[open]';
const grid = '.worksheet-grid';
const map = dialog+' select[aria-label="映射源"]';
const search = dialog+' input[aria-label="筛选字段"]';
const binding = name => dialog+' [data-xml-binding='+JSON.stringify(name)+']';
export const xlsxXmlMapFixtures = [filename,input];

export async function checkXlsxXmlMaps(context) {
  const { openOffice,reopenSavedOffice,saveDocument,evaluate,until,shot,hit,valueOf,
    toggleMax,project,savedChecklistSamples,ui,passed,gridValue,call } = context;
  const path = join(project,filename);
  const original = unzipSync(readFileSync(path));
  const edit = () => hit('show spreadsheet editing tools','.document-mode[aria-label="编辑"]');
  const display = (selector,value) => until(()=>evaluate(ui(selector)+'?.textContent.includes('+JSON.stringify(value)+')'),'show '+value);

  async function xmlMaps() {
    const tabs = '.document-ribbon:not([hidden])';
    await hit('open spreadsheet data tab',tabs+' [role=tab][aria-label="数据"]');
    await hit('open the authored XML mappings',tabs+' button[aria-label="XML 映射"]');
    await until(()=>evaluate(ui(map)+'?.options.length === 2'),'show both workbook XML sources');
  }
  async function filter(query) {
    await evaluate(`(() => { const input = ${ui(search)}; input.value = ${JSON.stringify(query)}; input.dispatchEvent(new Event('input',{bubbles:true})); })()`);
  }
  async function checkGrid() {
    await gridValue('Intake Ledger','B5','27.625');
    await gridValue('Field Notes','A4','0007');
    await gridValue('Field Notes','A5','0012');
    await gridValue('Field Notes','B4','North & East Gates');
    await gridValue('Field Notes','B5','南堤 <待复核>');
    await gridValue('Field Notes','C4','TRUE');
    await gridValue('Field Notes','C5','FALSE');
  }

  await openOffice(filename,grid);
  await gridValue('Intake Ledger','A1','HARBOR XML MAPPING');
  await edit();
  await xmlMaps();
  await valueOf(map,'2');
  await display(binding('Archive label'),'Intake Ledger!A11');
  await display(binding('Archive label'),'/a:archive/a:label');
  assert.equal(await evaluate('Boolean('+ui(binding('Calibrated depth'))+')'),false);
  await valueOf(map,'1');
  await filter('h:message');
  await display(binding('Observation'),'Field Notes!B4:B5');
  await display(binding('Observation'),'xl/tables/mapped-notes.xml');
  assert.equal(await evaluate('document.querySelectorAll('+JSON.stringify(dialog+' [data-xml-binding]')+').length'),1);
  await shot('checklist-xlsx-81-filtered-map-source');
  await filter('');
  await display(binding('Calibrated depth'),'Intake Ledger!B5');
  await hit('choose an XML document to import',dialog+' button[aria-label="导入映射 XML"]:not(:disabled)');
  const address = picker+' .path-picker-toolbar input';
  await until(()=>evaluate('Boolean('+ui(address)+')'),'open the authorized XML chooser');
  await evaluate(`(() => { const address = ${ui(address)}; address.value = ${JSON.stringify(project)}; address.form.requestSubmit() })()`);
  await hit('select the exact data payload',picker+' .path-picker-row[data-path='+JSON.stringify(join(project,input))+']');
  await hit('accept the selected XML',picker+' .path-picker-accept');
  await until(()=>evaluate('!'+ui(picker)),'finish source picker');
  await display(dialog+' .worksheet-xml-review:not([hidden])','写入 7 个值');
  await shot('checklist-xlsx-81-native-import-review');
  await hit('apply mapped cells to the native workbook',dialog+' button[aria-label="确认写入工作簿"]');
  await until(()=>evaluate('!'+ui(dialog)),'complete mapped XML import');
  await checkGrid();
  await shot('checklist-xlsx-81-native-boolean-before-save');
  await saveDocument();
  const after = unzipSync(readFileSync(path));
  for (const part of ['xl/sounding-maps.xml','xl/worksheet-soundings.xml','xl/tables/mapped-notes.xml'])
    assert.deepEqual(after[part],original[part],part);

  await reopenSavedOffice(filename,grid);
  await checkGrid();
  await shot('checklist-xlsx-81-mapped-field-notes-reopened');
  await edit();
  await xmlMaps();
  const downloads = join(project,'xml-map-downloads');
  mkdirSync(downloads,{recursive:true});
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:downloads});
  const exported = join(downloads,'Harbor soundings.xml');
  try {
    await hit('export visible mapped native cells',dialog+' button[aria-label="导出映射 XML"]:not(:disabled)');
    await display(dialog+' [role=status]','Harbor soundings.xml');
    await until(()=>existsSync(exported),'download the real mapped XML file',30_000);
    const content = readFileSync(exported,'utf8');
    assert.match(content,/<h:depth>27\.625<\/h:depth>/u);
    assert.match(content,/<h:observation id="0007"><h:message form="field">North &amp; East Gates/u);
    assert.match(content,/<h:observation id="0012"><h:message form="field">南堤 &lt;待复核&gt;<\/h:message><h:verified>false/u);
    await shot('checklist-xlsx-81-export-complete');
    if (savedChecklistSamples) {
      mkdirSync(savedChecklistSamples,{recursive:true});
      copyFileSync(path,join(savedChecklistSamples,'xlsx-81-desktop-xml-maps-reopened.xlsx'));
      copyFileSync(exported,join(savedChecklistSamples,'xlsx-81-desktop-exported.xml'));
    }
  } finally { await call('Page.setDownloadBehavior',{behavior:'default'}) }
  await hit('close the XML mappings',dialog+' button[aria-label="关闭"]');
  await toggleMax(false);
  passed('XLSX-E223','XLSX-E224','XLSX-E225');
}
