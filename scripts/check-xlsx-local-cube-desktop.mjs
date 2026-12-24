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
import {copyFileSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync} from 'fflate';

import { withHarborModels, xlsxLocalCubeFixtures } from './xlsx-local-cube-fixture.mjs';
export { xlsxLocalCubeFixtures };
const grid='.worksheet-grid';
const ribbon='.document-ribbon:not([hidden])';
const modal='.workbook-package-dialog[open]';
const cubeRecords=modal+' .workbook-package-records [data-workbook-data-source="local-cube"]';
const cell=ref=>grid+' td[data-cell='+JSON.stringify(ref)+']';
const members='Member Examples';
const sets='Sets and Values';
const facts='Harbor Facts';
const sourceParts=['xl/cube/local-model-1.xml','xl/cube/local-model-2.xml','xl/cube-connections.xml','[Content_Types].xml'];

export async function checkXlsxLocalCube(context) {
  const {openOffice,reopenSavedOffice,saveDocument,evaluate,until,shot,hit,toggleMax,project,savedChecklistSamples,
    ui,pressEnter,passed,gridValue,resize}=context;
  const edit=()=>hit('enable CUBE worksheet editing','.document-mode[aria-label="编辑"]');
  const calc=async()=>{
    await hit('show the Formulas ribbon',ribbon+' [role=tab][aria-label="公式"]');
    await hit('recalculate the bound local workbook',ribbon+' button[aria-label="计算工作簿"]');
  };
  const offline=(ref,state)=>until(()=>evaluate('Boolean('+ui(cell(ref)+' [data-formula-cache-state="'+state+'"]')+')'),
    'show '+state+' dependency state for '+ref);
  const editCell=async(address,value)=>{
    await until(()=>evaluate('Boolean('+ui('.worksheet-formula-input:not([readonly]):not(:disabled)')+')'),
      'enable native formula bar editing');
    await pressEnter('.worksheet-formula > input:first-child',address);
    await until(()=>evaluate(ui('td.worksheet-active-cell')+'?.dataset.cell === '+JSON.stringify(address)),'select '+address);
    await pressEnter('.worksheet-formula-input',value);
  };
  async function inspect(detached){
    await hit('open workbook file actions',ribbon+' .office-file-menu');
    await hit('inspect the workbook package','[role=menuitem][aria-label="检查工作簿封装"]');
    await hit('show workbook-local and detached providers',modal+' [data-workbook-package-section="data-sources"]');
    await until(()=>evaluate(`(() => {
      const records = ${ui(cubeRecords)}?.parentElement?.querySelectorAll('[data-workbook-data-source="local-cube"]');
      const values = Array.from(records ?? [], record => record.textContent);
      return values.length === ${detached?1:2} && values.every(text => text.includes('工作簿内数据立方体') && text.includes('A1:G7'))
        && values.some(text => text.includes('Finance')) && ${detached?'!':' '}values.some(text => text.includes('local-model-1.xml'));
    })()`),'inspect the explicit local fact ranges and available connection names');
    await shot(detached?'checklist-xlsx-125-detached-cube-source':'checklist-xlsx-125-local-cube-sources');
    await hit('close workbook data source inspector',modal+' button[aria-label="关闭"]');
  }
  async function checkLocal(expectingEdited) {
    for(const [ref,value] of Object.entries({F2:'MySalesKPI',F3:'Sales KPI Goal',F4:'461',F5:'450',F6:'Fiscal 2004',
      F7:'Fiscal 2004',F8:'SalesFor2004',F9:'Fiscal 2004',F10:'Calendar year',F11:'12500',F12:'80',
      F13:'Fiscal 2004',F14:'Fiscal 2004',F15:'#N/A',F16:'924',F17:'4'})) await gridValue(members,ref,value);
    await offline('F16','cached');
    await offline('F17','cached');
    await shot(expectingEdited?'checklist-xlsx-125-reopened-member-examples':'checklist-xlsx-125-calculated-kpi-and-member-examples');
    const profit=expectingEdited?'53':'47';
    for(const [ref,value] of Object.entries({F2:'Top Month',F3:'#VALUE!',F4:'Top Month',F5:'80',F6:'216',F7:'Products',F8:'Products',
      F9:expectingEdited?'Food':'Equipment',F10:'Food',F11:'3',F12:'3',F13:profit,F14:profit,F15:profit,F16:'366',
      F17:'#VALUE!',F18:'#N/A',F19:'#N/A',F20:expectingEdited?'159':'141',F21:'215',F22:'Retained remote caption',F23:'',F24:'321'})) {
      await gridValue(sets,ref,value);
    }
    await offline('F22','cached');
    await offline('F23','pending');
    await offline('F24','cached');
    await shot(expectingEdited?'checklist-xlsx-125-native-saved-cube-results':'checklist-xlsx-125-local-cube-set-ranking-and-aggregation');
  }
  await resize(1504,960);
  for(const [index,filename] of xlsxLocalCubeFixtures.entries()){
    const detached=index===1;
    const path=join(project,filename);
    const bytes=withHarborModels(readFileSync(path));
    writeFileSync(path,bytes);
    const initial=unzipSync(bytes);
    await openOffice(filename,grid);
    await gridValue(sets,'F13',detached?'47':'Needs recalculation');
    if(detached) await offline('F13','cached');
    await edit();
    await inspect(detached);
    await calc();
    if(detached) {
      await gridValue(sets,'F13','47');
      await offline('F13','cached');
    } else await checkLocal(false);

    await gridValue(facts,'A1','Fiscal Month');
    await editCell('F3','37');
    await gridValue(facts,'F3','37');
    await editCell('D5','40');
    await gridValue(facts,'D5','40');
    await shot(detached?'checklist-xlsx-125-detached-source-edited':'checklist-xlsx-125-native-fact-data-edit');
    await gridValue(sets,'F9','Food');
    await gridValue(sets,'F13',detached?'47':'53');
    if(detached) await offline('F13','cached');
    await saveDocument();
    const saved=unzipSync(readFileSync(path));
    for(const part of sourceParts) assert.deepEqual(saved[part],initial[part],part);
    await reopenSavedOffice(filename,grid);
    if(detached){
      await gridValue(facts,'F3','37');
      await gridValue(facts,'D5','40');
      await gridValue(sets,'F9','Food');
      await gridValue(sets,'F13','47');
      await offline('F13','cached');
      await gridValue(sets,'F20','141');
      await gridValue(sets,'F23','');
      await offline('F23','pending');
    await offline('F24','cached');
      await shot('checklist-xlsx-125-detached-cache-reopened');
    } else await checkLocal(true);
    await toggleMax(false);
    if(savedChecklistSamples){
      mkdirSync(savedChecklistSamples,{recursive:true});
      copyFileSync(path,join(savedChecklistSamples,filename.replace('.xlsx','-desktop-reopened.xlsx')));
    }
  }
  passed('XLSX-V093','XLSX-V094','XLSX-V095','XLSX-V096','XLSX-V097','XLSX-V098','XLSX-V099');
}
