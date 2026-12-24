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
import {pathToFileURL} from 'node:url';
import {doubleMatrix,singleMatrix,verifyWhatIf,whatIfFixture} from './check-xlsx-what-if.mjs';
import {checkWhatIfActions,review,plan,whatIfButton} from './check-xlsx-what-if-actions.mjs';

export const xlsxWhatIfFixtures=[whatIfFixture,review,{source:whatIfFixture,name:plan}];
const room='.sheet-what-if[role=dialog]';
const grid='.worksheet-grid:not([hidden])';
const ribbon='.document-ribbon:not([hidden])';
const field=(part,caption)=>part+'[aria-label='+JSON.stringify(caption)+']';
const sceneName='Capacity plan';

export async function checkXlsxWhatIf(context) {
  const {openOffice,reopenSavedOffice,saveDocument,evaluate,until,activeDocument,host,tree,gridValue,
    project,pressEnter,hit,ui,valueOf,resize,shot,passed,savedChecklistSamples}=context;
  const {createXlsxDocumentSession:open}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')).href);
  const path=join(project,whatIfFixture);
  const mode=async()=>{
    if(!await evaluate('Boolean('+ui('.worksheet-formula-editing')+'?.getClientRects().length)'))
      await hit('enter native worksheet editing','.document-mode[aria-label="编辑"]');
  };
  const data=()=>hit('open Data ribbon',field(ribbon+' [role=tab]','数据'));
  const launch=label=>whatIfButton(context,label);
  const control=(selector,label)=>field(room+' '+selector,label);
  const action=(label)=>hit(label,control('button',label));
  const close=()=>action('关闭');
  const set=(label,value)=>valueOf(control(':is(select,input,textarea)',label),value);
  const value=(ref,text)=>gridValue(sceneName,ref,String(text));
  const readStatus=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const edit=async(label,work)=>{
    const before=(await readStatus()).revision;
    await work();
    await until(async()=>(await readStatus()).revision>before,label);
  };
  const present=(selector,label)=>until(()=>evaluate('Boolean('+ui(selector)+')'),label);
  const absent=(selector,label)=>until(()=>evaluate('!'+ui(selector)),label);
  const painted=selector=>until(()=>evaluate(`(() => {
    const popup=${ui(room)}, result=${ui(selector)};
    if (!popup || !result || getComputedStyle(popup).visibility !== 'visible' || Number(getComputedStyle(popup).opacity)<.98)
      return false;
    const box=result.getBoundingClientRect(), bounds=popup.getBoundingClientRect();
    return box.height>0 && box.top>=bounds.top && box.bottom<bounds.bottom
      && !popup.getAnimations().some(animation => animation.playState==='running');
  })()`),'visible what-if output has painted');
  const matches=(cells)=>until(()=>evaluate(`Array.from(document.querySelectorAll('.sheet-what-if-results tr')).map(r=>
    Array.from(r.cells,c=>Number(c.textContent))).flat().join(',')===${JSON.stringify(cells.flat().join(','))}`),
  'actual scenario result matrix matches every cell');

  await checkWhatIfActions(context);
  await resize(2060,1010);
  await openOffice(whatIfFixture,grid);
  await value('A1','Capacity simulation plan');
  await value('D3',62);
  await mode();
  await data();
  await launch('方案管理器');
  await present(room+' [data-scenario="Off shift"]','display the existing native scenario');
  await set('方案名称','Test shift');
  await set('备注','Test capacity with two simultaneous inputs');
  await set('变量（单元格=数值或文本，每行一个）','B3=26\nC3=4');
  await edit('save one native named scenario',()=>action('保存方案'));
  await present(room+' [data-scenario="Test shift"]','saved variables visible in Scenario Manager');
  await value('D3',62);
  await edit('apply both chosen scenario values',()=>hit('apply test native scenario',
    field(room+' [data-scenario="Test shift"] button','应用方案')));
  await present(room+' [data-scenario="Test shift"][data-active]','scenario is marked as applied');
  await painted(room+' [data-scenario="Test shift"]');
  await shot('xlsx-100-scenario-variables-applied');
  await close();
  await value('B3',26);
  await value('C3',4);
  await value('D3',106);

  async function table(area,type,input1,input2,expected) {
    await launch('模拟运算表');
    await set('模拟表区域',area);
    if(type==='two')await set('输入行变量的引用单元格',input1);
    await set('输入列变量的引用单元格',input2??input1);
    await action('预览');
    await matches(expected);
    await value(area.startsWith('E')?'F6':'I6','');
    await painted(room+' .sheet-what-if-results table');
    await shot('xlsx-100-'+type+'-data-table-preview');
    await edit('insert the native what-if data-table group',()=>action('确定'));
    await absent(room,'native data table committed and preview closed');
  }
  await table('E5:F8','column','B3',undefined,singleMatrix);
  await value('F6',42);
  await value('F8',142);
  await table('H5:K8','two','C3','B3',doubleMatrix);
  await value('I6',22);
  await value('K8',177);

  await launch('单变量求解');
  await set('目标单元格','D3');
  await set('可变单元格','B3');
  await set('目标值','162');
  await set('试算下界','0');
  await set('试算上界','80');
  await action('确定');
  await present(room+' [data-proposed="40"]','goal seek proposes the actual solved input');
  await value('B3',26);
  await value('D3',106);
  await painted(room+' [data-proposed="40"]');
  await shot('xlsx-100-native-goal-seek-preview');
  await edit('apply the user-reviewed goal-seek result',()=>action('确定'));
  await value('B3',40);
  await value('D3',162);
  await saveDocument();
  const result=readFileSync(path);
  const persisted=open(path,result);
  verifyWhatIf(persisted,result);
  persisted.close();
  if(savedChecklistSamples) copyFileSync(path,join(savedChecklistSamples,'xlsx-100-scenarios-data-tables-goal-reopened.xlsx'));

  await reopenSavedOffice(whatIfFixture,grid);
  await value('B3',40);
  await value('D3',162);
  await value('F8',142);
  await value('K8',177);
  await mode();
  await data();
  await launch('方案管理器');
  await present(room+' [data-scenario="Test shift"][data-active]','selected native scenario persisted after reopening');
  await close();
  await pressEnter('.worksheet-formula > input:first-child','C3');
  await present(grid+' td[data-cell="C3"].worksheet-active-cell','select the rate parameter');
  await edit('recalculate saved native data table after editing its parameter',()=>pressEnter('.worksheet-formula-input','5'));
  await value('F6',52);
  await value('F8',177);
  await value('I6',22);
  await value('K8',177);
  await value('D3',202);
  await saveDocument();
  await reopenSavedOffice(whatIfFixture,grid);
  await value('F6',52);
  await value('F8',177);
  await value('D3',202);
  if(savedChecklistSamples) copyFileSync(path,join(savedChecklistSamples,'xlsx-100-data-tables-recalculated-reopened.xlsx'));
  await shot('xlsx-100-reopened-native-recalculation');
  passed('XLSX-E173','XLSX-E174','XLSX-E175','XLSX-E176','XLSX-E177');
}
