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
import {expectedCycles,expectedSteps,formulaStepsFixture,verifyIteration} from './check-xlsx-formula-steps.mjs';

export const xlsxFormulaStepsFixtures=[formulaStepsFixture];
const grid='.worksheet-grid:not([hidden])';
const ribbon='.document-ribbon:not([hidden])';
const panel='.sheet-formula-steps[role=dialog]';
const sheet='Formula lab';
const label=(part,name)=>part+'[aria-label='+JSON.stringify(name)+']';
export async function checkXlsxFormulaSteps({openOffice,reopenSavedOffice,saveDocument,evaluate,until,activeDocument,host,
  tree,project,gridValue,pressEnter,hit,ui,valueOf,resize,shot,passed,savedChecklistSamples}) {
  const {createXlsxDocumentSession:open}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')).href);
  const path=join(project,formulaStepsFixture);
  const edit=()=>hit('open worksheet formula editor','.document-mode[aria-label="编辑"]');
  const formulas=()=>hit('select formula ribbon',label(ribbon+' [role=tab]','公式'));
  const choose=async ref=>{
    await pressEnter('.worksheet-formula > input:first-child',ref);
    await until(()=>evaluate('Boolean('+ui(grid+' td[data-cell='+JSON.stringify(ref)+'].worksheet-active-cell')+')'),
      'select actual cell '+ref);
    await evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(()=>r(true))))');
  };
  const steps=()=>hit('open actual formula step evaluator',label(ribbon+' button','公式求值'));
  const next=()=>hit('evaluate next operand',label(panel+' button:not(:disabled)','求值'));
  const waitStep=([expr,value])=>until(()=>evaluate(ui(panel+' .sheet-formula-step-expression')+'?.textContent==='+JSON.stringify(expr)+
    ' && '+ui(panel+' .sheet-formula-step-result')+'?.textContent==='+JSON.stringify(value)), 'visible evaluation of '+expr);
  const revision=async()=>(await host.runtime.dispatch('document.status',{id:await activeDocument()})).revision;
  const change=async work=>{
    const old=await revision();
    await work();
    await until(async()=>await revision()>old,'change workbook calculation parameters');
  };

  await resize(1750,970);
  await openOffice(formulaStepsFixture,grid);
  await gridValue(sheet,'A1','Formula operations lab');
  await gridValue(sheet,'B3','7');
  await edit();
  await formulas();
  await choose('B3');
  const before=await revision();
  await steps();
  await waitStep(expectedSteps[0]);
  for(const [index,entry] of expectedSteps.slice(1).entries()) {
    await next();
    await waitStep(entry);
    if(index===1||index===4) await shot('xlsx-105-formula-step-'+(index+2));
  }
  assert.equal(await revision(),before);
  await hit('return to prior evaluated branch',label(panel+' button','上一步'));
  await waitStep(expectedSteps.at(-2));
  await hit('close evaluation dialog',label(panel+' button','关闭'));

  await hit('open iterative calculation form',label(ribbon+' button','迭代计算'));
  const form='.form-popover:not(.sheet-formula-steps)';
  const field=(part,name)=>label(form+' '+part,name);
  await valueOf(field('select','启用循环计算'),'yes');
  await valueOf(field('input','最大迭代次数'),'6');
  await valueOf(field('input','最大变化量'),'0.000001');
  await change(()=>hit('apply calculation and iteration settings',form+' button[type=submit]'));
  for(const [ref,value] of Object.entries(expectedCycles)) await gridValue(sheet,ref,String(value));
  await shot('xlsx-105-native-circular-calculation');
  await saveDocument();
  const bytes=readFileSync(path),native=open(path,bytes);
  verifyIteration(native,bytes);
  native.close();

  await reopenSavedOffice(formulaStepsFixture,grid);
  for(const [ref,value] of Object.entries(expectedCycles)) await gridValue(sheet,ref,String(value));
  await edit();
  await formulas();
  await hit('open persisted iterative calculation form',label(ribbon+' button','迭代计算'));
  await until(()=>evaluate(ui(field('select','启用循环计算'))+'?.value==="yes" && '+
    ui(field('input','最大迭代次数'))+'?.value==="6" && '+ui(field('input','最大变化量'))+'?.value==="0.000001"'),
  'saved native iteration options open with the same values');
  await shot('xlsx-105-iteration-settings-reopened');
  if(savedChecklistSamples) copyFileSync(path,join(savedChecklistSamples,'xlsx-105-formula-steps-and-iteration-reopened.xlsx'));
  passed('XLSX-E157','XLSX-E172');
}
