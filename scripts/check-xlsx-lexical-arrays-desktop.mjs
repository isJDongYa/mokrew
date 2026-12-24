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
import { pathToFileURL } from 'node:url';

const name = 'xlsx-76-native-lexical-closures.xlsx';
export const xlsxLexicalArraysFixtures = [name];
const cell = ref => `.worksheet-grid td[data-cell="${ref}"]`;
const address = '.worksheet-formula > input:first-child';
const formula = '.worksheet-formula-input';

export async function checkXlsxLexicalArrays({ openOffice, activeDocument, reopenSavedOffice, saveDocument, evaluate, until,
  gridValue, project, host, tree, ui, hit, pressEnter, resize, shot, passed, savedChecklistSamples }) {
  const directory = join(tree,'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime');
  const { createXlsxDocumentSession } = await import(pathToFileURL(join(directory,'session.js')).href);
  const { calculateXlsxModel } = await import(pathToFileURL(join(directory,'spreadsheet/formulaCalculation.js')).href);
  const { parseXlsxFormula, serializeXlsxFormula } = await import(pathToFileURL(join(directory,'spreadsheet/formulaLanguage.js')).href);
  const path = join(project,name);
  const original = readFileSync(path);
  const open = bytes => createXlsxDocumentSession(path,bytes);
  const initial = open(original);
  const ast = initial.ast();
  const sheet = ast.workbook.sheets[1].id;
  const from = (session,ref) => session.ast().worksheets.get(sheet).cells.find(item => item.reference === ref);
  assert.deepEqual(ast.parseDiagnostics,[]);
  const invoked = parseXlsxFormula(from(initial,'H16').formula.text);
  assert.equal(invoked.kind,'invoke');
  assert.equal(invoked.callee.name,'LAMBDA');
  assert.equal(serializeXlsxFormula(invoked),from(initial,'H16').formula.text);
  const c = calculateXlsxModel(ast.workbook,ast.worksheets,ast.sharedStrings,{preserveUnavailable:true});
  const source = { H14:85, H15:33, H16:26, H17:12, H18:999, H19:12, I14:37, I15:13, I16:43, I17:28,
    K14:28,K15:13,K16:34,K17:19,M14:91,N14:3 };
  assert.deepEqual(c.dependencies(sheet,'H14'),[]);
  assert.deepEqual(c.dependencies(sheet,'H15'),[sheet+'!B3']);
  assert.deepEqual(c.dependencies(sheet,'H18'),[sheet+'!D20']);
  for (const [ref,value] of Object.entries(source)) assert.deepEqual(c.value(sheet,ref),{kind:'number',value},ref);
  assert.deepEqual(c.value(sheet,'H20'),{kind:'error',code:'#CALC!'});

  await resize(1720,980);
  await openOffice(name,cell('A2'));
  await gridValue('Array lab','A1','Basin sampling lab');
  const select = async ref => {
    await pressEnter(address,ref);
    await until(() => evaluate('Boolean(' + ui(cell(ref) + '.worksheet-active-cell') + ')'), 'actual grid selected ' + ref);
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
  };
  const shown = async (ref,value) => { await select(ref); await gridValue('Array lab',ref,String(value)); };
  for (const ref of ['H14','H15','H16','H17','H18','H19','I15','K17','M14','N14']) await shown(ref,source[ref]);
  await shot('xlsx-76-authored-array-closures');
  await hit('edit closure inputs','button.document-mode[aria-label="编辑"]');
  await until(() => evaluate('Boolean(' + ui('.worksheet-formula-editing') + ')'),'editable native formula bar');
  const mutate = async (ref,value) => {
    await select(ref);
    const id=await activeDocument();
    const revision=(await host.runtime.dispatch('document.status',{id})).revision;
    await pressEnter(formula,value);
    await until(async () => (await host.runtime.dispatch('document.status',{id})).revision>revision,'native edit at '+ref);
    // The revision can advance while the old grid is still committing. Enter moves down on these sheets.
    const next = ref.replace(/\d+$/u,row=>String(Number(row)+1));
    await until(() => evaluate('Boolean(' + ui('.worksheet-grid[data-entry-mode="ready"] td.worksheet-active-cell[data-cell="'+next+'"]') + ')'),
      'the committed grid moved from '+ref+' to '+next);
  };
  await mutate('B3','40');
  for (const [ref,value] of Object.entries({H15:46,I14:50,K14:41,M14:104})) await shown(ref,value);
  await mutate('C4','1');
  for (const [ref,value] of Object.entries({I15:23,K15:14,N14:4})) await shown(ref,value);
  await mutate('D22','=MAP(B3:B4,LAMBDA(reading,reading-10))');
  await shown('D22',30);
  assert.equal(await evaluate(ui(formula)+'.value'),'=MAP(B3:B4,LAMBDA(reading,reading-10))');
  await shown('D23',3);
  assert.equal(await evaluate(ui(formula) + '?.readOnly'),true);
  const nested='=LET(scale,2,MAP(B3:B4,LAMBDA(reading,reading*scale)))';
  assert.equal(from(initial,'F22'),undefined);
  assert.equal(from(initial,'F23'),undefined);
  await mutate('F22',nested);
  await shown('F22',80);
  assert.equal(await evaluate(ui(formula)+'.value'),nested);
  await shown('F23',26);
  assert.equal(await evaluate(ui(formula)+'.readOnly'),true);
  const id=await activeDocument();
  const status=()=>host.runtime.dispatch('document.status',{id});
  const {cursor}=await status();
  const history=async (label,expected)=>{
    await hit(label,'.office-quick-actions button[aria-label="'+label+'"]:not(:disabled)');
    await until(async ()=>(await status()).cursor===expected,'closure '+label);
  };
  await history('撤销',cursor-1);
  // Undo publishes the history cursor before the sheet has repainted.
  // Wait for both values before navigating in the replacement grid.
  await gridValue('Array lab','F22','');
  await gridValue('Array lab','F23','');
  await select('F23');
  assert.equal(await evaluate(ui(formula)+'.readOnly'),false);
  await shown('D23',3);
  await history('重做',cursor);
  await gridValue('Array lab','F22','80');
  await gridValue('Array lab','F23','26');
  await shown('F23',26);
  await shot('xlsx-76-restored-local-spill');
  await saveDocument();

  const written=open(readFileSync(path));
  for (const [ref,value] of Object.entries({H14:85,H15:46,H16:26,H17:12,H18:999,H19:12,I14:50,I15:23,K14:41,K15:14,M14:104,N14:4,D22:30,D23:3})) {
    assert.equal(from(written,ref).content.value,value,ref);
  }
  assert.deepEqual(written.ast().parseDiagnostics,[]);
  assert.equal(from(written,'D22').formula.range.reference,'D22:D23');
  assert.equal(from(written,'D22').formula.text,'_xlfn.MAP(B3:B4,_xlfn.LAMBDA(_xlpm.reading,_xlpm.reading-10))');
  assert.equal(from(written,'D23').formulaMembership.masterCell,'D22');
  assert.equal(from(written,'F22').formula.range.reference,'F22:F23');
  assert.equal(from(written,'F23').formulaMembership.masterCell,'F22');
  assert.equal(from(written,'F22').formula.text,'_xlfn.LET(_xlpm.scale,2,_xlfn.MAP(B3:B4,_xlfn.LAMBDA(_xlpm.reading,_xlpm.reading*_xlpm.scale)))');
  assert.equal(from(written,'I14').formula.text,from(initial,'I14').formula.text);
  assert.equal(from(written,'H17').formula.text,from(initial,'H17').formula.text);
  assert.deepEqual(written.ast().workbook.definedNames,ast.workbook.definedNames);
  // Reopening restores the last viewport. A1 may be outside the virtualized window.
  await reopenSavedOffice(name,'.worksheet-grid td[data-cell]');
  await shown('A1','Basin sampling lab');
  for (const [ref,value] of Object.entries({H15:46,I15:23,K15:14,N14:4,D23:3})) await shown(ref,value);
  await shown('F22',80);
  assert.equal(await evaluate(ui(formula)+'.value'),nested);
  await shown('F23',26);
  assert.equal(await evaluate(ui(formula)+'.readOnly'),true);
  await select('D22');
  assert.equal(await evaluate(ui(formula)+'.value'),'=MAP(B3:B4,LAMBDA(reading,reading-10))');
  await shot('xlsx-76-reopened-array-closures');
  if (savedChecklistSamples) copyFileSync(path,join(savedChecklistSamples,'xlsx-76-native-lexical-arrays-reopened.xlsx'));
  passed('XLSX-V387','XLSX-V388','XLSX-V395','XLSX-V396','XLSX-V397');
}
