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
import {homeTools} from './check-xlsx-home-tools-desktop.mjs';
const name = 'xlsx-38-intake-compatibility.xlsx';
const negative = 'xlsx-38-negative-compatibility.zip';
const sheet = 'xl/worksheets/sheet1.xml';
const dialog = '.workbook-compatibility-dialog[open]';
const records = dialog + ' .workbook-compatibility-records';
const grid = '.worksheet-grid';
const branchDisplay = ['CANAL CHOICE ACTIVE','FIELD NOTES FALLBACK','UNWRAPPED SURVEY RECORD'];
export const xlsxCompatibilityFixtures = [name,negative];

export async function checkXlsxCompatibility(context) {
  const { openOffice,reopenSavedOffice,saveDocument,evaluate,until,shot,hit,valueOf,toggleMax,project,savedChecklistSamples,
    ui,pressEnter,passed,gridValue } = context;
  const path = join(project,name);
  const lexical = filename => Buffer.from(unzipSync(readFileSync(filename))[sheet]).toString('utf8');
  const baseline = lexical(path);
  const dormant = source => [...source.matchAll(/<mc:(Choice|Fallback)\b[^>]*>[\s\S]+?<\/mc:\1>/gu)].map(match=>match[0])
    .filter(value=>/CHOICE REQUIRING SURVEY|LATE SUPPORTED CHOICE|FALLBACK INACTIVE|UNSUPPORTED FIELD NOTES/u.test(value));
  const blocks = source => [...source.matchAll(/<mc:AlternateContent>[\s\S]+?<\/mc:AlternateContent>/gu)].map(match=>match[0]);
  const display = (selector,value) => until(()=>evaluate(ui(selector)+'?.textContent.includes('+JSON.stringify(value)+')'),'show '+value);
  const choices = dialog + ' [data-compatibility-category="alternate"]';
  const field = dialog + ' input[type=search]';
  const sections = dialog + ' select';
  const rowCount = (selector,count) => until(()=>evaluate('document.querySelectorAll('+JSON.stringify(selector)+').length === '+count),'inspect '+count+' source records');
  const edit = () => hit('show the workbook editing ribbon','.document-mode[aria-label="编辑"]');
  async function inspect() {
    await hit('open workbook File actions','.document-ribbon:not([hidden]) .office-file-menu');
    await hit('open authored XML and compatibility inspector','[role=menuitem][aria-label="源 XML 和兼容性"]');
    await until(()=>evaluate(ui(sections)+'?.value === "xl/workbook.xml"'),'default inspect workbook source');
    await valueOf(sections,sheet);
  }
  async function gridMarkers() {
    for (const [index,value] of branchDisplay.entries()) await gridValue('Intake Ledger','A'+(index+1),value);
  }
  async function filter(term) {
    await valueOf(field,term);
    await hit('search in the selected XML part',dialog + ' button[aria-label="查找"]');
  }
  const close = () => hit('close XML and compatibility inspector',dialog + ' button[aria-label="关闭"]');

  await openOffice(name,grid);
  await gridMarkers();
  await shot('checklist-xlsx-38-compatibility-grid');
  await edit();
  await inspect();
  await rowCount(choices,2);
  for (const value of ['mc:Ignorable','mc:ProcessContent','mc:PreserveElements','mc:PreserveAttributes','survey:discard',
    '未声明可忽略的命名空间','audit:unlisted','urn:echoink:watershed:inspection-extension']) await display(records,value);
  const chosen = choices + ':has(.workbook-package-fields)';
  await display(chosen,'Choice 2');
  const selections = await evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(choices)}), card => card.innerText)`);
  assert.ok(selections[0].includes('Choice 3') && selections[0].includes('不兼容') && selections[0].includes('已选'));
  assert.ok(selections[1].includes('选定分支') && selections[1].includes('Fallback'));
  await shot('checklist-xlsx-38-compatibility-source-branches');
  const mode = dialog + ' .workbook-source-controls > label:nth-child(2) select';
  await valueOf(mode,'nodes');
  await filter('A1');
  let nodes = records + ' [data-source-cell="A1"]';
  await rowCount(nodes,4);
  const positions = await evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(nodes)}), card => ({
    id:card.querySelector('.workbook-compatibility-identity').textContent,
    span:card.querySelector('.workbook-compatibility-span').textContent,
    raw:card.querySelector('.workbook-compatibility-raw').textContent,
  }))`);
  assert.equal(new Set(positions.map(value=>value.id)).size,4);
  for (const entry of positions) {
    const [start,end] = entry.span.split('–').map(Number);
    assert.equal(entry.raw,baseline.slice(start,end));
  }
  await shot('checklist-xlsx-38-cells-exact-source-spans');
  await close();

  await pressEnter('.worksheet-formula > input:first-child','B5');
  await until(()=>evaluate(ui('td.worksheet-active-cell')+'?.dataset.cell === "B5"'),'select a regular cell within the decorated worksheet');
  await pressEnter('.worksheet-formula-input','24');
  await gridValue('Intake Ledger','D9','104');
  await saveDocument();
  const saved = lexical(path);
  assert.deepEqual(blocks(saved),blocks(baseline));
  assert.equal(saved.match(/<survey:hold[\s\S]+?<\/survey:hold>/u)[0],baseline.match(/<survey:hold[\s\S]+?<\/survey:hold>/u)[0]);
  assert.ok(saved.includes("survey:station='North bank &amp; tide gauge'"));
  await reopenSavedOffice(name,grid);
  await gridMarkers();
  await gridValue('Intake Ledger','B5','24');
  await gridValue('Intake Ledger','D9','104');
  await shot('checklist-xlsx-38-compatibility-reopened');
  await edit();
  await until(()=>evaluate('Boolean('+ui('.document-ribbon:not([hidden])')+' && '+ui('.worksheet-formula-input:not([readonly]):not(:disabled)')+')'),'active branch formula bar is writable');
  await pressEnter('.worksheet-formula > input:first-child','A1');
  await until(()=>evaluate(ui('td.worksheet-active-cell')+'?.dataset.cell === "A1"'),'select the MCE active cell');
  await pressEnter('.worksheet-formula-input','Active survey title updated');
  try { await gridValue('Intake Ledger','A1','Active survey title updated'); }
  catch (error) {
    console.log('active source grid', await evaluate(`({notice:${ui('#notice')}?.textContent, formula:${ui('.worksheet-formula-input')}?.value, cell:${ui('td[data-cell="A1"]')}?.textContent})`));
    throw error;
  }
  await saveDocument();
  assert.equal(dormant(baseline).length,4);
  assert.deepEqual(dormant(lexical(path)),dormant(baseline));
  await reopenSavedOffice(name,grid);
  await gridValue('Intake Ledger','A1','Active survey title updated');
  await gridValue('Intake Ledger','A2',branchDisplay[1]);
  await shot('checklist-xlsx-38-active-branch-reopened');
  await toggleMax(false);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(path,join(savedChecklistSamples,'xlsx-38-compatibility-desktop-reopened.xlsx'));
  }

  const bad = unzipSync(readFileSync(join(project,negative)));
  for (const [file,bytes] of Object.entries(bad)) writeFileSync(join(project,'xlsx-38-ui-'+file),bytes);
  await evaluate(`(${ui('.file-list')}).dispatchEvent(new KeyboardEvent('keydown',{key:'F10',shiftKey:true,bubbles:true}))`);
  await hit('refresh workspace specimen list','[role=menuitem][aria-label="刷新"]');
  await hit('open workbook requiring an unsupported namespace','.file-row[aria-label="xlsx-38-ui-must-understand.xlsx"]');
  await display('#notice','MCE MustUnderstand namespace is unavailable');
  await shot('checklist-xlsx-38-must-understand-diagnostic');
  await openOffice('xlsx-38-ui-invalid-alternate-order.xlsx',grid);
  await edit();
  await inspect();
  await display(dialog + ' .workbook-compatibility-issue','Choice elements followed by at most one Fallback');
  await shot('checklist-xlsx-38-branch-order-diagnostic');
  await close();
  await toggleMax(false);
  passed('XLSX-P015','XLSX-P016','XLSX-P017','XLSX-P018','XLSX-P019','XLSX-P020','XLSX-P021','XLSX-P022','XLSX-P023',
    'XLSX-P024','XLSX-P025','XLSX-P052','XLSX-P053','XLSX-P059','XLSX-P060','XLSX-P061','XLSX-P062','XLSX-P063','XLSX-V005');
}

export const xlsxChoiceFixtures=['xlsx-d2-mce-20261218-110236.xlsx'];
export async function checkXlsxChoice(context) {
  const [source]=xlsxChoiceFixtures;
  const t=await homeTools(context,'mce-choice',source);
  const path=join(context.project,source);
  const xml=()=>Buffer.from(unzipSync(readFileSync(path))[sheet]).toString('utf8');
  const passive=text=>[...text.matchAll(/<mc:(Choice|Fallback)\b[^>]*>[\s\S]+?<\/mc:\1>/gu)]
    .map(match=>match[0]).filter(value=>/CHOICE REQUIRING SURVEY|LATE SUPPORTED CHOICE|FALLBACK INACTIVE|UNSUPPORTED FIELD NOTES/u.test(value));
  const original=passive(xml());
  const observed=async()=>(await t.read()).A1.value;
  const inspect=async()=>{
    const choices=dialog+' [data-compatibility-category="alternate"]';
    await context.hit('open file actions','.document-ribbon:not([hidden]) .office-file-menu');
    await context.hit('inspect markup','[role=menuitem][aria-label="源 XML 和兼容性"]');
    await t.wait(dialog+' select');
    await context.valueOf(dialog+' select',sheet);
    await t.until(()=>t.evaluate('document.querySelectorAll('+JSON.stringify(choices)+').length===2'),'two valid alternate containers');
    const result=await t.evaluate('Array.from(document.querySelectorAll('+JSON.stringify(choices)+'),card=>card.innerText)');
    assert.ok(result[0].includes('Choice 2')&&result[0].includes('已选')&&result[1].includes('Fallback'),result.join(' '));
    await t.shot('mce-choice-branches');
    await context.hit('close markup',dialog+' button[aria-label="关闭"]');
    return result;
  };
  try {
    assert.equal(original.length,4);
    const before=branchDisplay[0],after='更新已选分支';
    assert.equal(await observed(),before);
    const parts=await inspect();
    await t.select('A1');
    await context.pressEnter(t.bar,after);
    await t.roundtrip(before,after,observed);
    assert.equal((await t.read()).A2.value,branchDisplay[1]);
    await t.prove('S-00',{parts,before,after});
    await t.finish(async()=>{
      assert.equal(await observed(),after);
      const text=xml();
      assert.deepEqual(passive(text),original);
      assert.ok(text.includes('survey:Requires="survey" Requires="x"'));
      for(const key of ['begin','middle','end'])assert.ok(text.includes('<survey:meta key="'+key+'"/>'));
      await t.shot('mce-choice-reopened');
      return {value:after,unchanged:original.length};
    });
  } catch(error) {
    await t.shot('mce-choice-failed').catch(()=>{});
    throw error;
  }
}
