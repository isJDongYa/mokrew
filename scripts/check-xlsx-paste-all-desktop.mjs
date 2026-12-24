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
import {unzipSync} from 'fflate';

const fixture='xlsx-78-native-paste-all.xlsx';
export const xlsxPasteAllFixtures=[fixture];
const grid='.worksheet-grid:not([hidden])';
const names='.worksheet-formula-editing > input:first-child';
const command=title=>'.document-ribbon button[aria-label='+JSON.stringify(title)+']';
const cell=ref=>grid+' td[data-cell='+JSON.stringify(ref)+']';
const marker=ref=>cell(ref)+' button.worksheet-review-marker';
const compact='.sheet-review';
const worksheet='.worksheet-tab[aria-label="Dispatch archive"]';
const markerType='web application/x-mokrew-sheet-selection';
const origin='workbook:sheet:1';
const other='workbook:sheet:2';

export async function checkXlsxPasteAll({openOffice,reopenSavedOffice,saveDocument,activeDocument,evaluate,until,shot,hit,resize,
  project,savedChecklistSamples,host,pressEnter,mouseClick,ui,passed}) {
  const wait=(selector,caption)=>until(()=>evaluate('Boolean('+ui(selector)+')'),caption);
  const present=(ref,value)=>until(()=>evaluate(ui(cell(ref))+'?.textContent.trim() === '+JSON.stringify(value)),ref+' renders '+value);
  const content=async(view,fields={})=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),view,...fields})).content;
  const frame=()=>evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))');
  async function select(ref) {
    await pressEnter(names,ref);
    await wait(cell(ref.split(':')[0])+'.worksheet-active-cell','selected worksheet range '+ref);
    await frame();
  }
  async function verify() {
    const [values,topology]=await Promise.all([
      content('grid',{sheet:other,rowStart:9,columnStart:1,rowCount:2,columnCount:6}),content('workbench'),
    ]);
    const projected=Object.fromEntries(values.rows.flatMap(row=>row.cells.map(cell=>[cell.ref,cell])));
    assert.equal(projected.A9.value,'4.0 L/s');
    assert.equal(projected.B9.formula,'A9*2');
    assert.equal(projected.B10.rawValue,'16');
    assert.equal(projected.B9.style.backgroundColor.toLowerCase(),'#ddeffc');
    assert.equal(projected.E9.hyperlink.target,'https://example.com/valves/cedar');
    assert.deepEqual(projected.D9.richText.runs.map(run=>run.text),['Valve ','Cedar']);
    const sheet=topology.workbook.sheets.find(item=>item.id===other);
    assert.ok(sheet.dataValidations.some(rule=>rule.ranges.includes('C9') && rule.formula1==='"Reviewed,Pending"'));
    assert.ok(sheet.conditionalFormattingRules.some(rule=>rule.ranges.join(' ')==='A9:A10' && rule.visual.kind==='dataBar'));
    const previous=topology.workbook.sheets.find(item=>item.id===origin).review.conversations.find(item=>item.reference==='D3');
    const next=sheet.review.conversations.find(item=>item.reference==='D10');
    assert.equal(next.done,true);
    assert.notEqual(next.messages[0].id,previous.messages[0].id);
    assert.equal(next.messages[1].parentId,next.messages[0].id);
    assert.deepEqual(next.messages.map(message=>message.text),previous.messages.map(message=>message.text));
    await wait(cell('A9')+' .worksheet-conditional-bar[data-percentage="10"]','pasted first bar retains the relative scale');
    await wait(cell('A10')+' .worksheet-conditional-bar[data-percentage="90"]','pasted second bar retains the relative scale');
  }

  await resize(1720,1000);
  await openOffice(fixture,grid);
  await present('A2','4.0 L/s');
  await hit('enter worksheet edit mode','.document-mode[aria-label="编辑"]');
  await wait(names,'worksheet formula tools are ready');
  await select('A2:G3');
  await mouseClick(command('复制选区'));
  await until(()=>evaluate(`navigator.clipboard.read().then(items=>items.some(item=>item.types.includes(${JSON.stringify(markerType)})))`).catch(()=>false),
    'the copied cell rectangle is on the native clipboard');
  await mouseClick(worksheet);
  await select('A9');
  await mouseClick(command('选择性粘贴'));
  await wait('[role=menuitem][aria-label="全部"]','the full paste action is available');
  await mouseClick('[role=menuitem][aria-label="全部"]');
  await present('B10','16');
  await present('D9','Valve Cedar');
  await present('E10','Motor replacement sign-off');
  await verify();
  await mouseClick(marker('C9'));
  await until(()=>evaluate(ui(compact+' .sheet-review-note p')+'?.textContent.includes("Gasket was checked")'),'pasted classic note is displayed');
  await mouseClick(compact+' header button');
  await mouseClick(marker('D10'));
  await until(()=>evaluate(ui(compact+' .sheet-review-thread')+'?.dataset.resolved==="true"'),'pasted review conversation is displayed and resolved');
  await until(()=>evaluate(`document.querySelectorAll(${JSON.stringify(compact+' .sheet-review-message')}).length===2`),'both native review messages render');
  await shot('xlsx-78-pasted-full-native-content');
  await mouseClick(compact+' header button');
  await saveDocument();
  const saved=join(project,fixture);
  const parts=unzipSync(readFileSync(saved));
  assert.ok(parts['xl/threadedComments/threadedComment2.xml']);
  assert.match(Buffer.from(parts['xl/worksheets/sheet2.xml']).toString(),/ref="E10:F10"/u);
  await reopenSavedOffice(fixture,grid);
  await mouseClick(worksheet);
  await present('B10','16');
  await verify();
  if(savedChecklistSamples) copyFileSync(saved,join(savedChecklistSamples,'xlsx78-native-paste-all-reopened.xlsx'));
  await shot('xlsx-78-full-native-paste-reopened');
  passed('XLSX-E065');
}
