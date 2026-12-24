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

const scenario = 'xlsx-45-retention-value-types.xlsx';
export const xlsxValueTypeFixtures = [scenario];
const grid = '.worksheet-grid:not([hidden])';
const td = ref => grid + ' [data-cell="' + ref + '"]';
const tab = name => '.worksheet-tab[aria-label="' + name + '"]';
const formula = '.worksheet-formula-editing > .worksheet-formula-input';
const nameBox = '.worksheet-formula-editing > input:first-child';
const strongColor = 'rgb(18, 106, 117)';
const earthColor = 'rgb(174, 110, 38)';

export async function checkXlsxValueTypes({openOffice,reopenSavedOffice,saveDocument,activeDocument,evaluate,until,shot,
  passed,hit,pressEnter,toggleMax,resize,project,savedChecklistSamples,host,ui,call}) {
  const file = join(project,scenario);
  const original = unzipSync(readFileSync(file));
  async function read() {
    const id = await activeDocument();
    const book = (await host.runtime.dispatch('document.preview',{id,view:'workbench'})).content.workbook;
    const sheet = book.sheets[0].id;
    const native = (await host.runtime.dispatch('document.preview',{id,view:'grid',sheet,rowStart:1,columnStart:1,rowCount:12,columnCount:2})).content;
    return Object.fromEntries(native.rows.flatMap(row=>row.cells.map(cell=>[cell.ref,cell])));
  }
  const stone = (ref, kind, display) => until(() => evaluate(`(() => {
    const cell = ${ui(td(ref))};
    return cell?.dataset.temporalKind === ${JSON.stringify(kind)} && cell.textContent.trim() === ${JSON.stringify(display)};
  })()`),`${ref} shows ${display} with ${kind} semantics`);
  async function paintedValues(richValue = '  Start End  ') {
    await stone('B2','isoDate','2026-12-02T07:15:00Z');
    await stone('B3','excel1900LeapDay','1900-02-29');
    await stone('B4','time','12:00:00');
    await stone('B5','elapsed','27:00');
    await stone('B6','calendar','1900-03-01');
    const runs = ui(td('B7')+' .worksheet-cell-text');
    await until(() => evaluate(`${runs}?.textContent === ${JSON.stringify(richValue)}`),'leading, inter-run and trailing rich spaces remain painted');
    const paints = await evaluate(`Array.from(${runs}.querySelectorAll('.worksheet-cell-run'),item=>getComputedStyle(item).color)`);
    assert.ok(paints.includes(strongColor) && paints.includes(earthColor));
    const reading = ui(td('B8')+' ruby[data-start="0"][data-end="2"] rt');
    await until(() => evaluate(`${reading}?.textContent === 'gǎng kǒu'`),'native phonetic interval appears above its source text');
    const bitmap = ui(td('B11')+' img.worksheet-cell-image');
    await until(()=>evaluate(`${bitmap}?.naturalWidth === 180 && ${bitmap}.naturalHeight === 102 && ${bitmap}.alt.includes('green band')`),
      'the local rich value image displays inside its own cell and carries alt text');
  }

  await resize(1512,954);
  await openOffice(scenario,grid);
  await paintedValues();
  const before = await read();
  assert.equal(before.B2.temporal.iso,'2026-12-02T07:15:00Z');
  assert.equal(before.B3.temporal.serial,60);
  assert.deepEqual([before.B3.temporal.value.year,before.B3.temporal.value.month,before.B3.temporal.value.day],[1900,2,29]);
  assert.equal(before.B4.temporal.value.hour,12);
  assert.deepEqual(before.B7.richText.runs.map(run=>run.text),['  Start ','End  ']);
  assert.deepEqual(before.B8.richText.pronunciations.map(({start,end,text})=>[start,end,text]),[[0,2,'gǎng kǒu']]);
  assert.equal(before.B11.cellImage.partPath,'xl/media/gauge.png');
  assert.equal(before.B11.cellImage.relationshipId,'rIdAsset');
  const external='https://example.invalid/reference?quarter=4#flow';
  assert.equal(before.B10.hyperlink.target,external);
  assert.equal(await evaluate(ui(td('B10')+' [data-hyperlink-kind="external"]')+'.dataset.hyperlinkTarget'),external);
  await shot('xlsx-45-native-values-rendered');
  await hit('follow internal worksheet hyperlink',td('B9')+' button[data-hyperlink-kind="internal"]');
  await until(() => evaluate(`${ui(tab('Remote totals'))}?.getAttribute('aria-selected') === 'true' && ${ui(td('C3')+'.worksheet-active-cell')}?.textContent.trim() === '72'`),
    'the internal link selects Remote totals C3');
  await hit('return to the reading fixture',tab('Arrival register'));
  await hit('enter native edit mode','button.document-mode[aria-label="编辑"]');
  await until(()=>evaluate('Boolean('+ui(nameBox)+')'),'the workbook formula toolbar is editable');
  await pressEnter(nameBox,'B7');
  await until(()=>evaluate('Boolean('+ui(td('B7')+'.worksheet-active-cell')+')'),'select the authored rich-text cell');
  const key = async (key, code) => {
    await call('Input.dispatchKeyEvent',{type:'keyDown',key,code:key,windowsVirtualKeyCode:code});
    await call('Input.dispatchKeyEvent',{type:'keyUp',key,code:key,windowsVirtualKeyCode:code});
  };
  const inline = grid+'.worksheet-editing .worksheet-cell-input';
  await key('F2',113);
  await until(()=>evaluate('Boolean('+ui(inline)+')'),'F2 opens the actual rich-text source');
  await evaluate(ui(inline)+'.setSelectionRange(3,3)');
  await call('Input.insertText',{text:'-'});
  await key('F2',113);
  await until(()=>evaluate('document.activeElement === '+ui(formula)),'the formula bar receives the first edit');
  await evaluate(`(() => {
    const bar = ${ui(formula)};
    bar.setSelectionRange(bar.value.length-2,bar.value.length-2);
  })()`);
  await call('Input.insertText',{text:'!'});
  await key('Enter',13);
  const richValue = '  S-tart End!  ';
  const richRuns = ['  S-tart ','End!  '];
  const runStyles = before.B7.richText.runs.map(run=>run.style);
  const editedRich = async () => {
    const item = (await read()).B7;
    return item.value === richValue && item.richText?.runs.map(run=>run.text).join('|') === richRuns.join('|');
  };
  await until(editedRich,'the two disjoint edits retain their independent native formatting');
  assert.deepEqual((await read()).B7.richText.runs.map(run=>run.style),runStyles);
  await hit('undo the full rich text edit','.office-quick-actions button[aria-label="撤销"]:not(:disabled)');
  await until(async()=> (await read()).B7.value === before.B7.value,'undo restores the authored multi-run source');
  assert.deepEqual((await read()).B7.richText,before.B7.richText);
  await hit('redo the full rich text edit','.office-quick-actions button[aria-label="重做"]:not(:disabled)');
  await until(editedRich,'redo retains the changed text and both run formats');
  await shot('xlsx-visual-107-edited-rich-text-runs');

  await pressEnter(nameBox,'B12');
  await pressEnter(formula,'99');
  await until(()=>evaluate(`${ui(td('B12'))}?.textContent.trim() === '99'`),'native value edit committed');
  await saveDocument();
  const saved = unzipSync(readFileSync(file));
  // B7 was the only reference to the original two-run shared string.
  // Editing it creates inline rich text. The SST entry stays intact, but
  // retaining count="1" here would leave a phantom reference.
  const sstXml = pkg=>strFromU8(pkg['xl/sharedStrings.xml']).replace(/^<\?xml[^>]*>\s*/u,'').replace(/ \/>/gu,'/>');
  assert.match(sstXml(original),/\bcount="1" uniqueCount="1"/u);
  assert.equal(sstXml(saved),sstXml(original).replace('count="1"','count="0"'));
  for (const path of ['xl/richData/rdrichvalue.xml','xl/richData/richValueRel.xml',
    'xl/richData/_rels/richValueRel.xml.rels','xl/media/gauge.png','xl/worksheets/_rels/sheet1.xml.rels']) {
    assert.deepEqual(saved[path],original[path],path);
  }
  const source = strFromU8(saved['xl/worksheets/sheet1.xml']);
  assert.match(source,/<x:c\b[^>]*r="B7"[^>]*t="inlineStr"[^>]*><x:is>/u);
  assert.doesNotMatch(source,/<x:c\b[^>]*t="s"/u);
  assert.match(source,/<x:c\b[^>]*r="B2"[^>]*t="d"[^>]*><x:v>2026-12-02T07:15:00Z<\/x:v>/u);
  assert.match(source,/<x:rPh\b[^>]*sb="0"[^>]*eb="2"/u);
  await reopenSavedOffice(scenario,grid);
  await paintedValues(richValue);
  const reopened = await read();
  for (const ref of ['B2','B3','B4','B8','B9','B10','B11']) {
    for (const field of ['value','temporal','richText','hyperlink','cellImage']) assert.deepEqual(reopened[ref][field],before[ref][field]);
  }
  assert.deepEqual(reopened.B7.richText.runs.map(run=>run.text),richRuns);
  assert.deepEqual(reopened.B7.richText.runs.map(run=>run.style),runStyles);
  assert.equal(reopened.B12.value,'99');
  await shot('xlsx-45-native-values-reopened');
  if (savedChecklistSamples) copyFileSync(file,join(savedChecklistSamples,'xlsx45-value-types-reopened.xlsx'));
  passed('XLSX-P095','XLSX-P096','XLSX-P097','XLSX-P103','XLSX-P104','XLSX-P105','XLSX-P114','XLSX-P115','XLSX-P116');
  await toggleMax(false);
  await resize(1280,900);
}
