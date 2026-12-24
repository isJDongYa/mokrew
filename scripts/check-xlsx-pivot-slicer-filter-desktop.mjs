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
import { pivotPointer } from './check-xlsx-pivot-hierarchy-desktop.mjs';
import assert from 'node:assert/strict';
import { copyFileSync,mkdirSync,readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const workbook='xlsx-121-harbor-pivot-linked-filter.xlsx';
const grid='.worksheet-grid';
const dialog='.sheet-pivot-slicer-editor[role=dialog]';
const slicer='[data-drawing-kind="slicer"] .worksheet-slicer';
const name='.worksheet-formula-editing > input:first-child';
const sheet='Port summary';
const cache='xl/slicerCaches/mokrewFilter1.xml';
const pivot='xl/pivotTables/echoInkPivot1.xml';
export const xlsxPivotSlicerFilterFixtures=[workbook];

export async function checkXlsxPivotSlicerFilter(context){
  const {openOffice,reopenSavedOffice,hit,until,gridValue,ui,evaluate,shot,saveDocument,project,
    savedChecklistSamples,passed,resize,toggleMax,pressEnter,valueOf,activeDocument,host,call,mouseClick,mousePoint}=context;
  const target=join(project,workbook);
  const exists=(selector,expected)=>until(()=>evaluate('Boolean('+ui(selector)+')'),expected);
  const text=(selector,expected)=>until(()=>evaluate(ui(selector)+'?.textContent.includes('+JSON.stringify(expected)+')'),'show '+expected);
  const choice=index=>slicer+' [role=option][data-slicer-item='+JSON.stringify(String(index))+']';
  async function selected(index,expected){
    await until(()=>evaluate(ui(choice(index))+'?.getAttribute("aria-selected") === '+JSON.stringify(String(expected))),
      'paint slicer selection '+index+'='+expected);
  }

  await resize(1536,960);
  await openOffice(workbook,grid);
  await gridValue(sheet,'B6','210');
  await hit('show worksheet edit mode','.document-mode[aria-label="编辑"]');
  await exists(name,'the native name box appears');
  await pressEnter(name,'A3');
  await until(()=>evaluate(ui('td.worksheet-active-cell')+'?.dataset.cell === "A3"'),'select the native pivot');
  await hit('select the Insert ribbon','[role=tab][aria-label="插入"]');
  await hit('open native slicer insertion','button[aria-label="插入透视表切片器"]:not(:disabled)');
  await text(dialog+' [role=status]','PortTotals');
  await hit('choose Port',dialog+' input[aria-label="Port"]');
  await hit('customize location and caption',dialog+' details summary');
  await valueOf(dialog+' input[aria-label="锚定单元格"]','D3');
  await valueOf(dialog+' input[aria-label="切片器标题"]','Harbor location');
  await hit('insert the chosen PivotTable slicer',dialog+' button.primary-button:not(:disabled)');
  await until(()=>evaluate('!'+ui(dialog)),'the native slicer appears');
  await exists(slicer+' [role=listbox][aria-readonly="false"]','native slicer choices are interactive in edit mode');
  await selected(0,true);
  await selected(1,true);
  await saveDocument();
  const inserted=unzipSync(readFileSync(target));

  await hit('filter the bound report to North',choice(0));
  await selected(0,true);
  await selected(1,false);
  await gridValue(sheet,'A4','North');
  await gridValue(sheet,'A5','Grand Total');
  await gridValue(sheet,'B5','80');
  await shot('checklist-xlsx-121-slicer-filter-north');
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const multi=slicer+' button[aria-label="切片器多选"]';
  const single=await status();
  await mouseClick(multi);
  assert.equal(await evaluate(ui(multi)+'?.getAttribute("aria-pressed")'),'true');
  assert.equal((await status()).revision,single.revision);
  await mouseClick(choice(1));
  await selected(0,true);
  await selected(1,true);
  await gridValue(sheet,'B6','210');
  await mouseClick(multi);
  await mouseClick(choice(0));
  await gridValue(sheet,'B5','80');
  const anchor=async()=>{
    const {content}=await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'});
    return content.workbook.sheets.find(item=>item.name===sheet).drawings.find(drawing=>drawing.slicer?.caption==='Harbor location').anchor;
  };
  const base=await anchor(),from=await mousePoint(slicer+' .worksheet-slicer-caption'),to={x:from.x+37,y:from.y+22};
  await call('Input.dispatchMouseEvent',{type:'mousePressed',...from,button:'left',buttons:1,clickCount:1});
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...to,button:'left',buttons:1});
  await exists('.worksheet-drawing[data-drawing-kind=slicer][data-drawing-drag=move]','dragging the outer caption moves only the widget frame');
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',...to,button:'left',clickCount:1});
  await until(async()=>JSON.stringify(await anchor())!==JSON.stringify(base),'the actual native slicer anchor changes');
  const moved=await anchor();
  await selected(0,true);
  await selected(1,false);
  await gridValue(sheet,'B5','80');
  const history=label=>hit(label,'.office-quick-actions button[aria-label='+JSON.stringify(label)+']:not(:disabled)');
  await history('撤销');
  await until(async()=>JSON.stringify(await anchor())===JSON.stringify(base),'undo restores the original slicer frame');
  await history('重做');
  await until(async()=>JSON.stringify(await anchor())===JSON.stringify(moved),'redo restores the moved slicer frame');
  await gridValue(sheet,'B5','80');
  await saveDocument();
  const original=unzipSync(readFileSync(target));
  assert.ok(Object.keys(original).some(part=>part.startsWith('xl/drawings/') && inserted[part] &&
    !Buffer.from(original[part]).equals(inserted[part])));
  await hit('clear the native slicer filter',slicer+' button[aria-label="清除切片筛选"]');
  await selected(1,true);
  await gridValue(sheet,'B6','210');
  await hit('filter the bound report to South',choice(1));
  await selected(0,false);
  await selected(1,true);
  assert.deepEqual(await anchor(),moved);
  await gridValue(sheet,'A4','South');
  await gridValue(sheet,'A5','Grand Total');
  await gridValue(sheet,'B5','130');
  await shot('checklist-xlsx-121-slicer-filter-south');
  await gridValue('Shift summary','B6','210');
  await gridValue(sheet,'B5','130');
  await saveDocument();

  const saved=unzipSync(readFileSync(target));
  const changed=Object.keys(original).filter(key=>!Buffer.from(original[key]).equals(saved[key])).sort();
  assert.deepEqual(changed,[pivot,cache,'xl/worksheets/sheet2.xml'].sort());
  assert.match(Buffer.from(saved[cache]).toString(),/<x14:i x="0" s="0"\/><x14:i x="1" s="1"\/>/u);
  assert.match(Buffer.from(saved[pivot]).toString(),/<items count="2"><item x="1"\/><item x="0" h="1"\/><\/items>/u);
  await reopenSavedOffice(workbook,grid);
  await gridValue(sheet,'A4','South');
  await gridValue(sheet,'B5','130');
  await exists(slicer+' [role=listbox][aria-readonly="true"]','the saved slicer is read-only after reopening');
  await selected(0,false);
  await selected(1,true);
  await shot('checklist-xlsx-121-native-slicer-filter-reopened');
  if(savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(target,join(savedChecklistSamples,'xlsx-121-desktop-slicer-filter-reopened.xlsx'));
  }
  await hit('edit the reopened slicer report','.document-mode[aria-label="编辑"]');
  await exists(name,'the report name box is available');
  await pressEnter(name,'A3');
  await hit('open the ribbon for pivot fields','[role=tab][aria-label="插入"]');
  await hit('read linked field choices','button[aria-label="透视字段筛选"]:not(:disabled)');
  const panel='.sheet-pivot-field-filter';
  const member=label=>panel+' input[aria-label="'+label+'"]';
  const pointer=pivotPointer(context);
  await until(()=>evaluate(ui(member('North'))+'?.checked===false && '+ui(member('South'))+'?.checked===true'),
    'field choices match the saved South slicer state');
  await pointer(member('North'));
  await pointer(member('South'));
  await pointer(panel+' button[aria-label="应用筛选"]:not(:disabled)');
  await selected(0,true);
  await selected(1,false);
  await gridValue(sheet,'B5','80');
  await saveDocument();
  await reopenSavedOffice(workbook,grid);
  await selected(0,true);
  await selected(1,false);
  await gridValue(sheet,'A4','North');
  await gridValue(sheet,'B5','80');
  if(savedChecklistSamples) copyFileSync(target,join(savedChecklistSamples,'xlsx-099-field-to-slicer.xlsx'));
  console.log('XLSX-099: the field dialog reads South, then writes North 80 to the report and the linked slicer on reopen.');
  await toggleMax(false);
  console.log('XLSX-100: explicit multiselect and clear, independent native slicer frame movement, undo/redo, and saved filter and anchor.');
  passed('XLSX-E216');
}
