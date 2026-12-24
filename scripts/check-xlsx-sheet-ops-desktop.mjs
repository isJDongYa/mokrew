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

const fixture='xlsx-85-native-sheet-operations.xlsx';
export const xlsxSheetOpsFixtures=[fixture];
const source='workbook:sheet:1';
const summary='workbook:sheet:2';
const initial='Station values';
const renamed="Station gate's values";
const grid='.worksheet-grid:not([hidden])';
const names='.worksheet-formula-editing > input:first-child';
const tab=name=>'.worksheet-tab[aria-label='+JSON.stringify(name)+']';
const cell=ref=>grid+' td[data-cell='+JSON.stringify(ref)+']';
const command=title=>'.document-ribbon button[aria-label='+JSON.stringify(title)+']';
const item=title=>'[role="menuitem"][aria-label='+JSON.stringify(title)+']';
const outline=title=>grid+' .worksheet-outline-control[aria-label='+JSON.stringify(title)+']';
const form='.form-popover';

export async function checkXlsxSheetOps({openOffice,reopenSavedOffice,saveDocument,activeDocument,evaluate,until,shot,hit,resize,call,
  project,savedChecklistSamples,host,pressEnter,mouseClick,ui,passed}) {
  const wait=(selector,caption)=>until(()=>evaluate('Boolean('+ui(selector)+')'),caption);
  const present=(ref,value)=>until(()=>evaluate(ui(cell(ref))+'?.textContent.trim() === '+JSON.stringify(value)),ref+' renders '+value);
  const snapshot=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'})).content.workbook;
  const sourceView=async()=> (await snapshot()).sheets.find(sheet=>sheet.id===source);
  const gridSource=async sheet=>{
    const result=await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'grid',sheet,
      rowStart:1,columnStart:1,rowCount:14,columnCount:8});
    return Object.fromEntries(result.content.rows.flatMap(row=>row.cells.map(item=>[item.ref,item])));
  };
  const isActive=name=>wait(tab(name)+'[aria-selected="true"]', name+' is the active worksheet');
  async function showSheet(name) {
    await wait(tab(name),name+' tab is rendered');
    await mouseClick(tab(name));
    await isActive(name);
  }
  async function select(ref) {
    await until(()=>evaluate(`new Promise(resolve=>{
      const selector=${JSON.stringify(names)};
      const entry=document.querySelector(selector);
      requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(entry?.isConnected
        && entry===document.querySelector(selector) && entry.getBoundingClientRect().width>0)));
    })`),'the editable name box is attached and laid out');
    await pressEnter(names,ref);
    await wait(cell(ref.split(':')[0])+'.worksheet-active-cell','selected worksheet range '+ref);
    await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))');
  }
  async function openContext(name) {
    const selector=tab(name);
    await wait(selector,name+' tab available for menu');
    const point=await evaluate(`(() => {
      const rect=${ui(selector)}.getBoundingClientRect();
      return {x:rect.left+rect.width/2,y:rect.top+rect.height/2};
    })()`);
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...point,button:'right',buttons:2,clickCount:1});
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',...point,button:'right',clickCount:1});
    await wait(item('工作表标签颜色'),'tab context menu is attached');
  }
  async function fillForm(value, label) {
    const control=form+' input:not([type=hidden])'+(label ? '[aria-label='+JSON.stringify(label)+']' : '');
    await wait(control,'worksheet command form is ready');
    await evaluate(`(() => {
      const element=${ui(control)};
      element.value=${JSON.stringify(value)};
      element.dispatchEvent(new Event('input',{bubbles:true}));
    })()`);
    await clickReady(form+' button[type=submit]:not(:disabled)','submit worksheet command');
    await until(()=>evaluate('!'+ui(form)),'worksheet command form closes after the native edit');
  }
  async function clickReady(selector,caption) {
    await until(()=>evaluate(`new Promise(resolve=>{
      const selector=${JSON.stringify(selector)};
      const entry=document.querySelector(selector);
      requestAnimationFrame(()=>requestAnimationFrame(()=>{
        if (!entry?.isConnected || entry!==document.querySelector(selector)
            || entry.closest('.menu')?.getAnimations().some(animation=>animation.playState==='running')) {
          resolve(false);
          return;
        }
        const bounds=entry.getBoundingClientRect();
        const target=document.elementFromPoint(bounds.left+bounds.width/2,bounds.top+bounds.height/2);
        resolve(!!target && entry.contains(target));
      }));
    })`),caption+' is displayed and receives pointer input');
    await mouseClick(selector);
  }
  async function menu(caption,option) {
    await clickReady(command(caption),caption+' tool');
    await clickReady(item(option),option+' menu item');
  }
  async function startGroup() {
    const group='.office-tool-group[aria-label="分组"]';
    const mode=await evaluate(ui(group)+'.closest(".office-group-slot").dataset.officeGroup');
    if (mode==='hidden') {
      await clickReady('.office-group-overflow','显示更多分组');
      await clickReady(item('分组'),'分组');
    }
    if (mode==='compact') await clickReady('.office-group-trigger[aria-label="分组"]','分组');
    await clickReady(group+' button[aria-label="创建组"]','创建组');
  }
  async function groupToggle(caption,axis,collapsed) {
    // Reopening a saved file briefly renders read-only headers before edit mode.
    await clickReady(outline(caption)+':not(:disabled)',caption+' on the editable worksheet headers');
    await until(async()=> (await sourceView()).outlineGroups.some(group=>group.axis===axis && group.collapsed===collapsed),
      axis+' native outline state '+collapsed);
  }
  const drawing=grid+' .worksheet-drawing img';
  const graph=()=>until(()=>evaluate(ui(drawing)+'?.complete && '+ui(drawing)+'?.naturalWidth > 0'),'worksheet anchored image renders');

  await resize(1720,1000);
  await openOffice(fixture,grid);
  await present('A5','Pine');
  await graph();
  await hit('enter worksheet edit mode','.document-mode[aria-label="编辑"]');
  await wait(names,'editable worksheet tools have mounted');
  await openContext(initial);await clickReady(item('新建工作表'),'name the new worksheet');
  await fillForm('Daily notes');
  await wait(tab('Daily notes'),'new native worksheet tab appears');

  const tabPoint = (name,offset=.5) => evaluate('(() => {const box='+ui(tab(name))
    +'.getBoundingClientRect();return {x:box.left+box.width*'+offset+',y:box.top+box.height/2};})()');
  const labelPoint = await tabPoint(initial);
  for (const clicks of [1,2]) {
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...labelPoint,button:'left',buttons:1,clickCount:clicks});
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',...labelPoint,button:'left',clickCount:clicks});
  }
  const inlineName = '.worksheet-tab-name';
  await wait(inlineName,'double-click edits the worksheet label in place');
  await pressEnter(inlineName,'Station readings');
  await wait(tab('Station readings'),'inline rename updates the workbook label');
  assert.equal((await gridSource(summary)).A2.formula,"'Station readings'!B5");
  await openContext('Station readings');
  await clickReady(item('重命名'),'rename worksheet menu item');
  await fillForm(renamed);
  await wait(tab(renamed),'renamed worksheet tab appears');
  assert.equal((await gridSource(summary)).A2.formula,"'Station gate''s values'!B5");
  await openContext(renamed);
  await clickReady(item('复制工作表'),'copy worksheet menu item');
  await fillForm('Intake snapshot');
  await wait(tab('Intake snapshot'),'duplicated worksheet tab appears');
  await showSheet('Intake snapshot');
  await present('A5','Pine');
  await graph();
  const copy=(await snapshot()).sheets.find(sheet=>sheet.name==='Intake snapshot');
  assert.equal((await gridSource(copy.id)).H2.formula,'SUM(ValveReadings_2[Flow])');

  await showSheet(renamed);
  const sourceTab = await tabPoint(renamed);
  const afterSummary = await tabPoint('Linked summary',.9);
  await call('Input.dispatchMouseEvent',{type:'mousePressed',...sourceTab,button:'left',buttons:1,clickCount:1});
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...afterSummary,button:'left',buttons:1});
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',...afterSummary,button:'left',clickCount:1});
  await until(async()=>(await snapshot()).sheets[0].name==='Linked summary','worksheet tab order changed on the native model');
  await until(()=>evaluate(`Array.from(document.querySelectorAll('.worksheet-tabs .worksheet-tab'))
    .map(tab=>tab.getAttribute('aria-label')).slice(0,2).join('|') === ${JSON.stringify('Linked summary|' + renamed)}`),
    'the tab strip has painted the new worksheet order');
  await isActive(renamed);
  await openContext(renamed);
  await clickReady(item('工作表标签颜色'),'worksheet tab color menu item');
  await clickReady('.sheet-tab-palette button[aria-label="其他颜色…"]','choose custom tab color');
  await fillForm('#087f77','标签颜色');
  await until(async()=>(await sourceView()).tabColorRgb?.toUpperCase()==='FF087F77','worksheet tab color is set in the native model');
  await until(()=>evaluate(ui(tab(renamed))+'?.style.getPropertyValue("--sheet-tab-color").toLowerCase()==="#087f77"'),
    'native tab color is painted');
  await openContext('Retired');
  await clickReady(item('删除工作表'),'delete worksheet menu item');
  await clickReady('.sheet-tab-dialog[open] button[aria-label="删除"]','confirm removing the worksheet');
  await until(()=>evaluate('!'+ui(tab('Retired'))),'deleted worksheet tab disappears');
  assert.equal((await gridSource(summary)).B2.formula,'#REF!');
  assert.equal((await gridSource(summary)).B2.value,'#REF!');
  await showSheet(renamed);

  await select('A3');
  await menu('插入与删除','插入行');
  await present('A4','Oak');
  assert.equal((await sourceView()).drawings[0].anchor.from.row,4);
  assert.equal((await gridSource(summary)).A2.formula,"'Station gate''s values'!B6");
  await select('B2');
  await menu('插入与删除','插入列');
  await present('B2','Column2');
  await present('C2','Flow');
  assert.equal((await sourceView()).drawings[0].anchor.from.column,7);
  assert.equal((await gridSource(summary)).A2.formula,"'Station gate''s values'!C6");
  await graph();
  await shot('xlsx-85-native-table-grid-expansion-and-anchor');
  await select('A6');
  await menu('插入与删除','删除行');
  await present('A6','Maple');
  assert.equal((await gridSource(summary)).A2.value,'#REF!');
  await select('B2');
  await menu('插入与删除','删除列');
  await present('B2','Flow');
  assert.equal((await sourceView()).drawings[0].anchor.from.column,6);

  await mouseClick('.document-ribbon [role=tab][aria-label="数据"]');
  await select('A3:A4');
  await startGroup();
  await clickReady('.sheet-outline-dialog [aria-label="确定"]','创建行组');
  await groupToggle('折叠行组 3:4','row',true);
  await until(()=>evaluate('!'+ui(cell('A4'))),'collapsing rows hides their cells from the grid');
  await select('C2:D2');
  await startGroup();
  await clickReady('.sheet-outline-dialog [aria-label="列"]','按列分组');
  await clickReady('.sheet-outline-dialog [aria-label="确定"]','创建列组');
  await groupToggle('折叠列组 C:D','column',true);
  await until(()=>evaluate('!'+ui(cell('D2'))),'collapsing columns hides their cells from the grid');
  await shot('xlsx-85-native-collapsed-row-column-controls');
  await saveDocument();
  const saved=join(project,fixture);
  const parts=unzipSync(readFileSync(saved));
  assert.match(Buffer.from(parts['xl/tables/table1.xml']).toString(),/ref="A2:C7"/u);
  assert.match(Buffer.from(parts['xl/drawings/drawing1.xml']).toString(),/<(?:\w+:)?row>3<\/(?:\w+:)?row>/u);
  assert.match(Buffer.from(parts['xl/worksheets/sheet1.xml']).toString(),/outlineLevel="1"/u);
  await reopenSavedOffice(fixture,grid);
  await showSheet(renamed);
  assert.deepEqual((await snapshot()).sheets.map(sheet=>sheet.name),['Linked summary',renamed,'Daily notes','Intake snapshot']);
  assert.deepEqual((await sourceView()).outlineGroups.map(group=>[group.axis,group.collapsed]),[['row',true],['column',true]]);
  assert.equal((await gridSource(summary)).A2.value,'#REF!');
  assert.equal((await gridSource(summary)).B2.value,'#REF!');
  if(savedChecklistSamples) copyFileSync(saved,join(savedChecklistSamples,'xlsx85-native-sheet-operations-reopened.xlsx'));

  await hit('enter worksheet mode to expand retained groups','.document-mode[aria-label="编辑"]');
  await groupToggle('展开行组 3:4','row',false);
  await present('A4','Oak');
  await groupToggle('展开列组 C:D','column',false);
  await present('D2','Review');
  await shot('xlsx-85-native-expanded-row-column-controls');
  await saveDocument();
  await reopenSavedOffice(fixture,grid);
  await showSheet(renamed);
  await present('A4','Oak');
  await present('D2','Review');
  if(savedChecklistSamples) copyFileSync(saved,join(savedChecklistSamples,'xlsx85-native-sheet-groups-expanded-reopened.xlsx'));
  passed('XLSX-E108','XLSX-E109','XLSX-E110','XLSX-E112','XLSX-E113','XLSX-E114','XLSX-E117','XLSX-E118',
    'XLSX-E119','XLSX-E120','XLSX-E129','XLSX-E130','XLSX-E131','XLSX-E132','XLSX-E138','XLSX-E139','XLSX-E140');
}
