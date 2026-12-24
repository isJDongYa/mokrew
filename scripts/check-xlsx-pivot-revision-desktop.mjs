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
import { copyFileSync,mkdirSync,readFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';
import { sharedPivotFixture, sharedPivotFixtureParts } from './xlsx-pivot-revision-cases.mjs';

const file=sharedPivotFixture;
const grid='.worksheet-grid';
const port='Port summary';
const shift='Shift summary';
const source='Source data';
const popup='.sheet-pivot-fields[role=dialog]';
const filter='.sheet-pivot-field-filter[role=dialog]';
const name='.worksheet-formula-editing > input:first-child';
const formula='.worksheet-formula-editing > .worksheet-formula-input';
export const xlsxPivotRevisionFixtures=[file];

export async function checkXlsxPivotRevision(context){
  const {openOffice,reopenSavedOffice,hit,until,gridValue,ui,evaluate,shot,saveDocument,project,
    savedChecklistSamples,passed,resize,toggleMax,pressEnter,valueOf,tree,mouseClick,mousePoint,call,cdpEvent}=context;
  const filePath=join(project,file);
  const sourceBytes=readFileSync(filePath);
  const before=unzipSync(sourceBytes);
  const {createXlsxDocumentSession}=await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')).href);
  const original=createXlsxDocumentSession(filePath,sourceBytes);
  const parts=sharedPivotFixtureParts(original.ast());
  original.close();
  const contains=(selector,text)=>until(()=>evaluate(ui(selector)+'?.textContent.includes('+JSON.stringify(text)+')'),'show '+text);
  const enabled=(selector,value)=>until(()=>evaluate(ui(selector)+'?.value === '+JSON.stringify(value)),'field selection '+value);
  const select=async address=>{
    await until(()=>evaluate('Boolean('+ui(name)+' && '+ui(formula)+')'),'enable worksheet selection controls');
    await pressEnter(name,address);
    await until(()=>evaluate(ui('td.worksheet-active-cell')+'?.dataset.cell === '+JSON.stringify(address)),'select '+address);
    await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))');
  };
  const edit=async()=>{
    const mode='.document-mode';
    if(!await evaluate(ui(mode)+'?.getAttribute("aria-pressed")==="true"'))
      await hit('show workbook editing tools',mode+'[aria-label="编辑"]');
    await until(()=>evaluate('Boolean('+ui(name)+' && '+ui(formula)+')'),'workbook editing tools ready');
  };
  const history=label=>hit(label,'.office-quick-actions button[aria-label='+JSON.stringify(label)+']:not(:disabled)');
  async function layout(){
    await select('A3');
    await hit('show Insert ribbon commands','[role=tab][aria-label="插入"]');
    await hit('open active native PivotTable field panel','button[aria-label="透视字段布局"]:not(:disabled)');
    await contains(popup+' [role=status]','6 条缓存记录 · 2 份共享报表');
  }
  async function drag(index,axis){
    const field=popup+' [data-pivot-field='+JSON.stringify(String(index))+']';
    const drop=popup+' [data-pivot-axis='+JSON.stringify(axis)+']';
    assert.equal(await evaluate('document.querySelectorAll('+JSON.stringify(popup)+').length'),1);
    assert.equal(await evaluate('Boolean('+ui(popup)+'.closest(".overlay-layer"))'),true);
    const from=await mousePoint(field);
    const to=await until(()=>evaluate(`(() => {
      const zone=${ui(drop)};
      for(const target of [...zone.children,zone]){
        const box=target.getBoundingClientRect(), x=box.x+box.width/2, y=box.y+box.height/2;
        if(zone.contains(document.elementFromPoint(x,y))) return {x,y};
      }
    })()`),'a visible part of the '+axis+' field slot accepts the pointer');
    let data;
    await call('Input.setInterceptDrags',{enabled:true});
    try {
      await call('Input.dispatchMouseEvent',{type:'mouseMoved',...from});
      await call('Input.dispatchMouseEvent',{type:'mousePressed',...from,button:'left',buttons:1,clickCount:1});
      const [drag]=await Promise.all([cdpEvent('Input.dragIntercepted'),
        call('Input.dispatchMouseEvent',{type:'mouseMoved',x:from.x,y:from.y+12,button:'left',buttons:1})]);
      data=drag.data;
      assert.ok(data.items.some(item=>item.mimeType==='text/x-mokrew-pivot-field'&&item.data===String(index)));
      for(const type of ['dragEnter','dragOver']) await call('Input.dispatchDragEvent',{type,...to,data});
      await until(()=>evaluate(`(() => {
        const zone=${ui(drop+'[data-drop-target]')};
        return zone && getComputedStyle(zone).boxShadow!=='none';
      })()`),'the real drag displays the insertion line on the '+axis+' slot');
      await call('Input.dispatchDragEvent',{type:'drop',...to,data});
      data=undefined;
    } finally {
      if(data)await call('Input.dispatchDragEvent',{type:'dragCancel',...to,data});
      await call('Input.dispatchMouseEvent',{type:'mouseReleased',...to,button:'left',clickCount:1});
      await call('Input.setInterceptDrags',{enabled:false});
    }
    await enabled(drop+' select',String(index));
  }
  async function apply(caption){
    await hit(caption,popup+' button[aria-label='+JSON.stringify(caption)+']:not(:disabled)');
    await until(async()=>{
      if(!await evaluate('Boolean('+ui(popup)+')'))return true;
      const message=await evaluate(ui(popup+' [role=status]')+'?.textContent');
      assert.ok(message?.includes('份共享报表'),message);
      return false;
    },'the native pivot command commits');
  }

  await resize(1536,960);
  await openOffice(file,grid);
  await gridValue(port,'A1','SHARED PIVOT — PORT SUMMARY');
  await gridValue(port,'B6','210');
  await gridValue(shift,'B6','210');
  await gridValue(port,'A4','North');
  await edit();
  await select('A1');
  await hit('show Insert ribbon outside the report','[role=tab][aria-label="插入"]');
  await until(()=>evaluate(ui('button[aria-label="透视字段筛选"]')+'?.disabled === true'),'ordinary cells have no pivot filter command');
  await select('A3');
  await hit('open the analysis context','[role=tab][aria-label="透视表分析"]');
  await hit('open the docked field list','button[aria-label="字段列表"]:not(:disabled)');
  const side='.sheet-pivot-dock';
  await contains(side+' [role=status]','6 条缓存记录');
  assert.equal(await evaluate(ui(side)+'.getAttribute("role")'), 'region');
  assert.equal(await evaluate('document.querySelectorAll('+JSON.stringify(popup)+').length'),0);
  await evaluate('(()=>{const q='+ui(side+' input[aria-label="搜索字段"]')+'; q.value="Port";q.dispatchEvent(new Event("input",{bubbles:true}))})()');
  await until(()=>evaluate('document.querySelectorAll(".sheet-pivot-dock [data-pivot-field]:not([hidden])").length===1'),
    'only the matching source field stays visible');
  await select('B4');
  await contains(side,'Port');
  await shot('L112-pivot-fields');
  await select('A1');
  await until(()=>evaluate('!'+ui(side)),'the dock closes outside the report');
  passed('XLSX-L-111','XLSX-L-112','XLSX-L-113');
  await layout();
  await valueOf(popup+' [data-pivot-axis="row"] select','');
  await contains(popup,'请保留行字段和值字段。');
  assert.equal(await evaluate(ui(popup+' button[aria-label="应用透视字段"]')+'?.disabled'),true);
  await drag(1,'row');
  await drag(2,'column');
  await valueOf(popup+' select[aria-label="值汇总方式"]','average');
  await enabled(popup+' select[aria-label="值汇总方式"]','average');
  await shot('checklist-xlsx-117-drag-row-and-column-fields');
  await apply('应用透视字段');
  for(const [cell,value] of [['A3','Average of Amount'],['A4','Zone'],['B4','Dawn'],['C4','Dusk'],['A5','Gate 1'],['D7','35']])
    await gridValue(port,cell,value);
  await history('撤销');
  await gridValue(port,'A4','North');
  await gridValue(port,'B6','210');
  await history('重做');
  await gridValue(port,'D7','35');
  await shot('checklist-xlsx-117-authored-pivot-axes-repainted');
  await gridValue(source,'D2','10');
  await select('D2');
  await pressEnter(formula,'70');
  await gridValue(source,'D2','70');
  await gridValue(port,'D7','35');
  await gridValue(shift,'B6','210');
  await gridValue(port,'A3','Average of Amount');
  await layout();
  await apply('刷新共享缓存');
  await gridValue(port,'B5','70');
  await gridValue(port,'D5','50');
  await gridValue(port,'D7','45');
  await shot('checklist-xlsx-117-first-shared-report-refreshed');
  await gridValue(shift,'B4','110');
  await gridValue(shift,'B6','270');
  await shot('checklist-xlsx-117-second-shared-report-refreshed');
  await saveDocument();

  const saved=unzipSync(readFileSync(filePath));
  const text=part=>Buffer.from(saved[part]).toString();
  for(const part of ['[Content_Types].xml','xl/styles.xml',...Object.keys(before).filter(name=>name.endsWith('.rels'))])
    assert.deepEqual(saved[part],before[part],part);
  assert.match(text(parts.port),/cacheId="1"[\s\S]*<field x="1"\/>[\s\S]*<field x="2"\/>[\s\S]*subtotal="average"/u);
  assert.match(text(parts.shift),/cacheId="1"[\s\S]*subtotal="sum"/u);
  assert.match(text(parts.records),/count="6"/u);
  await reopenSavedOffice(file,grid);
  await gridValue(port,'D7','45');
  await gridValue(shift,'B6','270');
  await gridValue(port,'A12','Retain this unrelated report note');
  await edit();
  await layout();
  await enabled(popup+' [data-pivot-axis="row"] select','1');
  await enabled(popup+' [data-pivot-axis="column"] select','2');
  await enabled(popup+' select[aria-label="值汇总方式"]','average');
  await shot('checklist-xlsx-117-native-pivot-refresh-saved-reopened');
  await hit('close the reopened field panel',popup+' button[aria-label="关闭"]');
  if(savedChecklistSamples){
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(filePath,join(savedChecklistSamples,'xlsx-117-desktop-shared-pivot-reopened.xlsx'));
  }
  const chooseFilter=async()=>{
    await select('A3');
    await hit('show pivot field commands','[role=tab][aria-label="插入"]');
    await hit('open the selected PivotTable field filter','button[aria-label="透视字段筛选"]:not(:disabled)');
    await contains(filter+' [role=status]','PortTotals');
  };
  const member=label=>filter+' input[aria-label='+JSON.stringify(label)+']';
  const physicalClick=async selector=>{
    await until(()=>evaluate(`(() => {
      const control=${ui(selector)};
      if(!control)return false;
      const box=control.getBoundingClientRect();
      return control.contains(document.elementFromPoint(box.x+box.width/2,box.y+box.height/2));
    })()`),'the visible pivot control '+selector+' is ready for a pointer click');
    await mouseClick(selector);
  };
  const memberState=(label,checked)=>until(()=>evaluate(ui(member(label))+'?.checked === '+checked),
    label+(checked?' is selected':' is excluded'));
  const chooseColumn=()=>valueOf(filter+' select[aria-label="字段"]','2');
  const applyFilter=async()=>{
    await physicalClick(filter+' button[aria-label="应用筛选"]:not(:disabled)');
    await until(()=>evaluate('!'+ui(filter)),'the native field filter commits');
  };
  const filtered=async()=>{
    for(const [cell,value] of [['B4','Dawn'],['A5','Gate 1'],['B5','70'],['A6','Grand Total'],['C6','70']])
      await gridValue(port,cell,value);
    await gridValue(shift,'B6','270');
  };
  await chooseFilter();
  await memberState('Gate 2',true);
  await physicalClick(member('Gate 2'));
  await physicalClick(member('Gate 1'));
  await contains(filter+' [role=status]','至少保留一个成员');
  assert.equal(await evaluate(ui(filter+' button[aria-label="应用筛选"]')+'?.disabled'),true);
  await physicalClick(member('Gate 1'));
  await chooseColumn();
  await memberState('Dusk',true);
  await physicalClick(member('Dusk'));
  await shot('xlsx-visual-099-pivot-member-filter-preview');
  await applyFilter();
  await filtered();
  await history('撤销');
  await gridValue(port,'D7','45');
  await history('重做');
  await filtered();
  await saveDocument();
  const narrowed=unzipSync(readFileSync(filePath));
  for(const part of [parts.cache,parts.records,parts.shift,'xl/styles.xml'])
    assert.deepEqual(narrowed[part],saved[part],part);
  const filteredSession=createXlsxDocumentSession(filePath,readFileSync(filePath));
  const report=filteredSession.ast().workbook.advancedData.pivotTables.find(item=>item.name==='PortTotals');
  assert.equal(report.location.reference,'A3:C6');
  assert.deepEqual(report.fields[1].items.filter(item=>item.hidden).map(item=>item.cacheIndex),[1]);
  assert.deepEqual(report.fields[2].items.filter(item=>item.hidden).map(item=>item.cacheIndex),[1]);
  filteredSession.close();
  await reopenSavedOffice(file,grid);
  await filtered();
  await gridValue(port,'A12','Retain this unrelated report note');
  await edit();
  await chooseFilter();
  await memberState('Gate 2',false);
  await chooseColumn();
  await memberState('Dusk',false);
  await shot('xlsx-visual-099-pivot-filter-saved-reopened');
  if(savedChecklistSamples) copyFileSync(filePath,join(savedChecklistSamples,'xlsx-visual-099-pivot-field-filter-reopened.xlsx'));
  await physicalClick(filter+' button[aria-label="清除此字段筛选"]');
  await applyFilter();
  await gridValue(port,'D6','50');
  await chooseFilter();
  await memberState('Gate 2',false);
  await physicalClick(filter+' button[aria-label="清除此字段筛选"]');
  await applyFilter();
  await gridValue(port,'D7','45');
  await layout();
  await hit('show label order controls',popup+' details summary');
  for (const axis of ['行','列']) {
    const order=popup+' select[aria-label="'+axis+'标签排序"]';
    await valueOf(order,'descending');
    await enabled(order,'descending');
  }
  await apply('应用透视字段');
  const descending=async()=>{
    for(const [cell,value] of [['B4','Dusk'],['C4','Dawn'],['A5','Gate 2'],['A6','Gate 1'],['B5','40'],['C6','70'],['D7','45']])
      await gridValue(port,cell,value);
    await gridValue(shift,'B6','270');
    await gridValue(port,'A5','Gate 2');
  };
  await descending();
  await saveDocument();
  await reopenSavedOffice(file,grid);
  await descending();
  await shot('C090-sorted-pivot-reopened');
  console.log('C-090: descending labels on both axes, matching values, grand total and independent peer after reopen.');
  console.log('XLSX-099: physical field drag and insertion line, disabled axes, two native field filters, undo/redo and reopen. The shared cache and the other report are unchanged by the local filters.');
  await toggleMax(false);
  passed('XLSX-E210','XLSX-E211','XLSX-E212','XLSX-E214','XLSX-E521');
}
