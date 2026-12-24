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
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const fixture='xlsx-04-tables-validation-review.xlsx';
export const localFixtures=[fixture];
const grid='.worksheet-grid:not([hidden])';
const names='.worksheet-formula-editing > input:first-child';
const bar='.worksheet-formula-editing > .worksheet-formula-input';
const cell=ref=>grid+' td[data-cell="'+ref+'"]';
const tab=id=>'.document-ribbon [data-office-tab="'+id+'"]';
const tool=label=>'.document-ribbon button[aria-label="'+label+'"]:not(:disabled)';
export async function checkLocalExperience({activeDocument,project,host,evaluate,until,call,openOffice,reopenSavedOffice,saveDocument,ui,shot,hit,
  mouseClick,pressEnter,resize,passed}) {
  const read=selector=>evaluate(ui(selector)+'?.value');
  const exists=selector=>evaluate('Boolean('+ui(selector)+')');
  const wait=selector=>until(()=>exists(selector),selector);
  const frames=()=>evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(()=>r(true))))');
  const key=async(key,windowsVirtualKeyCode,modifiers=0)=>{
    for(const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key,code:key,windowsVirtualKeyCode,modifiers});
    await frames();
  };
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const changed=async(work,printing=false)=>{
    const before=await status();
    await work();
    const after=await until(async()=>{const s=await status();return s.revision!==before.revision && s},'a transactional change')
      .catch(async error=>{throw new Error(error.message+' '+await evaluate(ui('#notice')+'?.textContent'),{cause:error})});
    if(printing)await wait('.worksheet-print:not([hidden]) .sheet-paper');
    else await until(()=>evaluate(ui(grid)+'?.dataset.documentRevision==='+JSON.stringify(String(after.revision))),'repaint latest revision');
    await frames();
    assert.equal(Math.abs(after.cursor-before.cursor),1);
  };
  const select=async ref=>{
    await pressEnter(names,ref);
    await wait(cell(ref.split(':')[0])+'.worksheet-active-cell');
    await frames();
  };
  const fill=async(selector,value)=>{
    await evaluate('(() => {const n='+ui(selector)+';n.focus();n.value='+JSON.stringify(value)+';n.dispatchEvent(new Event("input",{bubbles:true}));n.dispatchEvent(new Event("change",{bubbles:true}))})()');
  };
  const undo=(printing=false)=>changed(()=>hit('undo one operation','.office-quick-actions button[aria-label="撤销"]:not(:disabled)'),printing);
  const edit=async()=>{
    if (!await exists(names)) await hit('edit workbook','.document-mode[aria-label="编辑"]');
    await wait(names);
    await frames();
  };
  await resize(1840,982);
  await openOffice(fixture,grid);
  await edit();
  await hit('Home',tab('home'));
  await select('C5');
  const start=await status();
  await wait('.sheet-ribbon .office-quick-actions .office-quick-print');
  await shot('L002-home');
  for (const [caption,id] of [['字体详细设置','font'],['对齐详细设置','alignment'],['数字详细设置','number']]) {
    await mouseClick(tool(caption));
    await wait('.sheet-cell-format[open] [data-format-tab="'+id+'"][aria-selected=true]');
    await shot('L005-'+id);
    await key('Escape',27);
    assert.equal(await read(names),'C5');
  }
  assert.equal((await status()).revision,start.revision);
  passed('XLSX-L-005');
  await mouseClick(tool('字号'));
  await call('Input.insertText',{text:'12.5'});
  await changed(()=>key('Enter',13));
  const size=()=>evaluate(ui(tool('字号'))+'?.textContent');
  assert.equal(await size(),'12.5');
  await changed(()=>mouseClick(tool('增大字号')));
  assert.equal(await size(),'14');
  await undo();
  assert.equal(await size(),'12.5');
  await undo();
  passed('XLSX-L-009','XLSX-L-010');
  const borderPage='#sheet-cell-format-pane-border';
  const edge=(name,keys=false)=>borderPage+(keys?' .sheet-border-keys':' .sheet-border-diagram')+' [data-edge="'+name+'"]';
  const stroke=side=>evaluate(ui(edge(side))+".style.getPropertyValue('--rule').toLowerCase()");
  const borders=async()=>{
    await pressEnter(names,'H5:I6');
    await frames();
    await mouseClick(tool('字体详细设置'));
    await wait('.sheet-cell-format[open]');
    await hit('go to borders','.sheet-cell-format [data-format-tab=border]');
    await wait(borderPage+' .sheet-border-editor[aria-busy=false]');
    await wait(edge('vertical'));
  };
  await borders();
  await fill(borderPage+' select','double');
  await hit('double outside',borderPage+' [data-preset=outside]');
  await fill(borderPage+' select','dashed');
  await fill(borderPage+' input[type=color]','#c41211');
  await hit('apply bottom edge using its key',edge('bottom',true));
  await hit('draw an inside horizontal edge',edge('horizontal'));
  await hit('draw an inside vertical edge',edge('vertical',true));
  await hit('draw a diagonal',edge('diagonalUp'));
  await wait(edge('diagonalUp',true)+'[aria-pressed=true]');
  await hit('toggle the diagonal off',edge('diagonalUp',true));
  await wait(edge('diagonalUp')+'[aria-pressed=false]');
  await fill(borderPage+' input[type=color]','#08ad33');
  const verifyEdges=async()=>{
    assert.match(await stroke('top'),/double #687785/);
    for (const side of ['bottom','horizontal','vertical']) assert.match(await stroke(side),/dashed #c41211/);
  };
  await verifyEdges();
  await shot('L023-draw');
  await changed(()=>hit('apply perimeter and shared edges','.sheet-cell-format button[type=submit]:not(:disabled)'));
  await borders();
  await verifyEdges();
  await shot('L024-reopen');
  await key('Escape',27);
  await undo();
  await borders();
  await wait(edge('top')+'[aria-pressed=false]');
  await key('Escape',27);
  passed('XLSX-L-023','XLSX-L-024');
  await select('C5');
  await changed(()=>mouseClick(tool('增加小数位')));
  assert.equal(await read(bar),'17.6');
  assert.equal(await evaluate(ui(cell('C5'))+'.textContent.trim()'),'17.60');
  await undo();
  passed('XLSX-L-016');
  const pageBefore=await status();
  const paper='.worksheet-print:not([hidden])';
  await mouseClick('.office-quick-actions button[aria-label="打印预览"]');
  await wait(paper+' .sheet-paper');
  await hit('Page setup while viewing paper',tool('页面设置'));
  const setup='.sheet-page-setup[open]';
  await wait(setup);
  assert.equal(await evaluate('document.querySelectorAll('+JSON.stringify(setup+' [role=tab]')+').length'),4);
  await shot('L131-setup');
  await fill(setup+' [aria-label="方向"]','landscape');
  for(const name of ['页边距','页眉和页脚','工作表']){
    await mouseClick(setup+' button[aria-label="'+name+'"]');
    await frames();
    await shot('L134-'+name);
  }
  await key('Escape',27);
  await wait(paper);
  assert.equal((await status()).revision,pageBefore.revision);
  await hit('page setup again',tool('页面设置'));
  await wait(setup);
  await fill(setup+' [aria-label="方向"]','landscape');
  await changed(()=>mouseClick(setup+' button[type=submit]'),true);
  await wait(paper);
  await shot('L131-landscape');
  await undo(true);
  if (await exists(paper)) await hit('return to the grid','.worksheet-view-switches button:first-child');
  await wait(cell('C5'));
  passed('XLSX-L-131','XLSX-L-134');
  await select('H4');
  const fx='.worksheet-formula .sheet-fx';
  const wizard='.sheet-function-wizard[open]';
  const arg=i=>wizard+' .sheet-function-row:nth-child('+i+') input';
  await mouseClick(fx);
  await wait(wizard+' .sheet-function-search');
  await fill(wizard+' .sheet-function-search','SUMIF');
  await mouseClick(wizard+' button.primary');
  await wait(arg(3));
  await fill(arg(1),'D4:D7');
  await fill(arg(2),'Pending');
  await fill(arg(3),'C4:C7');
  await until(()=>evaluate(ui(wizard+' .sheet-function-result')+'?.textContent.endsWith("35.8")'),'native SUMIF preview');
  await shot('L056-preview');
  await changed(()=>mouseClick(wizard+' button.primary'));
  await select('H4');
  assert.equal(await read(bar),'=SUMIF(D4:D7,"Pending",C4:C7)');
  await mouseClick(fx);
  await wait(arg(3));
  assert.deepEqual(await Promise.all([1,2,3].map(i=>read(arg(i)))),['D4:D7','"Pending"','C4:C7']);
  await shot('L058-reenter');
  await key('Escape',27);
  await undo();
  passed('XLSX-L-053','XLSX-L-055','XLSX-L-056','XLSX-L-058');
  await pressEnter(names,'B3:E7');
  await frames();
  await hit('Insert',tab('insert'));
  const quick='.sheet-chart-options[aria-label="快速插入图表"]';
  await mouseClick(tool('柱形图'));
  await wait(quick+' canvas');
  assert.match(await evaluate(ui(quick+' .sheet-new-series')+'.textContent'),/Reading.*C4:C7/u);
  const beforeChart=await status();
  await shot('L147-chart');
  await mouseClick(quick+' button[aria-label="取消"]');
  assert.equal((await status()).revision,beforeChart.revision);
  await mouseClick(tool('柱形图'));
  await wait(quick+' canvas');
  await until(()=>evaluate(`(()=>{
    const button=${ui(quick+' .primary-button')};
    if(!button||button.disabled)return false;
    const {x,y,width,height}=button.getBoundingClientRect();
    return button.contains(document.elementFromPoint(x+width/2,y+height/2));
  })()`),'chart confirmation is ready for a pointer click');
  await changed(()=>mouseClick(quick+' .primary-button'));
  await wait(grid+' .worksheet-drawing canvas');
  await undo();
  await until(()=>evaluate('!'+ui(grid+' .worksheet-drawing canvas')),'undo removes only the inserted chart');
  passed('XLSX-L-147');
  await select('D5');
  await hit('Data',tab('data'));
  await shot('L081-data');
  const rowValues=()=>evaluate('["A4","B4","C4","D4"].map(ref=>document.querySelector('+
    JSON.stringify(grid+' td[data-cell=')+'+ref+"]")?.textContent.trim())');
  await changed(()=>mouseClick(tool('排序')));
  assert.deepEqual(await rowValues(),['RV-2','Outer Bay','17.6','Pending']);
  await shot('L081-sorted');
  await undo();
  assert.equal((await rowValues())[0],'RV-1');
  passed('XLSX-L-081');
  await select('D5');
  await hit('Table tools',tab('table'));
  await shot('L083-table');
  if (!await exists(cell('D3')+' [data-table-filter]')) {
    await hit('Data',tab('data'));
    await changed(()=>hit('enable the native table filter',tool('自动筛选')));
    await hit('Table tools',tab('table'));
  }
  await wait(cell('D3')+' [data-table-filter]');
  assert.equal(await evaluate('document.querySelectorAll(".worksheet-grid [data-table-filter]").length'),6);
  passed('XLSX-L-072');
  await hit('insert native table slicer',tool('插入表格切片器'));
  const menu='.sheet-table-slicers';
  await wait(menu);
  assert.ok(await exists(menu+' button:disabled'));
  await mouseClick(menu+' input[aria-label="Status"]');
  await wait(menu+' button.primary-button:not(:disabled)');
  await shot('L089-fields');
  await changed(()=>mouseClick(menu+' button.primary-button'));
  const items='.worksheet-slicer-items [role=option]';
  await wait(items);
  assert.deepEqual(await evaluate('Array.from(document.querySelectorAll('+JSON.stringify(items)+'),i=>i.textContent).sort()'),['Pending','Reviewed']);
  await shot('L089-slicer');
  const pending=await evaluate('Array.from(document.querySelectorAll('+JSON.stringify(items)+')).find(i=>i.textContent==="Pending")?.dataset.slicerItem');
  await changed(()=>mouseClick(items+'[data-slicer-item="'+pending+'"]'));
  await wait('.worksheet-filter-summary[data-visible="12"][data-total="18"]');
  await shot('L090-selected');
  await select('D3');
  await wait(cell('D3')+' [data-table-filter][data-filtered=true]');
  await shot('L090-filtered');
  await changed(()=>mouseClick('.worksheet-slicer-clear'));
  await wait('.worksheet-filter-summary[data-visible="18"]');
  await saveDocument();
  const entries=unzipSync(readFileSync(join(project,fixture)));
  const cache=Object.keys(entries).find(key=>key.startsWith('xl/slicerCaches/')&&key.endsWith('.xml'));
  assert.ok(cache);
  assert.match(Buffer.from(entries[cache]).toString(),/tableSlicerCache/u);
  await reopenSavedOffice(fixture,grid);
  await edit();
  await wait(items);
  await shot('L090-reopen');
  passed('XLSX-L-089','XLSX-L-090');
}
