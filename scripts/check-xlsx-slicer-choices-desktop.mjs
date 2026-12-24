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
import {readFileSync,copyFileSync,mkdirSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync,strFromU8} from 'fflate';

// Both scenarios save in place. Give them independent copies so subsequent
// pivotRevision and table scenarios always start with the original fixture.
const review='K11-review-choices.xlsx',harbor='M07-pivot-choices.xlsx';
export const slicerChoicesFixtures=[
  {source:'xlsx-04-tables-validation-review.xlsx',name:review},
  {source:'xlsx-117-shared-harbor-pivot.xlsx',name:harbor},
];
export async function checkSlicerChoices(ctx){
  const {openOffice,reopenSavedOffice,hit,until,gridValue,ui,evaluate,shot,saveDocument,project,
    savedChecklistSamples,passed,resize,toggleMax,pressEnter,activeDocument,host,mouseClick}=ctx;
  const grid='.worksheet-grid:not([hidden])',dialog='.sheet-slicer-dialog';
  const tool=name=>'.document-ribbon button[aria-label="'+name+'"]:not(:disabled)';
  const tab=name=>'.document-ribbon [data-office-tab="'+name+'"]';
  const exists=sel=>evaluate('Boolean('+ui(sel)+')');
  const wait=sel=>until(()=>exists(sel),sel);
  const click=async sel=>{await wait(sel);await mouseClick(sel)};
  const edit=()=>hit('edit','.document-mode[aria-label="编辑"]');
  const select=async ref=>{
    await wait('.worksheet-formula-editing > input:first-child');
    await pressEnter('.worksheet-formula-editing > input:first-child',ref);
    await wait('td.worksheet-active-cell[data-cell="'+ref+'"]');
  };
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const change=async action=>{
    const before=await status();
    await action();
    const after=await until(async()=>{const next=await status();return next.revision!==before.revision&&next},'new revision')
      .catch(async e=>{throw new Error(e.message+' '+await evaluate(ui(dialog)+'?.textContent+" "+'+ui('#notice')+'?.textContent'))});
    assert.equal(after.cursor,before.cursor+1);
    await until(()=>evaluate(ui(grid)+'?.dataset.documentRevision==='+JSON.stringify(String(after.revision))),'repaint');
  };
  const close=()=>until(async()=>!await exists(dialog),'dialog closes');
  const confirm=async()=>{await change(()=>click(dialog+' .primary-button:not(:disabled)'));await close()};
  const cancel=async()=>{
    const before=await status();
    await click(dialog+' button[aria-label="取消"]');
    await close();assert.equal((await status()).revision,before.revision);
  };
  const fields=async expected=>{
    await wait(dialog+' input[type=checkbox]');
    await evaluate('Promise.all('+ui(dialog)+'.getAnimations().map(a=>a.finished)).then(()=>true)');
    assert.deepEqual(await evaluate('Array.from(document.querySelectorAll('+JSON.stringify(dialog+' input[type=checkbox]')+
      '),n=>[n.getAttribute("aria-label"),n.checked])'),expected);
    assert.equal(await evaluate(ui(dialog)+'.scrollWidth<='+ui(dialog)+'.clientWidth+1'),true);
  };
  const check=name=>click(dialog+' input[aria-label="'+name+'"]');
  const insert=async(pivot=false)=>{
    await hit('contextual tab',tab(pivot?'pivot':'table'));
    await hit('insert slicer',tool(pivot?'插入切片器':'插入表格切片器'));
    await fields((pivot?['Port','Zone','Shift','Amount','Inspected']:['Record','Station','Reading','Status','Severity','Remarks']).map(n=>[n,false]));
    assert.ok(await exists(dialog+' .primary-button:disabled'));
  };
  const item=name=>'.worksheet-slicer-item[title="'+name+'"]';
  const figure=name=>'.worksheet-slicer:has('+item(name)+')';
  const port='Port summary',shift='Shift summary';
  const save=async(file,tag)=>{
    await saveDocument();
    const pkg=unzipSync(readFileSync(join(project,file)));
    const parts=Object.keys(pkg).filter(k=>/^xl\/slicers\/[^/]+\.xml$/u.test(k));
    assert.equal(parts.length,1);
    assert.equal(strFromU8(pkg[parts[0]]).match(/<x14:slicer\s/gu).length,2);
    if(savedChecklistSamples){
      mkdirSync(savedChecklistSamples,{recursive:true});
      copyFileSync(join(project,file),join(savedChecklistSamples,tag+'.xlsx'));
    }
    await reopenSavedOffice(file,grid);
  };
  await resize(1536,960);
  await openOffice(review,grid);await edit();await select('C5');
  assert.equal(await exists('[data-table-filter]'),false);
  await insert();await shot('K11-fields');await check('Status');await cancel();
  assert.equal(await exists('[data-table-filter],.worksheet-slicer'),false);
  await insert();await check('Station');await check('Status');await shot('K11-choice');await confirm();
  await wait(item('Reviewed'));await wait('.worksheet-slicer-item[title="Pending"]');
  await change(()=>click(item('Reviewed')));
  await wait('.worksheet-filter-summary[data-visible="6"][data-total="18"]');
  await shot('K11-reviewed');
  await change(()=>click(figure('Reviewed')+' .worksheet-slicer-clear'));
  await wait('.worksheet-filter-summary[data-visible="18"]');
  await save(review,'K11-table');await wait(item('Reviewed'));await shot('K11-clear');
  passed('U-K11');await toggleMax(false);

  await openOffice(harbor,grid);await gridValue(port,'B4','80');await edit();await select('B4');
  await insert(true);await shot('M07-fields');await check('Port');await check('Zone');await cancel();
  assert.equal(await exists('.worksheet-slicer'),false);
  await insert(true);await check('Port');await check('Zone');await shot('M07-choice');await confirm();
  await wait(item('Gate 1'));await wait(item('North'));
  const dock='.sheet-pivot-dock';
  await until(async()=>!await exists(dock),'an unavailable automatic field list leaves both slicers reachable');
  await shot('M07-created');
  await hit('open field list explicitly',tool('字段列表'));
  await wait(dock+'[role=region]:not([aria-busy=true])');
  await until(()=>evaluate(ui(dock+' [role=status]')+'?.textContent.length > 0 && !'+ui(dock+' [data-pivot-field]')),
    'explicit field list still reports a restriction');
  await click(dock+' button[aria-label="关闭"]');
  await until(async()=>!await exists(dock),'close the explicit field list');
  const connect=async()=>{
    await click(figure('Gate 1')+' .worksheet-slicer-caption');
    await hit('slicer tab',tab('slicer'));await hit('report connections',tool('报表连接'));
    await fields([['PortTotals',true],['ShiftTotals',false]]);
  };
  await connect();await check('ShiftTotals');await cancel();
  await change(()=>click(item('Gate 1')));
  await gridValue(port,'B4','60');await gridValue(port,'B5','30');await gridValue(port,'B6','90');
  await gridValue(shift,'B6','210');await gridValue(port,'B6','90');await shot('M07-one');
  await connect();await check('ShiftTotals');
  await wait('.slicer-reports');
  assert.ok(await evaluate(ui(dialog+' [role=status]')+'.textContent.includes("2")'));
  await shot('M07-connect');await confirm();
  await wait(figure('Gate 1')+'[data-report-count="2"]');await gridValue(port,'B6','90');
  await gridValue(shift,'B4','10');await gridValue(shift,'B5','80');await gridValue(shift,'B6','90');
  await select('B4');await hit('pivot tab',tab('pivot'));await hit('filter connections',tool('筛选器连接'));
  await fields([['Port',false],['Zone',true]]);await shot('M07-filter-links');await check('Zone');await cancel();
  await save(harbor,'M07-pivot');await gridValue(shift,'B6','90');await shot('M07-reopened');
  await gridValue(port,'B6','90');await edit();await wait('.worksheet-formula-editing > input:first-child');await change(()=>click(figure('Gate 1')+' .worksheet-slicer-clear'));
  await gridValue(port,'B6','210');await gridValue(shift,'B6','210');
  // Finish the clear-filter check in a clean, read-only document. The
  // linked 90/90 snapshot above was already saved for the External handoff.
  await saveDocument();
  await reopenSavedOffice(harbor,grid);
  await gridValue(port,'B6','210');await gridValue(shift,'B6','210');
  passed('U-M07');await toggleMax(false);
}
