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
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {strFromU8,unzipSync} from 'fflate';
import {homeTools,homeFixtures} from './check-xlsx-home-tools-desktop.mjs';
export {homeFixtures};
const dialog='.sheet-pivot-tool';
const submit=dialog+' button[type=submit]';
const control=label=>dialog+' [aria-label="'+label+'"]';
const zip=ctx=>unzipSync(readFileSync(join(ctx.project,homeFixtures[0])));
const verifyArchive=(ctx,chart=false)=>{
  const files=zip(ctx);
  const find=prefix=>Object.keys(files).filter(k=>k.startsWith(prefix)&&k.endsWith('.xml'));
  const cache=find('xl/pivotCache/').map(k=>strFromU8(files[k])).find(s=>s.includes('worksheetSource'));
  const range=cache.match(/<[^>]*worksheetSource[^>]*>/u)[0];
  assert.match(range,/name="ReviewRecords"/u);
  const pivot=find('xl/pivotTables/');
  assert.equal(pivot.length,1);assert.match(strFromU8(files[pivot[0]]),/ref="A3:B7"/u);
  if(chart){
    const [part]=find('xl/charts/');assert.ok(part);
    assert.match(strFromU8(files[part]),/pivotSource/u);
  }
  return {range,pivot,chart};
};
async function prepare(t,chart){
  await t.select('C5');await t.click('.document-ribbon [data-office-tab=insert]');
  await t.click(t.tool(chart?'透视图':'数据透视表'));await t.wait(submit);
  console.log('Pivot initial',await t.value(control('源范围')),await t.value(control('目标工作表')),await t.text(dialog+' .sheet-data-status'));
  assert.equal(await t.value(control('源范围')),'ReviewRecords');
  assert.match(await t.value(control('目标工作表')),/^@new:Sheet/u);
  await t.wait(submit+':not(:disabled)');
  await t.wait(dialog+' '+t.button('使用多重合并计算区域'));
}
async function namedSource(ctx,chart){
  const t=await homeTools(ctx,chart?'pivot-source-chart':'pivot-source-table');
  const sheets=async()=>(await t.preview('workbench')).workbook.sheets;
  const count=async()=>(await sheets()).length;
  const before=await count();
  await prepare(t,chart);
  const target=(await t.value(control('目标工作表'))).slice(5);
  const labels=await t.evaluate('Array.from('+t.ui(control('行字段'))+'.options,b=>b.label)');
  assert.deepEqual(labels,['Record','Station','Reading','Status','Severity','Remarks']);
  await ctx.valueOf(control('行字段'),'1');await ctx.valueOf(control('值字段'),'2');
  await t.wait(dialog+' [data-pivot-preview-cell=B7]');
  if(chart)await ctx.valueOf(control('图表标题'),'Station totals');
  await t.wait(submit+':not(:disabled)');
  await t.shot('xlsx-table-source-'+(chart?'chart':'pivot'));
  await t.click(submit);
  console.log('After request',await t.evaluate(t.ui(dialog+' .sheet-data-status')+'?.textContent'));
  await t.roundtrip(before,before+1,count);
  const verify=async()=>{
    const sheet=(await sheets()).find(s=>s.name===target);assert.ok(sheet);
    const cells=await t.read({sheet:sheet.id,rowStart:3,rowCount:5,columnCount:2});
    const labels=['A4','A5','A6'].map(r=>cells[r]?.value).sort();
    assert.deepEqual(labels,['North Pier','Outer Bay','Tide Beacon']);
    if(chart)assert.equal(sheet.drawings[0].chart.title,'Station totals');
    assert.equal(cells.B7?.textKind,'number');
    return {labels,total:Number(cells.B7?.value),target};
  };
  const applied=await verify();
  await t.shot('xlsx-table-source-created-'+(chart?'chart':'pivot'));
  const id=chart?'U-D05':'U-D04';
  await t.prove(id,{labels,target,applied});
  await t.finish(async()=>{
    assert.deepEqual(await verify(),applied);
    return {...verifyArchive(ctx,chart),applied};
  });
}
export const checkPivotNamed=ctx=>namedSource(ctx,false);
export const checkPivotNamedChart=ctx=>namedSource(ctx,true);

export async function checkPivotMultiple(ctx) {
  const t=await homeTools(ctx,'pivot-source-combined');
  const {ui,evaluate,click,wait,button,shot,history,painted,read}=t;
  await prepare(t,false);await click(dialog+' '+button('使用多重合并计算区域'));
  const multi='.sheet-consolidate',input=multi+' [aria-label="引用位置"]';
  await wait(input);
  assert.equal(await t.value(multi+' [aria-label="目标首格"]'),'H3');
  const ranges=['Review!B3:C6','Review!B3:C8'];
  for(const range of ranges){
    await click(input);await t.type(range);await click(multi+' '+button('添加(A)'));
  }
  await wait(multi+' .sheet-consolidate-sources option:nth-child(2)');
  const targets=await evaluate('Array.from(document.querySelectorAll(".sheet-consolidate-sources option"),x=>x.label)');
  console.log('Areas',targets,await t.text(multi+' .sheet-consolidate-status'));
  await wait(multi+' [data-analysis-cell=I6]');
  await shot('xlsx-consolidated-pivot-ranges');
  await click(multi+' button[type=submit]');
  console.log('Combined result',await evaluate(ui(multi+' .sheet-consolidate-status')+'?.textContent'));
  await wait(submit);
  assert.equal(await t.value(control('源范围')),'H3:I6');
  assert.equal(await t.value(control('目标首格')),'K3');
  await wait(submit+':not(:disabled)');await shot('xlsx-consolidated-pivot-preview');
  await click(submit);await t.gone(dialog);await painted();
  const state=async()=>{
    const cells=await read();
    for(const ref of ['I4','L7'])if(cells[ref]?.value!=null)assert.equal(cells[ref].textKind,'number');
    return [cells.H3?.value,cells.I4?.value==null?undefined:Number(cells.I4.value),cells.K3?.value,
      cells.L7?.value==null?undefined:Number(cells.L7.value)];
  };
  const applied=await state();
  console.log('Consolidated',applied);
  assert.equal(applied[0],'Station');assert.ok(Math.abs(Number(applied[1])-52.8)<1e-6);
  assert.ok(applied[2]&&Math.abs(Number(applied[3])-143.8)<1e-6);
  await history('撤销');await painted();assert.equal((await state())[2],undefined);
  await history('撤销');await painted();assert.equal((await state())[0],undefined);
  await history('重做');await painted();assert.equal((await state())[0],'Station');
  await history('重做');await painted();assert.deepEqual(await state(),applied);
  await t.prove('U-D04',{ranges,targets,applied});
  await t.finish(async()=>{
    assert.deepEqual(await state(),applied);
    const files=zip(ctx);
    assert.ok(Object.values(files).some(data=>strFromU8(data).includes('worksheetSource')&&strFromU8(data).includes('H3:I6')));
    return {applied,ranges};
  });
}
