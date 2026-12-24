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
import {writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {queryDesktopControls} from './check-xlsx-local-queries-desktop.mjs';
import {sha} from './xlsx-function-roundtrip.mjs';

// Use an imported query with saved output, a database connection and no
// local authorisation. Never run its embedded expression or connect to a URI.
const file=process.env.MOKREW_XLSX_IMPORTED_QUERY;
export const importedQueryFixtures=file?[file]:[];

export async function checkImportedQuery(ctx){
  assert.match(file??'',/^[A-Za-z0-9-]+\.xlsx$/);
  const {status,bytes,get,wait,gone,frames,click,value,edit,action,obtain,gridRows,grid,editor,sel}=queryDesktopControls(ctx);
  const state=async()=>{
    const {cursor,revision,dirty}=await status();
    return {cursor,revision,dirty,sha256:sha(bytes(file))};
  };
  const trace={file};
  const save=async name=>{
    await frames();await ctx.shot('query-snapshot-'+name);
    if(ctx.savedChecklistSamples)writeFileSync(join(ctx.savedChecklistSamples,'snapshot.json'),JSON.stringify(trace,null,2)+'\n');
  };
  await ctx.resize(1920,1050);await ctx.openOffice(file,grid);await edit();
  await value('Station values','B3','330');
  await ctx.pressEnter('.worksheet-formula-editing > input:first-child','B3');
  await wait(grid+' td[data-cell="B3"].worksheet-active-cell');
  trace.initial=await state();await save('source');
  const panel='.sheet-source-manager[open]',list=sel(panel,'连接与查询');
  await action('数据管理');await wait(list);
  trace.manager={count:await get(list,'length'),label:await get(list),details:await get(panel)};
  await save('manager');
  assert.equal(trace.manager.count,1);
  assert.match(trace.manager.label,/Station values.*A1:C6/);
  assert.match(trace.manager.details,/未选择本地源/);
  await click(panel,'关闭');await gone(panel);
  assert.deepEqual(await state(),trace.initial);
  await obtain('查询编辑器(Y)…');await wait(editor+' button[data-kind="existing"]');await frames();
  trace.snapshot={preview:await gridRows(),text:await get(editor),count:await ctx.evaluate('document.querySelectorAll('+JSON.stringify(editor+' button[data-kind="existing"]')+').length')};
  await save('preview');
  assert.equal(trace.snapshot.count,1);
  assert.match(trace.snapshot.text,/只读预览|预览保存的结果/);
  assert.deepEqual(trace.snapshot.preview,[['Oak','10','Morning'],['Cedar','330','Afternoon'],['Pine','30','Morning'],['Maple','40','Evening'],['Spare','55','Afternoon']]);
  await click(editor,'关闭');await gone(editor);
  trace.final=await state();
  assert.deepEqual(trace.final,trace.initial);
  await value('Station values','B3','330');
  await save('closed');
  console.log('Imported query preview retained',trace.snapshot.preview.length,'cached rows at',trace.final.sha256);
}
