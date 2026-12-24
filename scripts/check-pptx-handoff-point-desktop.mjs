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
// P079 — the numeric format stays attached to a single point. Save/reopen each
// step through the desktop, including real mouse motion for the legend.
import assert from 'node:assert/strict';
import {join} from 'node:path';
import {readFileSync,writeFileSync} from 'node:fs';
import {chartDriver} from './check-pptx-chart-canvas-desktop.mjs';
import {changedParts,sha256} from './pptx-external-agent-roundtrip.mjs';
import {gridCases,observeGrid} from './pptx-handoff-grid.mjs';

export const pointFixtures=[gridCases.P079];
export async function checkPointFormat(context){
  const {project:folder,savedChecklistSamples:output,resize,valueOf,until,saveDocument,hit,reopenSavedOffice,shot,tree,passed}=context;
  const {open,read,deck,status,tab,tool,edit,wait,click,aim,mouse,physical,project,painted,outline,raster,history,page}=chartDriver(context,pointFixtures[0]);
  const mode=process.env.MOKREW_HANDOFF_UI_MODE??'inplace';
  assert.ok(['inplace','saveAs'].includes(mode));
  let name=pointFixtures[0];
  const disk=()=>readFileSync(join(folder,name));
  const data=async()=>observeGrid('P079',await deck());
  const select=async target=>{
    await click(80,68);
    await tab('图表工具');
    await valueOf('.document-ribbon:not([hidden]) select[aria-label="当前图表元素"]',target);
    await aim(target);
  };
  const report={tree:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(),mode,source:sha256(disk()),stages:[]};
  const save=async next=>{
    if(mode==='inplace'){await saveDocument();return}
    const picker='dialog.path-picker[open]',input=picker+' .path-picker-details input[type=text]';
    await hit('file menu','.document-ribbon:not([hidden]) .office-file-menu');
    await hit('Save As','[role^=menuitem][aria-label="另存为"]');await wait(input,'choose new filename');
    await valueOf(input,next);await hit('confirm saved copy',picker+' .path-picker-accept:not(:disabled)');
    await until(async()=>!(await status()).dirty&&(await status()).path===join(folder,next),'saved under new filename');
    name=next;
  };
  await resize(1690,1040);await open();
  const prior=await data();
  for(const step of ['A','B','C']){
    const begin=await status(),input=disk(),original=join(folder,name);
    const initial=await data();
    const before=sha256(await raster());
    if(step==='B'){
      await select('point::0:1');
      await tool('图表元素');
      const panel='.office-slide-chart-tool[data-chart-tool="elements"]';
      const field=panel+' select[aria-label="数据标签数值格式"]';
      await wait(field,'numeric point formatting');
      await valueOf(field,'0.00');
      await shot('number-format');
      await hit('format selected point as fixed decimals',panel+' button[aria-label="应用数值格式"]');
    }else{
      await select('legend:::');
      const box=await outline(),x=box.x+box.width/2,y=box.y+box.height/2;
      const start=await physical(x,y),end=await project(x+(step==='A'?-90:0),y+(step==='A'?-48:-35));
      await mouse('mousePressed',start);await mouse('mouseMoved',end);
      await wait('.office-slide-chart-selection[data-slide-chart-dragging]','live legend drag');
      await mouse('mouseReleased',end);
    }
    await until(async()=>(await status()).cursor===begin.cursor+1,'single chart transaction '+step);
    await painted();
    const changed=await data(),motion=changed.legend.layout;
    assert.ok(motion);
    assert.notDeepEqual(changed,initial);
    for(const key of ['series','title','styles','globalLabels'])assert.deepEqual(changed[key],prior[key]);
    if(step==='B')assert.deepEqual(changed.legend,initial.legend);
    if(step==='C'){
      assert.ok(Math.abs(motion.x-initial.legend.layout.x)<.0001);
      assert.ok(motion.y<initial.legend.layout.y);
    }
    if(step!=='A')assert.deepEqual(changed.point.numberFormat,{code:'0.00',sourceLinked:false});
    const after=sha256(await raster());assert.notEqual(before,after);
    await history('撤销');await painted();assert.deepEqual(await data(),initial);
    await history('重做');await painted();assert.deepEqual(await data(),changed);
    assert.equal(sha256(await raster()),after);
    assert.equal(sha256(disk()),sha256(input));
    await save('p079-'+step+'.pptx');
    const saved=await status(),bytes=disk(),parts=changedParts(input,bytes);
    assert.deepEqual(parts,[(await read()).partPath]);
    if(mode==='saveAs')assert.equal(sha256(readFileSync(original)),sha256(input));
    writeFileSync(join(output,step+'.pptx'),bytes);
    await reopenSavedOffice(name,'.slide-surface:not([hidden])');
    const reopened=await status();assert.notEqual(begin.id,reopened.id);assert.equal(reopened.dirty,false);
    await edit();await page(2);await hit('fit the chart slide','.slide-status-tools button[aria-label="适应整页"]');
    await painted();
    assert.deepEqual(await data(),changed);
    assert.equal(sha256(await raster()),after);
    report.stages.push({step,from:sha256(input),to:sha256(bytes),parts,before,after,changed,
      revision:[begin.revision,saved.revision,reopened.revision]});
    writeFileSync(join(output,'point.json'),JSON.stringify(report,null,2)+'\n');
    passed('P079 '+mode+' '+step+' chart stage reopens');
  }
}
