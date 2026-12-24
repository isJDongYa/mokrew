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
import {unzipSync} from 'fflate';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {createHash} from 'node:crypto';
import {homeTools} from './check-xlsx-home-tools-desktop.mjs';
export const watermarkFixtures=['xlsx-97-native-worksheet-images.xlsx'];
export async function checkWatermarks(ctx) {
  const [name]=watermarkFixtures;
  const {status,click,tool,button,wait,gone,prove,roundtrip,preview,finish,shot,ui,evaluate,type,value,esc,grid,field,shown}=await homeTools(ctx,'watermarks',name);
  const file=join(ctx.project,name);
  const media=()=>Object.fromEntries(Object.entries(unzipSync(readFileSync(file))).filter(([part])=>part.startsWith('xl/media/'))
    .map(([part,bytes])=>[part,createHash('sha256').update(bytes).digest('hex')]));
  const source=media();
  assert.ok(Object.keys(source).length>=2);
  const mark='Mokrew Watermark';
  const objects=async()=>(await preview('workbench')).workbook.sheets[0].drawings;
  const original=await objects();
  const get=async()=>{
    const found=(await objects()).filter(d=>d.name===mark);
    assert.ok(found.length<=1);
    return found[0]?.tree?.text??'';
  };
  const tabs={insert:'插入',layout:'页面'},presets=['保密','绝密','严禁复制','内部资料'];
  const panel='.sheet-watermarks',card=label=>panel+' '+button(label);
  const shownMark='.worksheet-drawing[data-drawing-name="'+mark+'"]';
  const edit='.sheet-local-dialog input[aria-label="水印文字"]';
  const groups={};
  const open=async(tab,active)=>{
    await click('.document-ribbon [data-office-tab='+tab+']');await click(tool('水印'));await wait(panel);
    const layout=await evaluate(`(()=>{
      const list=Array.from(${ui(panel)}.querySelectorAll('button'));
      return {labels:list.map(b=>b.getAttribute('aria-label')),disabled:list.filter(b=>b.disabled).map(b=>b.getAttribute('aria-label')),
        cards:list.slice(0,5).map(b=>[b.offsetWidth,b.offsetHeight]),selected:list.filter(b=>b.getAttribute('aria-checked')==='true').map(b=>b.getAttribute('aria-label')),
        previews:list.slice(1,5).map(b=>getComputedStyle(b.firstElementChild).transform)};
    })()`);
    assert.deepEqual(layout.labels,['自定义水印',...presets,'更新水印','删除水印']);
    assert.deepEqual(layout.disabled,active?[]:['更新水印','删除水印']);
    assert.deepEqual(layout.selected,presets.includes(active)?[active]:[]);
    assert.ok(layout.cards.every(([w,h])=>w>=70&&h>w));
    assert.ok(layout.previews.every(s=>s.startsWith('matrix(')));
    groups[tab+':'+active]=layout;
  };
  const first=await status();
  for(const tab of Object.keys(tabs)){
    await open(tab,'');await shot('mark-'+tab);await click(card('自定义水印'));await wait(edit);
    await type('Discard');await esc();await gone(edit);assert.equal((await status()).revision,first.revision);
  }
  await open('insert','');await click(card('保密'));await gone(panel);await roundtrip('','保密',get);
  await wait(shownMark);
  const id=(await objects()).find(d=>d.name===mark).id;
  await open('layout','保密');await click(card('更新水印'));await wait(edit);
  assert.equal(await value(edit),'保密');
  const changed='本地校对 12';
  await type(changed);await click('.sheet-local-dialog '+button('应用'));await gone(edit);
  await roundtrip('保密',changed,get);await wait(shownMark);
  assert.equal((await objects()).find(d=>d.name===mark).id,id);
  await open('insert',changed);await click(card('自定义水印'));await wait(edit);
  assert.equal(await value(edit),changed);await type('资料甲');await click('.sheet-local-dialog '+button('应用'));await gone(edit);
  await roundtrip(changed,'资料甲',get);await wait(shownMark);
  assert.deepEqual((await objects()).filter(x=>x.name!==mark),original);
  await shot('mark-active');
  await prove('U-D10',{groups});
  await finish(async native=>{
    assert.equal(await get(),'资料甲');assert.equal(native.drawings.filter(d=>d.name===mark).length,1);
    assert.deepEqual(media(),source);return {text:await get(),id,source};
  });
  if(!await shown(field))await click('.document-mode[aria-label="编辑"]');
  await open('layout','资料甲');await click(card('删除水印'));await gone(panel);
  await roundtrip('资料甲','',get);await gone(shownMark);
  assert.deepEqual((await objects()).filter(x=>x.name!==mark),original);
  await ctx.saveDocument();await ctx.reopenSavedOffice(name,grid);
  assert.deepEqual(media(),source);assert.equal(await get(),'');
  await shot('mark-removed');
  const removed={media:media(),before:source,remaining:(await objects()).map(o=>o.name),mark:await get()};
  if(ctx.savedChecklistSamples){
    writeFileSync(join(ctx.savedChecklistSamples,'removed.xlsx'),readFileSync(file));
    writeFileSync(join(ctx.savedChecklistSamples,'removed.json'),JSON.stringify(removed,null,2));
  }
  console.log('Verified U-D11 X11 X16',JSON.stringify(removed));
}
