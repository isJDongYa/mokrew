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
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync} from 'fflate';
import {homeTools} from './check-xlsx-home-tools-desktop.mjs';
import {targetName,siblingName,worksheetImageFixture,worksheetImageFiles} from './check-xlsx-worksheet-images.mjs';

export const placementFixtures=[worksheetImageFixture,...worksheetImageFiles];
async function pickFile(ctx,name){
  const {ui,project,evaluate,until,hit}=ctx;
  const picker='.path-picker[open]',address=picker+' .path-picker-toolbar input',idle=picker+' .path-picker-list[aria-busy=false]';
  await until(()=>evaluate('Boolean('+ui(idle)+')'),'choose file');
  if(await evaluate(ui(address)+'.value')!==project)await evaluate('(()=>{const e='+ui(address)+';e.value='+JSON.stringify(project)+';e.form.requestSubmit()})()');
  const row=idle+' .path-picker-row[data-path='+JSON.stringify(join(project,name))+']';
  await hit('select '+name,row);
  await until(()=>evaluate('Boolean('+ui(row+'[aria-selected=true]')+')'),'selected '+name);
  await hit('accept '+name,picker+' .path-picker-accept:not(:disabled)');
  await until(()=>evaluate('!'+ui(picker)),'closed file picker');
}
export async function checkPicturePlacement(ctx) {
  const {status,read,preview,ui,shot,evaluate,wait,click,until,menu,button,tool,roundtrip,finish,select,prove,esc}=await homeTools(ctx,'picture-placement',worksheetImageFixture);
  const sheet=async()=>(await preview('workbench')).workbook.sheets[0];
  const art=name=>'.worksheet-drawing[data-drawing-name='+JSON.stringify(name)+']';
  const tab=title=>'.document-ribbon [role=tab][aria-label='+JSON.stringify(title)+']';
  const before=await sheet();
  const rev=(await status()).revision;
  await select('B8');await click(tab('插入'));
  await click(tool('图片'));
  const mode='.sheet-picture-placement ';
  const options=await evaluate('Array.from(document.querySelectorAll(".sheet-picture-placement button"),n=>n.getAttribute("aria-label"))');
  assert.deepEqual(options,['浮动式图片','嵌入到单元格']);
  await wait(menu('批量插图'));await wait(menu('本地图片'));
  await click(mode+button('嵌入到单元格'));
  await wait(mode+button('嵌入到单元格')+'[aria-pressed=true]');
  await shot('place-in-cell');
  await esc();assert.equal((await status()).revision,rev);
  await click(tool('图片'));await wait(mode+button('嵌入到单元格')+'[aria-pressed=true]');
  await prove('U-D06',{options,commands:['本地图片','批量插图']});
  const embedded=async()=>(await read()).B8?.cellImage?.alt??'';
  await click(menu('本地图片'));await pickFile(ctx,worksheetImageFiles[0]);
  await roundtrip('','xlsx-97-new-cell',embedded);
  await wait('td[data-cell=B8] img.worksheet-cell-image');
  const img='color-edge.png';
  const transparent=Buffer.from(await evaluate(`(()=>{
    const c=document.createElement('canvas');c.width=80;c.height=48;
    const g=c.getContext('2d');g.fillStyle='#006633';g.fillRect(3,6,72,39);g.clearRect(20,8,10,5);
    return c.toDataURL().split(',')[1];
  })()`),'base64');
  writeFileSync(join(ctx.project,img),transparent);
  if(ctx.savedChecklistSamples)writeFileSync(join(ctx.savedChecklistSamples,img),transparent);
  await select('C12');await click(tab('插入'));await click(tool('图片'));await click(mode+button('浮动式图片'));
  await click(menu('本地图片'));await pickFile(ctx,img);
  const count=async()=>(await sheet()).drawings.length;
  await roundtrip(before.drawings.length,before.drawings.length+1,count);
  await wait(art(img)+'[data-picture-hit]');
  const alpha=()=>evaluate(`(()=>{
    const node=${ui(art(img)+' img')};
    const c=document.createElement('canvas');c.width=80;c.height=48;
    const g=c.getContext('2d');g.drawImage(node,0,0);
    return [[0,0],[8,10],[22,10],[40,30]].map(([x,y])=>g.getImageData(x,y,1,1).data[3]);
  })()`);
  assert.deepEqual(await alpha(),[0,255,0,255]);
  const inserted=(await sheet()).drawings.find(d=>d.name===img);
  assert.equal(inserted.anchor.from.column,3);assert.equal(inserted.anchor.from.row,12);
  await prove('U-D07',{cell:await embedded(),floating:inserted.anchor});
  await ctx.hit('select picture',art(targetName));await click(tab('图片工具'));await click(tool('添加图片'));
  await wait(mode+button('浮动式图片')+'[aria-pressed=true]');
  await shot('add-picture');await click(menu('本地图片'));await pickFile(ctx,worksheetImageFiles[1]);
  await roundtrip(before.drawings.length+1,before.drawings.length+2,count);
  const added=(await sheet()).drawings.find(d=>d.name===worksheetImageFiles[1]);
  assert.equal(added.kind,'image');
  await prove('U-L16',{name:added.name,anchor:added.anchor});
  const resource=async()=>(await sheet()).drawings.find(d=>d.name===targetName).resourceId;
  const original=await resource();
  await ctx.hit('reselect shared picture',art(targetName));await click(tab('图片工具'));await click(tool('更改图片'));
  await pickFile(ctx,worksheetImageFiles[2]);
  await until(async()=>await resource()!==original,'new resource');
  const replacement=await resource();
  await roundtrip(original,replacement,resource);
  assert.equal((await sheet()).drawings.find(d=>d.name===siblingName).resourceId,original);
  await prove('U-L15',{original,replacement});
  await prove('X14',{alpha:await alpha(),source:img});
  await finish(async native=>{
    const parts=unzipSync(readFileSync(join(ctx.project,worksheetImageFixture)));
    const files=[img,...worksheetImageFiles];
    for(const name of files){
      const data=readFileSync(join(ctx.project,name));
      assert.ok(Object.entries(parts).some(([part,bytes])=>part.startsWith('xl/media/')&&data.equals(bytes)),name);
    }
    await wait(art(img)+'[data-picture-hit]');
    assert.deepEqual(await alpha(),[0,255,0,255]);
    assert.equal(native.drawings.length,before.drawings.length+2);
    assert.equal(await embedded(),'xlsx-97-new-cell');
    return {files,embedded:await embedded(),alpha:await alpha(),count:await count()};
  });
}

export async function checkSheetBackground(ctx) {
  const name=worksheetImageFixture,tile=worksheetImageFiles[1];
  const {preview,ui,shot,evaluate,click,tool,roundtrip,finish,prove,grid,field,shown,until}=await homeTools(ctx,'sheet-background',name);
  const tiled=()=>evaluate('getComputedStyle('+ui(grid+' .worksheet-surface')+').backgroundImage.startsWith(\'url("data:image/png;base64,\')');
  const link=async()=>Boolean((await preview('workbench')).workbook.sheets[0].backgroundResourceId);
  const image=async()=>{await click('.document-ribbon [data-office-tab=layout]');await click(tool('背景图片'));await pickFile(ctx,tile)};
  assert.equal(await link(),false);
  await image();await roundtrip(false,true,link);
  await until(tiled,'tile sheet');await shot('sheet-background');
  await prove('U-E25',{tile,visible:await tiled()});
  await finish(async()=>{
    await until(tiled,'reopened background');
    const parts=unzipSync(readFileSync(join(ctx.project,name))),bytes=readFileSync(join(ctx.project,tile));
    const part=Object.keys(parts).find(k=>k.startsWith('xl/media/')&&bytes.equals(parts[k]));assert.ok(part);
    return {part,visible:await tiled()};
  });
  if(!await shown(field))await click('.document-mode[aria-label="编辑"]');
  await click('.document-ribbon [data-office-tab=layout]');await click(tool('移除工作表背景图'));
  await roundtrip(true,false,link);
  await ctx.saveDocument();await ctx.reopenSavedOffice(name,grid);
  assert.equal(await link(),false);assert.equal(await tiled(),false);
  if(ctx.savedChecklistSamples)writeFileSync(join(ctx.savedChecklistSamples,'background-removed.xlsx'),readFileSync(join(ctx.project,name)));
  console.log('Removed sheet tile after reopen',tile);
}
