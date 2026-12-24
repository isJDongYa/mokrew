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
import { mkdirSync,readFileSync,writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { tilesFixture,width,height,movedX,probes,expectedColor } from './pdf-raster-tiles-fixture.mjs';

export const pdfRasterTileFixtures=[tilesFixture];
export const pdfRasterTileIds=['PDF-R068'];

export async function checkPdfRasterTilesDesktop(context) {
  const { openOffice,activeDocument,reopenSavedOffice,saveDocument,resize,evaluate,until,ui,call,hit,valueOf,waitForForm,shot,passed,
    project,savedChecklistSamples,host }=context;
  const stage='.pdf-stage[data-page="1"]:not([hidden])';
  const canvas=stage+' canvas.pdf-page';
  const reader='.document-reading-controls:not([hidden])';
  const source=join(project,tilesFixture);
  const original=readFileSync(source);
  const field=label=>'.form-popover input[aria-label='+JSON.stringify(label)+']';

  async function magnify() {
    await valueOf(reader+' input[data-zoom]','400%');
    await until(()=>evaluate(`Boolean(${ui(stage+' .pdf-page-tiles canvas')})`),'the zoomed PDF builds separate real tiles');
    assert.ok(await evaluate(`${ui(canvas)}.width<=1600`),'the overview remains bounded at high zoom');
  }
  async function look(p,moved=false) {
    const [x,y]=p;
    const direction=await evaluate(`(() => {
      const stage=${ui(stage)};
      const bounds=stage.getBoundingClientRect();
      const viewport=stage.closest('.pdf-document');
      const view=viewport.getBoundingClientRect();
      const x=view.left+view.width*.5,y=view.top+view.height*.5;
      return {x,y,dx:bounds.left+${x/width}*bounds.width-x,dy:bounds.top+${1-y/height}*bounds.height-y};
    })()`);
    await call('Input.dispatchMouseEvent',{type:'mouseWheel',x:direction.x,y:direction.y,deltaX:direction.dx,deltaY:0});
    await call('Input.dispatchMouseEvent',{type:'mouseWheel',x:direction.x,y:direction.y,deltaX:0,deltaY:direction.dy});
    const expected=expectedColor(x,y,moved);
    let last;
    try { return await until(async()=>{
      const value=await evaluate(`(() => {
        const stage=${ui(stage)};
        const overview=${ui(canvas)};
        if(!stage||!overview) return;
        const css=stage.getBoundingClientRect();
        const wanted=Math.round(Math.max(1,css.width/${width})*4)/4*devicePixelRatio;
        const px=Math.floor(${x/width}*Math.floor(wanted*${width}));
        const py=Math.floor(${1-y/height}*Math.floor(wanted*${height}));
        const tiles=[...stage.querySelectorAll('canvas.pdf-page-tile')];
        for(const tile of tiles) {
          const dx=px-Number(tile.dataset.tileX),dy=py-Number(tile.dataset.tileY);
          if(dx<0||dy<0||dx>=tile.width||dy>=tile.height) continue;
          const color=tile.getContext('2d').getImageData(dx,dy,1,1).data;
          return {color:[...color], key:[tile.dataset.tileX,tile.dataset.tileY].join(':'),
            count:stage.querySelectorAll('canvas.pdf-page-tile').length, tileWidth:tile.width,tileHeight:tile.height};
        }
        return {px,py,wanted,css:css.toJSON(),ratio:devicePixelRatio,tiles:tiles.map(tile=>[tile.dataset.tileX,tile.dataset.tileY,tile.width,tile.height])};
      })()`);
      last=value;
      if (!value?.color || value.color[3]!==255 || expected.some((c,i)=>Math.abs(c-value.color[i])>9)) return false;
      assert.ok(value.tileWidth<=1024 && value.tileHeight<=1024);
      assert.ok(value.count<22);
      return value.key;
    },`paint tile pixel ${x}:${y} at real viewport scale`); }
    catch (error) {
      await shot('checklist-pdf-69-tile-diagnostic');
      throw new Error(`${error.message} (${JSON.stringify({expected,last})})`,{cause:error});
    }
  }
  async function selectImage() {
    const point=await until(()=>evaluate(`(() => {
      const rect=${ui(stage)}?.getBoundingClientRect();
      if(!rect) return;
      const x=rect.left+rect.width*.5,y=rect.top+rect.height*.43;
      return document.elementFromPoint(x,y)?.closest(${JSON.stringify(stage)}) ? {x,y} : undefined;
    })()`),'the physical image can be selected');
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...point,button:'left',buttons:1,clickCount:1});
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',...point,button:'left',clickCount:1});
  }
  await resize(1440,1000);
  await evaluate(`(() => {
    const original=window.fetch;
    const state={pending:[],ready:0};
    window.pdfRasterLoadingTest=state;
    window.fetch=(url,options)=>{
      if(url!=='/api/action' || typeof options?.body!=='string' || JSON.parse(options.body).action!=='document.resource') return original(url,options);
      const requested=original(url,options).then(response=>{state.ready++;return response});
      return new Promise((resolve,reject)=>state.pending.push(()=>requested.then(resolve,reject)));
    };
    state.release=()=>{window.fetch=original;state.pending.forEach(deliver=>deliver());};
  })()`);
  try {
    await openOffice(tilesFixture,stage+' .pdf-page-loading');
    await until(()=>evaluate(`window.pdfRasterLoadingTest.ready>0 && ${ui(stage+'[aria-busy="true"] .pdf-page-loading')}?.textContent.includes('第 1 页')
      && Boolean(${ui(reader+' button[aria-label="适应整页"]:enabled')})`),'report the loading real raster page while reader tools remain available');
    await shot('pdf-large-page-loading-while-resource-is-pending');
  } finally { await evaluate('window.pdfRasterLoadingTest.release()'); }
  await until(()=>evaluate(`Boolean(${ui(canvas)}?.width) && !${ui(stage+' .pdf-page-loading')}`),'display the actual large page after delivery');
  if(process.env.MOKREW_PDF_CORE_WITNESS==='1'){
    const thumb='.office-nav [data-office-pdf-page="1"] canvas';
    if(!await evaluate('Boolean('+ui('.office-nav [data-office-pdf-page="1"]')+')'))
      await hit('view the real cached thumbnail',reader+' button[aria-label="缩略图"]');
    const thumbWidth=await until(()=>evaluate(ui(thumb)+'?.width'),'load small page preview');
    assert.ok(thumbWidth<500);
    await hit('return to the full source from the thumbnail','.office-nav [data-office-pdf-page="1"]');
    await valueOf(reader+' input[data-zoom]','30%');
    await until(()=>evaluate(ui(canvas)+'.width<=1600'),'return to the overview');
    await magnify();
    await look(probes[0]);
    await look(probes[1]);
    const levels=[50,375,100,275,60,400];
    for (const level of levels)await valueOf(reader+' input[data-zoom]',String(level));
    await until(()=>evaluate(ui('.pdf-zoom-status')+'.textContent==="400%"'),'finish rapid scale changes');
    await look(probes[0]);
    await look(probes[2]);
    const actual=await evaluate(`(()=>{
      const stage=${ui(stage)},tiles=[...stage.querySelectorAll('canvas.pdf-page-tile')];
      return {overview:${ui(canvas)}.width,zoom:${ui('.pdf-zoom-status')}.textContent,
        cells:tiles.map(t=>[t.dataset.tileX,t.dataset.tileY,t.width,t.height])};
    })()`);
    assert.ok(actual.overview>thumbWidth && actual.cells.length);
    assert.equal(new Set(actual.cells.map(c=>c.slice(0,2).join(':'))).size,actual.cells.length);
    writeFileSync(join(savedChecklistSamples??project,'resolution.json'),JSON.stringify({thumbWidth,actual,levels,probes}));
  }
  await magnify();
  const early=await look(probes[0]);
  const evidence=[];
  async function ownership() {
    const snapshot=await evaluate(`(()=>{
      const layer=${ui(stage+' .pdf-page-tiles')};
      if(!layer) return;
      const {tileBytes,tileEvictions,imageBytes,imageEntries}=layer.dataset;
      const visible=[...layer.children].reduce((n,c)=>n+c.width*c.height*4,0);
      return {visible,bytes:Number(tileBytes),evictions:Number(tileEvictions),images:Number(imageEntries),decoded:Number(imageBytes)};
    })()`);
    assert.ok(snapshot.visible>0 && snapshot.bytes>=snapshot.visible && snapshot.bytes<=128*1024*1024,JSON.stringify(snapshot));
    assert.ok(snapshot.images>=1 && snapshot.images<=8 && snapshot.decoded>0 && snapshot.decoded<=64*1024*1024,JSON.stringify(snapshot));
    evidence.push(snapshot);
  }
  await ownership();
  const target=early.split(':');
  const selector=stage+' .pdf-page-tile[data-tile-x="'+target[0]+'"][data-tile-y="'+target[1]+'"]';
  assert.ok(await evaluate('Boolean(window.firstRasterWitness='+ui(selector)+')'));
  const far=await look(probes[2]);
  await ownership();
  await until(()=>evaluate('!window.firstRasterWitness.isConnected && window.firstRasterWitness.width===0 && window.firstRasterWitness.height===0'),
    'return the off-screen raster backing store');
  await evaluate('delete window.firstRasterWitness');
  assert.ok(evidence.at(-1).evictions>evidence[0].evictions);
  assert.equal(await look(probes[0]),early);
  await ownership();
  assert.equal(await look(probes[2]),far);
  await ownership();
  writeFileSync(join(savedChecklistSamples??project,'tile-memory.json'),JSON.stringify(evidence));
  assert.notEqual(early,far);
  const [oldX,oldY]=early.split(':');
  assert.equal(await evaluate(`Boolean(${ui(stage+` .pdf-page-tile[data-tile-x="${oldX}"][data-tile-y="${oldY}"]`)})`),false);
  await shot('checklist-pdf-69-high-resolution-tiles');
  await hit('fit the whole raster for edit',reader+' button[aria-label="适应整页"]');
  await hit('enter native PDF editor','button.document-mode[aria-label="编辑"]');
  await until(()=>evaluate(`Boolean(${ui('.document-ribbon:not([hidden])')} && ${ui(stage+' .pdf-text')})`),'load the edit overlay');
  await until(async()=>{
    await selectImage();
    return evaluate(`${ui('.pdf-selection-status:not([hidden])')}?.textContent==='图片'`);
  },'select the actual large image in the editor');
  await hit('open picture format','[role=tab][aria-label="图片格式"]');
  await hit('edit native position','button[aria-label="图片位置与尺寸"]:not(:disabled)');
  await valueOf(field('X'),String(movedX));
  await evaluate(ui('.form-popover form')+'.requestSubmit()');
  await waitForForm();
  await saveDocument();
  const bytes=readFileSync(source);
  assert.ok(bytes.length>original.length);
  assert.deepEqual(bytes.subarray(0,original.length),original);
  if(savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    writeFileSync(join(savedChecklistSamples,'pdf-69-tiles-desktop-saved-reopened.pdf'),bytes);
  }
  await reopenSavedOffice(tilesFixture,canvas);
  const snap=(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content.pages[0];
  assert.equal(snap.images[0].editablePlacement.x,movedX);
  await magnify();
  await look(probes[3],true);
  await look(probes[1],true);
  await shot('checklist-pdf-69-high-resolution-tiles-reopened');
  passed(...pdfRasterTileIds);
}

export const pdfCoreTileSwitchFixtures=['pdf-47-viewport-physical-scale.pdf'];
export async function checkPdfCoreTileSwitchDesktop({openOffice,resize,evaluate,until,hit,ui,shot,valueOf,project,savedChecklistSamples}) {
  const reader='.document-reading-controls:not([hidden])';
  const stage=n=>'.pdf-stage[data-page="'+n+'"]:not([hidden])';
  const go=n=>valueOf(reader+' input[type=number]',String(n));
  const scale=n=>valueOf(reader+' input[data-zoom]',String(n));
  await resize(1420,970);
  await openOffice(pdfCoreTileSwitchFixtures[0],stage(1)+' canvas');
  await hit('single page for real page switching',reader+' button[aria-label="单页查看"]');
  const record=[];
  async function verify(page,zoom,phrase,tiled) {
    const state=await until(()=>evaluate(`(()=>{
      const st=${ui(stage(page))},container=st?.closest('.pdf-document');
      if(!st || !st.querySelector('.pdf-text')?.textContent.includes(${JSON.stringify(phrase)}) ||
         ${ui('.pdf-zoom-status')}?.textContent!==${JSON.stringify(zoom+'%')})return;
      const tiles=[...st.querySelectorAll('canvas.pdf-page-tile')],layers=st.querySelectorAll('.pdf-page-tiles');
      if(layers.length!==${tiled?1:0}||Boolean(tiles.length)!==${tiled})return;
      const b=st.getBoundingClientRect(),v=container.getBoundingClientRect();
      if (Math.abs(b.width-${(page===3?800:240)*zoom/75})>1.1)return;
      let count=0;
      if(tiles.length)for(let y=Math.max(b.top,v.top)+8;y<Math.min(b.bottom,v.bottom)-5;y+=47)
        for(let x=Math.max(b.left,v.left)+8;x<Math.min(b.right,v.right)-5;x+=43) {
          if (tiles.filter(t=>{const r=t.getBoundingClientRect();return r.left<=x&&r.top<=y&&r.right>x&&r.bottom>y}).length!==1)return;
          count++;
        }
      if (tiles.length && count<50)return;
      return {canvas:st.querySelector('canvas.pdf-page').width,coverage:count,
        tiles:tiles.map(t=>[t.dataset.tileX,t.dataset.tileY,t.width,t.height])};
    })()`),'no stale or missing tiles after switching to '+phrase);
    assert.equal(new Set(state.tiles.map(t=>t.slice(0,2).join(':'))).size,state.tiles.length);
    record.push({page,zoom,...state});
  }
  await go(3);await scale(400);
  await verify(3,400,'Engineering sheet',true);
  for(let i=0;i<3;i++){
    await go(1);await scale(75);await go(3);await scale(375);await go(1);await scale(100);
    await verify(1,100,'Portrait crop',false);
    await go(3);await scale(400);
    await verify(3,400,'Engineering sheet',true);
  }
  await shot('pdf-k078-tile-fast-switch');
  writeFileSync(join(savedChecklistSamples??project,'switch.json'),JSON.stringify(record));
}
