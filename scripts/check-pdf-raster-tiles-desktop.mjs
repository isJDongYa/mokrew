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
  await magnify();
  const early=await look(probes[0]);
  const far=await look(probes[2]);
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
