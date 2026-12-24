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
import {copyFileSync,mkdirSync} from 'node:fs';
import {basename,join} from 'node:path';

export const pdfClassic3dFixtures=[
  'arlington-classic-3d/pdf17-classic-u3d-windowed.pdf',
  'arlington-classic-3d/pdf20-classic-u3d-embedded.pdf',
  'arlington-classic-3d-storage/pdf20-classic-u3d-external-stream.pdf',
];
export const pdfClassic3dNodeFixtures=[
  'arlington-classic-3d-inspection/pdf20-classic-u3d-inspection-node.pdf',
  'arlington-classic-3d-inspection/pdf17-classic-u3d-suppressed-node.pdf',
];
export const pdfClassic3dAnimationFixtures=[
  'arlington-classic-3d-animation/pdf17-classic-u3d-linear-animation.pdf',
  'arlington-classic-3d-animation/pdf20-classic-u3d-oscillating-animation.pdf',
];
export const pdfClassic3dGeoreferenceFixtures=[
  'arlington-classic-3d-georeference/pdf20-classic-u3d-georeference-review.pdf',
];

export const checkPdfClassic3dDesktop=context=>checkClassicModelsDesktop(context,pdfClassic3dFixtures,false);
export const checkPdfClassic3dNodeDesktop=context=>checkClassicModelsDesktop(context,pdfClassic3dNodeFixtures,true);

export async function checkPdfClassic3dGeoreferenceDesktop({openOffice,reopenSavedOffice,saveDocument,evaluate,until,
  shot,hit,resize,toggleMax,ui}) {
  const file=basename(pdfClassic3dGeoreferenceFixtures[0]);
  const paper='.pdf-stage[data-page="1"]:not([hidden]) canvas.pdf-page';
  const ribbon='.document-ribbon:not([hidden]) ';
  const reader='.document-reading-controls:not([hidden]) ';
  const dialog='.pdf-special-annotations[open]';
  const details=dialog+' fieldset[data-pdf-special-annotation="3D"] .pdf-model-geospatial';
  const inspector='button[aria-label="媒体与印刷批注"]:not(:disabled)';
  const openInspector=mode=>hit('open the 3D review panel',mode+inspector);
  const closeInspector=()=>hit('close the 3D review panel',dialog+' button[aria-label="关闭"]');
  const tableValues=async()=>{
    await hit('open the model georeference coordinate table',details+' summary');
    return until(()=>evaluate(`(() => {
      const table=${ui(details+'[open] table')};
      const rows=table && Array.from(table.tBodies[0].rows,row=>Array.from(row.cells,cell=>cell.textContent));
      return rows?.length===4 && {title:table.getAttribute('aria-label'),
        summary:table.parentElement.querySelector('summary').textContent,
        headings:Array.from(table.tHead.rows[0].cells,cell=>[cell.textContent,cell.scope]),rows};
    })()`),'show all four authored model and geographic coordinate triples');
  };
  await resize(1500,950);
  await openOffice(file,paper);
  await openInspector(reader);
  const original=await tableValues();
  assert.deepEqual(original,{title:'地理参照点',summary:'地理参照点 · EPSG:4326',
    headings:[['模型坐标','col'],['纬度、经度、高程','col']],rows:[
      ['0, 0, 0','31.19, 121.49, 12'],['4, 0, 0','31.19, 121.49004, 12'],['0, 2, 0','31.19002, 121.49, 12'],
      ['0.25, 0.4, 3','31.190004, 121.4900025, 15'],
    ]});
  await shot('pdf20-georeferenced-u3d-original');
  await closeInspector();
  await hit('switch to native PDF editing','button.document-mode[aria-label="编辑"]:not(:disabled)');
  await hit('open the annotations ribbon',ribbon+'[role=tab][aria-label="批注"]');
  await openInspector(ribbon);
  await hit('store embedded activation in the native PDF',dialog+' button[data-pdf-classic3d-placement="Embedded"]');
  await until(()=>evaluate(`!${ui(dialog)}`),'apply the native PDF activation edit');
  await saveDocument();
  await reopenSavedOffice(file,paper);
  await openInspector(reader);
  assert.deepEqual(await tableValues(),original);
  await shot('pdf20-georeferenced-u3d-native-reopened');
  await closeInspector();
  await toggleMax(false);
  console.log('PDF 2.0 3D Geographic CRS and four control points rendered after a native placement edit and reopen');
}

export async function checkPdfClassic3dAnimationDesktop({openOffice,reopenSavedOffice,saveDocument,evaluate,until,
  shot,passed,hit,mouseClick,resize,toggleMax,project,savedChecklistSamples,ui}) {
  const paper='.pdf-stage[data-page="1"]:not([hidden]) canvas.pdf-page';
  const poster='.pdf-stage[data-page="1"]:not([hidden]) [data-pdf-classic3d-on-page]';
  const dialog='.pdf-special-annotations[open]';
  const floating=dialog+' [data-pdf-media-window]';
  const image=floating+' img[data-pdf-model-format="U3D"]';
  const play=floating+' button[data-pdf-model-animation]';
  const speed=floating+' button[aria-label="播放速度"]:not([hidden])';
  const speedForm=floating+' .pdf-model-speed:not([hidden])';
  const speedField=speedForm+' input[aria-label="播放速度"]';
  const enterEdit=async()=>{
    await hit('enter native PDF editing','button.document-mode[aria-label="编辑"]:not(:disabled)');
    await until(()=>evaluate(`Boolean(${ui('.document-ribbon:not([hidden])')})`),'load the native editing controls');
  };
  const open=async(editing=false)=>{
    if (editing) {
      await hit('open the annotation ribbon','.document-ribbon:not([hidden]) [role=tab][aria-label="批注"]');
      await hit('open the editable media inspector','.document-ribbon:not([hidden]) button[aria-label="媒体与印刷批注"]:not(:disabled)');
      await hit('preview the model from the editable inspector',dialog+' button[data-pdf-model-format="U3D"]');
    } else {
      await hit('activate the animated model from the poster',poster);
    }
    return until(()=>evaluate(`(() => {
      const model=${ui(image)};
      return model?.complete && model.naturalWidth===640 && ${ui(play)} ? model.src : false;
    })()`),'load the first U3D animation frame');
  };
  const nextFrame=async first=>{
    await mouseClick(play);
    return until(()=>evaluate(`(() => {
      const model=${ui(image)};
      return model?.complete && model.naturalWidth===640 && model.src!==${JSON.stringify(first)}
        && ${ui(play)}?.getAttribute('aria-pressed')==='true' ? true : false;
    })()`),'display a moving U3D mesh in Chromium');
  };
  const close=async()=>{
    await hit('close the U3D surface',floating+' button[aria-label="关闭"]');
    await hit('close the media inspector',dialog+' button[aria-label="关闭"]');
  };
  const inputSpeed=async expected=>{
    await mouseClick(speed);
    assert.equal(Number(await until(()=>evaluate(`${ui(speedField)}?.value`),'read the native animation speed')),expected);
  };
  await resize(1500,950);
  for (const [index,path] of pdfClassic3dAnimationFixtures.entries()) {
    const file=basename(path);
    const stem=file.replace(/\.pdf$/u,'');
    const originalSpeed=index===0 ? 2 : 1;
    await openOffice(file,paper);
    const first=await open();
    await nextFrame(first);
    await mouseClick(play);
    assert.equal(await evaluate(`${ui(play)}?.getAttribute('aria-pressed')`),'false');
    await shot(stem+'-playing');
    await close();
    await enterEdit();
    assert.equal(await open(true),first);
    await inputSpeed(originalSpeed);
    await evaluate(`${ui(speedField)}.value=${JSON.stringify(String(originalSpeed*2))}`);
    await mouseClick(speedForm+' button[type="submit"]');
    await until(()=>evaluate(`!${ui(dialog)}`),'save the animation speed into the PDF AST');
    await saveDocument();
    await reopenSavedOffice(file,paper);
    assert.equal(await open(),first);
    await nextFrame(first);
    await shot(stem+'-native-reopened');
    await close();
    await enterEdit();
    await open(true);
    await inputSpeed(originalSpeed*2);
    await mouseClick(speedForm+' button[aria-label="取消"]');
    await close();
    if (savedChecklistSamples) {
      mkdirSync(savedChecklistSamples,{recursive:true});
      copyFileSync(join(project,file),join(savedChecklistSamples,file));
    }
    await toggleMax(false);
  }
  passed('PDF classic U3D animated geometry and native playback speed after save and reopen');
}

async function checkClassicModelsDesktop({openOffice,reopenSavedOffice,saveDocument,evaluate,until,
  shot,passed,hit,resize,toggleMax,project,savedChecklistSamples,ui},fixtures,nodeMode) {
  const paper='.pdf-stage[data-page="1"]:not([hidden]) canvas.pdf-page';
  const ribbon='.document-ribbon:not([hidden]) ';
  const dialog='.pdf-special-annotations[open]';
  const floating=dialog+' [data-pdf-media-window]';
  const embedded='.pdf-stage[data-page="1"]:not([hidden]) [data-pdf-classic3d-on-page]';
  const inspect='button[aria-label="媒体与印刷批注"]:not(:disabled)';
  const closeReader=()=>hit('close the media inspector',dialog+' button[aria-label="关闭"]');
  const render=async windowed=>{
    assert.equal(await evaluate(`Boolean(${ui(embedded+' img')}) || Boolean(${ui(floating)})`),false);
    await hit('activate the U3D poster on the PDF page',embedded);
    return until(()=>evaluate(`(() => {
      const slot=${ui(windowed ? floating : embedded)};
      const img=slot?.querySelector('img[data-pdf-model-format="U3D"]');
      if(!img?.complete || img.naturalWidth!==640 || !img.alt.includes('Gauge inspection')) return false;
      const canvas=document.createElement('canvas'); canvas.width=img.naturalWidth; canvas.height=img.naturalHeight;
      const context=canvas.getContext('2d'); context.drawImage(img,0,0);
      const data=context.getImageData(0,0,canvas.width,canvas.height).data;
      let ink=0,hash=2166136261;
      for (let index=0;index<data.length;index+=4) {
        if (data[index]<70 && data[index+2]>data[index]+25) ink++;
        hash=Math.imul(hash^(data[index]|data[index+1]<<8|data[index+2]<<16),16777619)>>>0;
      }
      const surface=slot.querySelector('[data-pdf-media-surface]');
      const width=slot.getBoundingClientRect().width/${ui(paper)}.getBoundingClientRect().width;
      return {ink,hash,window:surface?.getBoundingClientRect().toJSON()??null,width};
    })()`),'render native U3D triangles and inspect their declared placement');
  };
  const checkWindow=window=>{
    assert.ok(window);
    assert.equal(window.width,400);
    assert.equal(window.height,280);
    assert.equal(window.x,49);
  };
  const checkEmbedded=async (state)=>{
    assert.equal(state.window,null);
    assert.ok(Math.abs(state.width-.7)<.002,'the painted model follows its native 3DB width');
    assert.equal(await evaluate(`Boolean(${ui(dialog)})`),false);
  };
  const closeModel=async windowed=>{
    if (!windowed) {
      await hit('return the in-page model to its poster',embedded);
      return;
    }
    await hit('close only the floating U3D view',floating+' button[aria-label="关闭"]');
    assert.ok(await evaluate(`Boolean(${ui(dialog)}) && !${ui(floating)}`));
    await closeReader();
  };

  await resize(1500,950);
  for (const [index,path] of fixtures.entries()) {
    const file=basename(path);
    const wasFloating=!nodeMode && index===0;
    const wasHidden=nodeMode && index===1;
    await openOffice(file,paper);
    const before=await render(wasFloating);
    if(wasHidden) assert.equal(before.ink,0);
    else assert.ok(before.ink>10_000);
    if(wasFloating) checkWindow(before.window);
    else await checkEmbedded(before);
    await shot(file.replace(/\.pdf$/u,'-source'));
    await closeModel(wasFloating);
    await hit('switch to native PDF editing','button[aria-label="编辑"]:not(:disabled)');
    await hit('open the annotation ribbon',ribbon+'[role=tab][aria-label="批注"]');
    await hit('open the editable annotation inspector',ribbon+inspect);
    if(nodeMode) {
      await hit('write the native 3D node visibility',dialog+' button[data-pdf-classic3d-node-visibility='+JSON.stringify(String(wasHidden))+']');
    } else {
      const newStyle=wasFloating ? 'Embedded' : 'Windowed';
      await hit('write the new native 3D activation style',dialog+' button[data-pdf-classic3d-placement='+JSON.stringify(newStyle)+']');
    }
    await until(()=>evaluate(`!${ui(dialog)}`),'finish changing the PDF annotation');
    await saveDocument();
    await reopenSavedOffice(file,paper);
    const nowFloating=!nodeMode && !wasFloating;
    const after=await render(nowFloating);
    if(nodeMode) {
      assert.notEqual(after.hash,before.hash);
      if(wasHidden) assert.ok(after.ink>10_000);
      else assert.equal(after.ink,0);
    } else assert.deepEqual([after.ink,after.hash],[before.ink,before.hash]);
    if(nowFloating) checkWindow(after.window);
    else await checkEmbedded(after);
    await shot(file.replace(/\.pdf$/u,'-native-reopened'));
    await closeModel(nowFloating);
    if (savedChecklistSamples) {
      mkdirSync(savedChecklistSamples,{recursive:true});
      copyFileSync(join(project,file),join(savedChecklistSamples,file));
    }
    await toggleMax(false);
  }
  passed(nodeMode ? 'PDF classic U3D node visibility after native save and reopen'
    : 'PDF classic U3D window activation and native placement edits after reopen');
}
