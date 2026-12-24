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
import { copyFileSync, existsSync, mkdirSync, mkdtempSync, readFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { basename, join } from 'node:path';
import { unzipSync } from 'fflate';

const file='pptx-81-reusable-survey-prism-model.pptx';
const dualFile='regressions/pptx-107-native-model-sources.pptx';
const payload='ppt/media/survey-prism.glb';
const raster='ppt/media/survey-prism-preview.png';
const page=index=>'.office-center .document-body .slide-surface[data-document-page="'+index+'"]:not([hidden])';
const pictures=index=>page(index)+' [data-slide-text-object] img';
const ribbon='.document-ribbon:not([hidden])';
const model=ribbon+' button[aria-label="下载三维模型"]';
export const pptxNativeModel3dFixtures=[file,dualFile];

export async function checkPptxNativeModel3dDesktop(context) {
  const { openOffice, saveDocument, reopenSavedOffice, evaluate, valueOf, ui, hit, resize, shot, until, passed,
    toggleMax, project, savedChecklistSamples, activeDocument, host, call }=context;
  const downloads=mkdtempSync(join(tmpdir(),'mokrew-pptx-model-download-'));
  const downloaded=join(downloads,'survey-prism.glb');
  const modelOf=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'})).content.presentation;
  const readModel=async(page,selector)=>{
    const response=await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'pptx-agent-ast',
      selector:{scope:'model3d',page,...selector}});
    assert.equal(response.content.revision,response.document.astRevision);
    return { ...response.content.pptx.models, snapshot: response.content.snapshot };
  };
  const decoded=(index)=>until(()=>evaluate(`(() => {
    const images=[...document.querySelectorAll(${JSON.stringify(pictures(index))})];
    return images.length===2 && images.every(image=>image.complete && image.naturalWidth===520 && image.naturalHeight===380
      && image.getBoundingClientRect().width > 40);
  })()`),'show actual rasterized models on page '+index);
  async function rasterPixels(index, bytes) {
    const expected=Buffer.from(bytes).toString('base64');
    const compare=async (selector,base64) => {
      const expected = await createImageBitmap(new Blob([Uint8Array.from(atob(base64),ch=>ch.charCodeAt(0))],
        {type:'image/png'}));
      const canvas = new OffscreenCanvas(expected.width,expected.height);
      const context = canvas.getContext('2d',{willReadFrequently:true});
      const read = image => {
        context.clearRect(0,0,canvas.width,canvas.height);
        context.drawImage(image,0,0);
        return context.getImageData(0,0,canvas.width,canvas.height).data;
      };
      const reference = read(expected);
      return [...document.querySelectorAll(selector)].every(image =>
        read(image).every((value, i) => value === reference[i]));
    };
    const same=await evaluate('('+compare.toString()+')('+JSON.stringify(pictures(index))+','+JSON.stringify(expected)+')');
    assert.equal(same,true,'each painted native model uses the actual authored raster pixels');
  }
  const select=async id=>{
    const shape=page(1)+' [data-slide-shape="'+id+'"]';
    await hit('select the model fallback by its actual displayed shape',shape);
    await until(()=>evaluate(`Boolean(${ui(shape+'.office-active-object')})`),'select the authored native model companion');
    await hit('open native Picture format controls',ribbon+' [role=tab][aria-label="图片工具"]');
  };
  await resize(1580,970);
  await openOffice(file,page(1));
  await decoded(1);
  const source=unzipSync(readFileSync(join(project,file)));
  await rasterPixels(1,source[raster]);
  const limited=await readModel(1,{limit:1});
  assert.deepEqual([limited.total,limited.nextOffset,limited.items[0].primaryDrawingId],[2,1,'77']);
  assert.equal((await readModel(1,{offset:1,limit:1,snapshot:limited.snapshot})).items[0].sources.linked.target,'https://assets.example.invalid/survey-prism.glb');
  assert.deepEqual(await readModel(1,{shapeId:'77'}),await readModel(1,{shapeId:'87'}));
  await shot('checklist-pptx-81-native-rasterized-model-previews');
  await hit('enable the native PPTX editor','.document-mode[aria-label="编辑"]');
  await select(88);
  await until(()=>evaluate('!'+ui(model)),'avoid downloading an undeclared local payload for the linked model');
  await select(87);
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:downloads});
  try {
    await hit('download the original reusable binary GLB',model+':not(:disabled)');
    await until(()=>existsSync(downloaded) && readFileSync(downloaded).length===source[payload].length,'download the actual native model bytes');
    assert.deepEqual(readFileSync(downloaded),Buffer.from(source[payload]));
  } finally { await call('Page.setDownloadBehavior',{behavior:'default'}) }
  const fov = async ()=>(await readModel(1,{shapeId:'77'})).items[0].display.camera.perspective.fov;
  assert.equal(await fov(),'2550000');
  await hit('change the primary model field of view',ribbon+' button[aria-label="三维模型视角"]');
  const field='.form-popover input[aria-label="视角 (°)，保留静态预览图"]';
  await until(()=>evaluate(ui(field)+'?.value==="42.5"'),'author native perspective');
  await valueOf(field,'63.25');
  await evaluate(ui(field)+'.form.requestSubmit()');
  await until(async()=>await fov()==='3795000','model projection FOV in 60000ths of a degree');
  for(const [key,value] of [['撤销','2550000'],['重做','3795000']]){
    await hit(key,'.office-quick-actions button[aria-label="'+key+'"]:not(:disabled)');
    await until(async()=>await fov()===value,'model FOV '+key);
  }
  await saveDocument();
  const cameraSaved=unzipSync(readFileSync(join(project,file)));
  assert.deepEqual(Object.keys(cameraSaved).filter(k=>!Buffer.from(cameraSaved[k]).equals(source[k])),['ppt/slides/slide1.xml']);
  await reopenSavedOffice(file,page(1));
  await decoded(1);
  await rasterPixels(1,source[raster]);
  assert.equal(await fov(),'3795000');
  if(savedChecklistSamples)copyFileSync(join(project,file),join(savedChecklistSamples,'camera-reopened.pptx'));
  passed('PC-120');
  await hit('return to model editing','.document-mode[aria-label="编辑"]');
  await hit('duplicate the source slide with the original model through the native editor',ribbon+' [role=tab][aria-label="开始"]');
  await hit('duplicate the slide and its owned native graph',ribbon+' button[aria-label="复制幻灯片"]:not(:disabled)');
  await until(async()=> (await modelOf()).slides.length===2,'duplicate the independently editable native slide');
  await saveDocument();
  const saved=unzipSync(readFileSync(join(project,file)));
  assert.deepEqual(saved[payload],source[payload]);
  assert.deepEqual(saved[raster],source[raster]);
  assert.equal(Object.keys(saved).filter(part=>part.endsWith('.glb')).length,1);
  await reopenSavedOffice(file,page(1));
  await decoded(1);
  await rasterPixels(1,source[raster]);
  await valueOf('.document-reading-controls:not([hidden]) input[aria-label="页码"]','2');
  await decoded(2);
  await rasterPixels(2,source[raster]);
  assert.equal((await readModel(2,{shapeId:'87'})).items[0].sources.embedded.partPath,payload);
  for (const slide of (await modelOf()).slides) {
    assert.equal(slide.models3d[0].display.camera.perspective.fov,'3795000');
    assert.equal(slide.models3d[0].resourceId,payload);
    assert.equal(slide.models3d[0].raster.resourceId,raster);
    assert.equal(slide.models3d[1].externalTarget,'https://assets.example.invalid/survey-prism.glb');
  }
  await shot('checklist-pptx-81-native-duplicated-model-reopen');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(join(project,file),join(savedChecklistSamples,'comparison-81-reusable-survey-prism-duplicated.pptx'));
    copyFileSync(downloaded,join(savedChecklistSamples,'survey-prism.glb'));
  }
  await toggleMax(false);
  await openOffice(basename(dualFile),page(1));
  await decoded(1);
  await rasterPixels(1,source[raster]);
  const dual=(await readModel(1,{shapeId:'77'})).items[0];
  assert.equal(dual.sources.embedded.partPath,payload);
  assert.equal(dual.sources.linked.target,'https://assets.example.invalid/survey-prism.glb');
  await shot('checklist-pptx-107-embedded-and-linked-model-preview');
  passed('PPTX-P198');
  await toggleMax(false);
}
