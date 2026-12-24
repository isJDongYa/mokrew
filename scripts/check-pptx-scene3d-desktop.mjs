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
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync, strFromU8 } from 'fflate';
import { createCanvas, loadImage } from '@napi-rs/canvas';

const name = 'pptx-73-native-shape-picture-appearance.pptx';
export const pptxScene3dFixtures = [name];

export async function checkPptxScene3dDesktop(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, hit, ui, resize, shot,
    waitForForm, project, savedChecklistSamples, passed, activeDocument, host, call } = context;
  const path = join(project,name);
  const original = unzipSync(readFileSync(path));
  const surface = '.document-body .slide-surface';
  const paper = page => surface + '[data-document-page="' + page + '"]:not([hidden])';
  const shape = (page,id) => paper(page) + ' [data-slide-text-object="slide:' + id + '"]';
  const ribbon = '.document-ribbon:not([hidden]) ';
  const button = title => ribbon + 'button[aria-label=' + JSON.stringify(title) + ']:not(:disabled)';
  const deck = async () => (await host.runtime.dispatch('document.preview',{id:await activeDocument()})).content.presentation;
  const item = async id => (await deck()).slides[2].elements.find(item => item.id === String(id));
  const agent = async id => {
    const response = await host.runtime.dispatch('document.preview',{ id:await activeDocument(), view:'pptx-agent-ast',
      selector:{ scope:'shape',page:3,shapeId:String(id),detail:true } });
    assert.equal(response.content.revision,response.document.astRevision);
    return response.content.pptx.shape.appearance3d;
  };
  const edit = async () => hit('edit native drawing objects','button.document-mode[aria-label="编辑"]');

  async function jump(page) {
    await hit('show slide ' + page,'.office-nav [data-slide-number="' + page + '"]');
    await until(() => evaluate('Boolean(' + ui(paper(page)) + ')'),'slide ' + page + ' is visible');
  }
  async function choose(id,tab) {
    await hit('select drawing object ' + id,shape(3,id) + '[data-slide-shape]');
    await hit('open the selected object’s format tab',ribbon + '[role=tab][data-office-tab=' + tab + ']');
  }
  async function box(selector) {
    return evaluate('(() => { const rect = ' + ui(selector) + '.getBoundingClientRect(); return rect.toJSON() })()');
  }
  async function pixels() {
    const screenshot = await call('Page.captureScreenshot',{format:'png'});
    const image = await loadImage(Buffer.from(screenshot.data,'base64'));
    const canvas = createCanvas(image.width,image.height);
    const ctx = canvas.getContext('2d');
    ctx.drawImage(image,0,0);
    return ctx;
  }
  async function points(selector,positions) {
    const rect = await box(selector);
    const ctx = await pixels();
    return positions.map(([x,y]) => [...ctx.getImageData(Math.round(rect.x+rect.width*x),Math.round(rect.y+rect.height*y),1,1).data]);
  }
  async function form(caption,values) {
    await hit(caption,button(caption));
    await until(() => evaluate('Boolean(document.querySelector(".form-popover form"))'),'3D form opens');
    await evaluate(`(() => {
      const form = document.querySelector('.form-popover form');
      const values = ${JSON.stringify(values)};
      for (const input of form.querySelectorAll('[aria-label]')) {
        const label = input.getAttribute('aria-label');
        if (Object.hasOwn(values,label)) input.value = values[label];
      }
      form.requestSubmit();
    })()`);
    await waitForForm();
  }
  async function verifyRendered() {
    for (const [id,flat] of [[4,6],[5,7]]) {
      const selector = shape(3,id);
      const compare = shape(3,flat);
      await until(() => evaluate('Boolean(' + ui(selector + '[data-slide-three-dimensional] > [data-slide-three-dimensional-layer]') + ')'),
        'object ' + id + ' has native projection and a visible depth layer');
      const view = await box(selector);
      const control = await box(compare);
      assert.ok(Math.abs(view.width-control.width) > 14,JSON.stringify({id,view,control}));
      await until(async () => {
        const samples = await points(selector,[[.4,.5],[.5,.5],[.6,.5],[.5,.4],[.5,.6]]);
        return samples.filter(([r,g,b,a]) => a === 255
          && (Math.max(r,g,b)<248 || Math.max(r,g,b)-Math.min(r,g,b)>18)).length >= 2;
      },'3D object ' + id + ' is painted on the visible page after the surface and graphics layer settle');
    }
  }

  await resize(1710,1040);
  await openOffice(name,paper(1));
  await edit();
  await jump(3);
  await verifyRendered();
  await shot('checklist-pptx-73-authored-3d-shape-and-picture');
  const liveAppearance = new Map();
  for (const [id,tab,extrusion,material,rig] of [[4,'shape',36,'plastic','harsh'],[5,'picture',30,'softmetal','sunrise']]) {
    await choose(id,tab);
    const selector = shape(3,id);
    const before = await box(selector);
    const start = await points(selector,[[.5,.5],[.72,.5],[.9,.5]]);
    await form('三维格式',{
      '挤出深度（pt）':extrusion,'轮廓宽度（pt）':3,'材质':material,'挤出颜色':'#294f6d','轮廓颜色':'#092033',
    });
    await until(async () => (await item(id)).appearance3d.format.extrusion === extrusion,'new extrusion depth is native');
    await form('顶面斜面',{'斜面样式':'softRound','宽度（pt）':7,'高度（pt）':6});
    await until(async () => (await item(id)).appearance3d.format.bevelTop?.preset === 'softRound','new bevel is native');
    await form('三维旋转',{'相机预设':'perspectiveFront','俯仰（°）':-21,'偏航（°）':72,'翻滚（°）':5,'视野（°）':42});
    await until(async () => (await item(id)).appearance3d.scene.camera.rotation.longitude === 72,'new camera angle is native');
    await form('三维光照',{'光照预设':rig,'光源方向':'br','俯仰（°）':7,'偏航（°）':4,'翻滚（°）':60});
    await until(async () => (await item(id)).appearance3d.scene.light.rig === rig,'new light rig is native');
    liveAppearance.set(id,await agent(id));
    assert.deepEqual(liveAppearance.get(id),(await item(id)).appearance3d);
    await until(() => evaluate('Boolean(' + ui(selector + '[data-slide-three-dimensional="perspectiveFront"][data-slide-material="' +
      material + '"][data-slide-light-rig="' + rig + '"]') + ')'),'changed 3D projection is on the canvas');
    const after = await box(selector);
    assert.ok(Math.abs(before.width-after.width)>24,JSON.stringify({id,before,after}));
    const end = await points(selector,[[.5,.5],[.72,.5],[.9,.5]]);
    assert.ok(end.some((point,index) => point.some((channel,i) => Math.abs(channel-start[index][i])>20)),
      JSON.stringify({id,start,end}));
  }
  await verifyRendered();
  await shot('checklist-pptx-73-edited-3d-shape-picture');
  await saveDocument();
  const saved = unzipSync(readFileSync(path));
  for (const [part,data] of Object.entries(original)) if (part !== 'ppt/slides/slide3.xml') {
    assert.ok(Buffer.from(saved[part]).equals(Buffer.from(data)),part);
  }
  const xml = strFromU8(saved['ppt/slides/slide3.xml']);
  assert.match(xml,/<a:sp3d z="50800" extrusionH="457200" contourW="38100" prstMaterial="plastic"[^>]*>/u);
  assert.match(xml,/<a:sp3d z="50800" extrusionH="381000" contourW="38100" prstMaterial="softmetal"[^>]*>/u);
  assert.equal([...xml.matchAll(/<a:camera prst="perspectiveFront" fov="2520000" zoom="105000"><a:rot lat="20340000" lon="4320000" rev="300000"\/>/gu)].length,2);
  assert.match(xml,/<a:lightRig rig="sunrise" dir="br">/u);
  assert.match(xml,/<p:blipFill><a:blip r:embed="rIdFixturePoster"/u);
  await reopenSavedOffice(name,surface);
  await edit();
  await jump(3);
  await verifyRendered();
  for (const [id, appearance] of liveAppearance) assert.deepEqual(await agent(id),appearance);
  await shot('checklist-pptx-73-3d-shape-and-picture-saved-reopened');

  // Group extents establish the child coordinate system. The slide remains the clipping boundary.
  await jump(4);
  await until(async () => {
    const [inside] = await points(shape(4,4),[[1.38,.49]]);
    return Math.abs(inside[0]-37)<6 && Math.abs(inside[1]-138)<6 && Math.abs(inside[2]-92)<6;
  },'authored child extends beyond group coordinate frame');
  // The editable pasteboard deliberately shows off-page artwork. Only
  // presentation/reader output must clip at the actual slide boundary.
  assert.equal(await evaluate('getComputedStyle(' + ui(paper(4)) + ').overflow'),'visible');
  await hit('verify the clipped page in read-only output', '.document-mode[aria-label="只读"]');
  await until(() => evaluate('Boolean(' + ui(paper(4)) + ') && !' + ui(paper(4)) + '.closest(".office-slide-workspace")'), 'show the reader page');
  assert.equal(await evaluate('getComputedStyle(' + ui(paper(4)) + ').overflow'),'hidden');
  await shot('checklist-pptx-73-group-child-coordinate-extents');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(path,join(savedChecklistSamples,'pptx-73-scene3d-desktop-reopened.pptx'));
  }
  passed('PPTX-P156','PPTX-P157','PPTX-R034','PPTX-E185','PPTX-E186','PPTX-E260','PPTX-E261');
}
