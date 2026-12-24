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
import { copyFileSync, mkdirSync, readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { createCanvas, loadImage } from '@napi-rs/canvas';
import { unzipSync } from 'fflate';

const name = 'pptx-58-native-animation-cues-and-paragraphs.pptx';
const ribbon = '.document-ribbon:not([hidden])';
const page = '.slide-surface[data-document-page="1"]';
const modal = '.office-capture-dialog[open]';
const canvas = modal + ' canvas';
const button = label => modal + ' button[aria-label=' + JSON.stringify(label) + ']';
const title = 'live dispatch cue board';
export const pptxCaptureFixtures = [name];

export async function checkPptxCaptureDesktop(context) {
  const { hit, mouseClick, call, until, evaluate, ui, shot, openOffice, activeDocument, host, resize,
    saveDocument, reopenSavedOffice, toggleMax, savedChecklistSamples, passed, project } = context;
  const original = unzipSync(readFileSync(join(project, name)));
  const output = savedChecklistSamples ?? join(project, 'captures');
  mkdirSync(output, { recursive: true });
  const document = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation;
  const objects = async () => (await document()).slides[0].elements;
  const tab = label => hit('open the ' + label + ' ribbon', ribbon + ' [role=tab][aria-label=' + JSON.stringify(label) + ']');
  const px = awaitable => evaluate(`(() => {
    const drawing = ${ui(canvas)};
    if (!drawing) return;
    const context = drawing.getContext('2d');
    return ${awaitable};
  })()`);
  const drag = async points => {
    const boxes = await evaluate(`(() => {
      const r = ${ui(canvas)}.getBoundingClientRect();
      return ${JSON.stringify(points)}.map(([x,y])=>({x:r.left+x*r.width,y:r.top+y*r.height}));
    })()`);
    await call('Input.dispatchMouseEvent', { type:'mousePressed', ...boxes[0], button:'left', buttons:1, clickCount:1 });
    for (const at of boxes.slice(1)) await call('Input.dispatchMouseEvent', { type:'mouseMoved', ...at, button:'left', buttons:1 });
    await call('Input.dispatchMouseEvent', { type:'mouseReleased', ...boxes.at(-1), button:'left', clickCount:1 });
  };
  const redCount = () => px(`context.getImageData(0,0,drawing.width,drawing.height).data.reduce((total,value,index,data)=>
    index % 4 === 0 && value === 201 && data[index + 1] === 38 && data[index + 2] === 69 ? total + 1 : total,0)`);
  const pixel = (x,y) => px(`Array.from(context.getImageData(Math.floor(drawing.width*${x}), Math.floor(drawing.height*${y}),1,1).data)`);
  const appendCorrection = async (selector, correction) => {
    await evaluate(`(() => {
      const field = ${ui(selector)};
      field.focus();
      field.setSelectionRange(field.value.length, field.value.length);
    })()`);
    await call('Input.insertText', { text: '\n' + correction });
    assert.ok(await evaluate(ui(selector) + '?.value.endsWith(' + JSON.stringify(correction) + ')'));
  };

  await resize(1550, 960);
  await openOffice(name, page);
  await hit('open the native presentation editor', '.document-mode[aria-label="编辑"]');
  const startCapture = async () => {
    await until(() => evaluate(`(() => {
      const tab = ${ui(ribbon + ' [role=tab][aria-label="插入"]')};
      if (tab?.getAttribute('aria-selected') !== 'true') tab?.click();
      const control = ${ui(ribbon + ' button[aria-label="幻灯片截图"]:not(:disabled)')};
      control?.click();
      return Boolean(control);
    })()`), 'start the slide capture tool');
    await until(() => px('drawing.width'), 'rasterize the actual slide into the capture editor');
  };
  await startCapture();
  await drag([[.04,.04],[.94,.85]]);
  const toolbar = async label => hit('select ' + label, button(label));
  await toolbar('截图文字');
  await evaluate(ui(modal + ' input[aria-label="截图标注文字"]') + '.value="REVIEW REQUIRED"');
  let oldRed = await redCount();
  await drag([[.21,.28]]);
  await until(async () => await redCount() > oldRed + 30, 'paint screenshot annotation text');
  await toolbar('截图箭头');
  oldRed = await redCount();
  await drag([[.22,.40],[.34,.45],[.44,.49]]);
  await until(async () => await redCount() > oldRed + 50, 'paint the actual arrow');
  await toolbar('截图方框');
  oldRed = await redCount();
  await drag([[.55,.30],[.78,.50]]);
  await until(async () => await redCount() > oldRed + 80, 'paint the actual rectangle');
  await toolbar('截图画笔');
  oldRed = await redCount();
  await drag([[.45,.60],[.49,.64],[.53,.56],[.57,.60]]);
  const afterPen = await until(async () => { const value = await redCount(); return value > oldRed + 30 && value }, 'paint a freehand path');
  const beforePixelate = await px('drawing.toDataURL()');
  const outsideBefore = await pixel(.08,.17);
  await toolbar('截图像素化');
  const roi = [[.15,.10],[.31,.23]];
  await drag(roi);
  await until(async () => await px('drawing.toDataURL()') !== beforePixelate, 'apply pixelation to only the dragged rectangle');
  assert.deepEqual(await pixel(.08,.17), outsideBefore, 'pixelation leaves a different part of the original capture intact');
  await toolbar('撤销截图标注');
  assert.equal(await px('drawing.toDataURL()'), beforePixelate, 'undo restores the exact previous capture image');
  assert.equal(await redCount(), afterPen, 'undo preserves all previous annotations');
  assert.deepEqual(await pixel(.08,.17), outsideBefore);
  await drag([[.74,.57],[.88,.73]]);

  await toolbar('识别截图文字');
  const availableText = modal + ' textarea:not([hidden])';
  await until(() => evaluate(ui(availableText) + '?.value.toLowerCase().includes(' + JSON.stringify(title) + ')'), 'recognize the source slide lettering from the PNG');
  await appendCorrection(availableText, 'Field verified');
  await shot('checklist-pptx-58-screenshot-annotations');
  await call('Page.setDownloadBehavior', { behavior: 'allow', downloadPath: output });
  let downloaded;
  try {
    await toolbar('保存独立截图');
    downloaded = await until(() => readdirSync(output).find(file => file.endsWith('-capture.png')), 'write the crop as a separate PNG file');
  } finally { await call('Page.setDownloadBehavior', { behavior: 'default' }) }
  const png = await loadImage(readFileSync(join(output, downloaded)));
  assert.ok(png.width >= 1100 && png.width < 1280 && png.height >= 555 && png.height < 720);
  const sample = createCanvas(png.width, png.height);
  sample.getContext('2d').drawImage(png, 0, 0);
  assert.ok(sample.getContext('2d').getImageData(0,0,png.width,png.height).data.some((value,index,data) =>
    index % 4 === 0 && value === 201 && data[index+1] === 38 && data[index+2] === 69), 'saved PNG includes the actual annotation drawing');

  await toolbar('插入当前页');
  const picture = await until(async () => (await objects()).find(shape => shape.type === 'image' && shape.name?.endsWith('-capture.png')),
    'add the selected screenshot as a native picture');
  await saveDocument();
  const saved = unzipSync(readFileSync(join(project, name)));
  assert.deepEqual(Buffer.from(saved[picture.resourceId]), readFileSync(join(output, downloaded)));
  assert.deepEqual(saved['ppt/slides/slide2.xml'], original['ppt/slides/slide2.xml']);
  await reopenSavedOffice(name, page);
  const image = page + ' [data-slide-shape=' + JSON.stringify(picture.id) + ']';
  await hit('edit the saved capture', '.document-mode[aria-label="编辑"]');
  await hit('select the reopened native capture', image);
  await tab('图片工具');
  const recognize = async () => {
    const button = 'button[aria-label="识别图片文字"]:not(:disabled)';
    const target = ribbon + ' ' + button;
    await until(() => evaluate('Boolean(' + ui(target) + ')'), 'selected picture exposes native OCR');
    const compact = await evaluate(`${ui(target)}.closest('[data-office-group]')?.dataset.officeGroup === 'compact'`);
    if (compact) await mouseClick(ribbon + ' .office-group-trigger[aria-label="图片"]');
    await hit('recognize the selected native picture', compact ? '.office-group-popup ' + button : target);
  };
  await recognize();
  const pictureOcr = '.office-slide-ocr[open] textarea';
  await until(() => evaluate(ui(pictureOcr) + '?.value.toLowerCase().includes(' + JSON.stringify(title) + ')'), 'recognize text from the actual reopened native picture')
    .catch(async error=>{throw new Error(await evaluate('JSON.stringify([' + ui(pictureOcr) + '?.value?.slice(0,150),document.querySelector("#notice")?.textContent])'),{cause:error})});
  await appendCorrection(pictureOcr, 'Reopened image verified');
  await shot('checklist-pptx-58-reopened-picture-ocr-correction');
  const originalCount = (await objects()).length;
  await hit('close the editable OCR result', '.office-slide-ocr[open] button[aria-label="关闭"]');
  assert.equal((await objects()).length, originalCount);
  await hit('select the picture again', image);
  await tab('图片工具');
  await recognize();
  await until(() => evaluate(ui(pictureOcr) + '?.value.toLowerCase().includes(' + JSON.stringify(title) + ')'), 'wait for OCR');
  await appendCorrection(pictureOcr, 'Explicit correction');
  await hit('confirm OCR as editable text', '.office-slide-ocr[open] button[aria-label="插入为文本框"]');
  await until(async ()=>(await objects()).some(s=>s.type==='shape' && s.text?.includes('Explicit correction')), 'insert the confirmed corrected text');
  assert.equal((await objects()).length, originalCount + 1);
  assert.equal((await objects()).find(s=>s.id===picture.id).resourceId,picture.resourceId);
  await hit('undo only the new text', '.office-quick-actions button[aria-label="撤销"]:not(:disabled)');
  await until(async ()=>(await objects()).length===originalCount, 'retain the picture on undo');
  if (savedChecklistSamples) copyFileSync(join(project, name), join(output, 'pptx-58-annotated-capture-desktop-reopened.pptx'));
  const history = label => hit(label, '.office-quick-actions button[aria-label="'+label+'"]:not(:disabled)');
  const cropShape = value => evaluate(`(() => {
    const select = ${ui(modal + ' select[aria-label="截图形状"]')};
    select.value=${JSON.stringify(value)};
    select.dispatchEvent(new Event('change', { bubbles:true }));
    return select.value;
  })()`);
  await startCapture();
  await toolbar('识别截图文字');
  await until(() => evaluate(ui(availableText) + '?.value.toLowerCase().includes(' + JSON.stringify(title) + ')'), 'OCR inside capture');
  await appendCorrection(availableText, 'Reviewed capture words');
  await toolbar('插入为文本框');
  const written = () => objects().then(list=>list.find(s=>s.type==='shape' && s.text?.includes('Reviewed capture words')));
  await until(written,'corrected capture becomes editable text');
  await history('撤销');
  await until(async () => !(await written()),'undo corrected capture');
  await history('重做');
  await until(written,'redo corrected capture');
  const deck = await document();
  const regions=[];
  for (const variant of ['rect','ellipse','rounded','free']) {
    const old = await objects();
    const points = variant==='free' ? [[.2,.4],[.4,.2],[.6,.4],[.4,.6],[.2,.4]] : [[.6,.6],[.2,.2]];
    for (const cancel of [true,false]) {
      await startCapture();
      assert.equal(await cropShape(variant),variant);
      if (variant==='free') assert.ok(await evaluate(ui(button('插入当前页')) + '.disabled'));
      await drag(points);
      await until(() => evaluate('!' + ui(button('插入当前页')) + '.disabled'), 'valid selected area '+variant);
      if (cancel) {
        await toolbar('关闭');
        await until(()=>evaluate('!' + ui(modal)), 'dismiss the capture');
        assert.deepEqual(await objects(), old);
      } else await toolbar('插入当前页');
    }
    const added = await until(async ()=>(await objects()).find(o=>o.type==='image' && !old.some(p=>p.id===o.id)), 'insert '+variant);
    for (const [field,expected] of Object.entries({x:.2,y:.2,width:.4,height:.4})) {
      const actual = added.bounds[field] / deck.slideSize[['x','width'].includes(field)?'width':'height'];
      assert.ok(Math.abs(actual-expected)<.005, JSON.stringify({variant,field,actual,expected}));
    }
    await history('撤销');
    await until(async ()=>(await objects()).length===old.length,'undo '+variant);
    await history('重做');
    await until(async ()=>(await objects()).some(o=>o.resourceId===added.resourceId),'redo '+variant);
    regions.push({variant,bounds:added.bounds,resource:added.resourceId,id:added.id});
  }
  await saveDocument();
  await reopenSavedOffice(name,page);
  const reopened = unzipSync(readFileSync(join(project,name)));
  assert.ok(await written());
  for (const item of regions) {
    const current = (await objects()).find(o=>o.id===item.id);
    assert.deepEqual(current.bounds,item.bounds);
    assert.equal(current.resourceId,item.resource);
    const img=await loadImage(reopened[item.resource]);
    const pixels=createCanvas(img.width,img.height).getContext('2d');
    pixels.drawImage(img,0,0);
    const alpha = (x,y)=>pixels.getImageData(Math.floor(x*img.width),Math.floor(y*img.height),1,1).data[3];
    item.size=[img.width,img.height];
    item.alpha=[alpha(.01,.01),alpha(.5,.5),alpha(.17,.17)];
    assert.deepEqual(item.alpha, [item.variant==='rect'?255:0,255,item.variant==='free'?0:255]);
  }
  assert.deepEqual(reopened['ppt/slides/slide2.xml'],original['ppt/slides/slide2.xml']);
  if (savedChecklistSamples) {
    copyFileSync(join(project,name),join(output,'pptx-58-regions.pptx'));
    writeFileSync(join(output,'capture-regions.json'), JSON.stringify(regions,null,2)+'\n');
  }
  await toggleMax(false);
  passed('PPTX-E209', 'PPTX-E262', 'PPTX-E315', 'PPTX-E316', 'PPTX-E317', 'PPTX-E318', 'PPTX-E319',
    'PPTX-E320', 'PPTX-E321', 'PPTX-E322');
}
