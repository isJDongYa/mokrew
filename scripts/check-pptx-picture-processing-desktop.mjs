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

const name = 'pptx-80-native-picture-processing.pptx';
const labelImage = 'pptx-80-background-inspection.png';
const aerialImage = 'pptx-80-aerial-photo.jpg';
export const pptxPictureProcessingFixtures = [name,labelImage,aerialImage];
const paperColor = [241,232,215];
const colorKey = [225,51,115];
const foreground = [43,48,73];
const enclosed = [16,136,151];
const close = (pixel,color,tolerance=8) => color.every((channel,index) => Math.abs(channel-pixel[index])<=tolerance);

export async function checkPptxPictureProcessingDesktop(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, hit, ui, resize, shot,
    waitForForm, project, savedChecklistSamples, passed, activeDocument, host, call } = context;
  const path = join(project,name);
  const original = unzipSync(readFileSync(path));
  const sourceAerialPart = 'ppt/media/original-inspection-aerial.jpg';
  const originalBackgroundPart = 'ppt/media/background-inspection.png';
  const surface = '.document-body .slide-surface';
  const paper = page => surface + '[data-document-page="' + page + '"]:not([hidden])';
  const shape = (page,id) => paper(page) + ' [data-slide-text-object="slide:' + id + '"]';
  const ribbon = '.document-ribbon:not([hidden]) ';
  const button = title => ribbon + 'button[aria-label=' + JSON.stringify(title) + ']:not(:disabled)';
  const deck = async () => (await host.runtime.dispatch('document.preview',{id:await activeDocument()})).content.presentation;
  const item = async (page,id) => (await deck()).slides[page-1].elements.find(item => item.id === String(id));
  const edit = async () => hit('enter picture editing','button.document-mode[aria-label="编辑"]');

  async function jump(page) {
    await hit('show slide ' + page,'.office-nav [data-slide-number="' + page + '"]');
    await until(() => evaluate('Boolean(' + ui(paper(page)) + ')'),'slide ' + page + ' is visible');
  }
  async function choose(page,id) {
    await hit('select picture ' + page + '.' + id,shape(page,id) + '[data-slide-shape]');
    await hit('open picture format',ribbon + '[role=tab][data-office-tab=picture]');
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
    await until(() => evaluate('Boolean(document.querySelector(".form-popover form"))'),'picture form opens');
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
  async function verifyAlpha() {
    await until(async () => {
      const [key,paint] = await points(shape(1,4),[[.09,.12],[.3,.45]]);
      return close(key,paperColor) && close(paint,[48,103,148]);
    },'exact color key reveals underlying authored shape and keeps foreground');
    await until(async () => {
      const [outer,inner,subject] = await points(shape(1,5),[[.09,.12],[.49,.47],[.33,.46]]);
      return close(outer,paperColor) && close(inner,enclosed) && close(subject,foreground);
    },'processed image clears the edge-connected background and preserves enclosed matching color');
  }

  await resize(1710,1040);
  await openOffice(name,paper(1));
  await edit();
  await until(async () => close((await points(shape(1,4),[[.09,.12]]))[0],colorKey),'authored key color is visible before applying transparency');
  await choose(1,4);
  await form('设置透明色',{'目标颜色':'#e13373','匹配不透明度 (%)':100});
  await until(async () => (await item(1,4)).pictureEffects.some(effect=>effect.kind==='clrChange'),'native color key is committed');
  await until(async () => close((await points(shape(1,4),[[.09,.12]]))[0],paperColor),'selected RGB color becomes transparent on canvas');

  await choose(1,5);
  const before = await item(1,5);
  await hit('open background removal preview',button('移除图片背景'));
  const preview = 'dialog.office-picture-background[open]';
  const previewCanvas = ui(preview + ' canvas');
  await until(() => evaluate('Boolean(' + previewCanvas + ')'),'background preview opens');
  assert.equal((await item(1,5)).resourceId,before.resourceId);
  const inspectPreview = boundary => evaluate(`(() => {
    const canvas = ${previewCanvas};
    const context = canvas.getContext('2d');
    const { data } = context.getImageData(0,0,canvas.width,canvas.height);
    const first = Array.from(data.slice(0,4));
    const at = (180*canvas.width+245)*4;
    const island = Array.from(data.slice(at,at+4));
    let outline=0;
    for (let idx=0; idx<data.length; idx+=4) if (data[idx]===230 && data[idx+1]===25 && data[idx+2]===127) outline++;
    return { first,island,outline,boundary:${boundary} };
  })()`);
  const marked = await inspectPreview(true);
  assert.ok(marked.outline>300 && marked.first[0]>75,JSON.stringify(marked));
  await shot('checklist-pptx-80-picture-background-boundary-preview');
  await hit('toggle preview from boundary to transparency',preview + ' input[type=checkbox]');
  await until(async () => (await inspectPreview(false)).first[3]===0,'transparent preview clears edge-connected background before applying');
  assert.ok(close((await inspectPreview(false)).island,enclosed));
  assert.equal((await item(1,5)).resourceId,before.resourceId);
  await hit('apply the previewed background mask',preview + ' button[aria-label="应用到图片"]');
  await until(async () => (await item(1,5)).resourceId!==before.resourceId,'background removal updates the embedded source through native picture AST');
  await verifyAlpha();
  await shot('checklist-pptx-80-picture-color-key-and-background-output');

  await jump(2);
  const source = await item(2,4);
  const parallel = await item(2,5);
  assert.equal(source.resourceId,parallel.resourceId);
  await choose(2,4);
  await form('压缩选中图片',{'最长边（像素）':640,'JPEG 品质 (%)':56});
  await until(async () => (await item(2,4)).resourceId!==source.resourceId,'compression replaces only the selected image source');
  const compressed = await item(2,4);
  assert.deepEqual(compressed.naturalSize,{width:640*9525,height:360*9525});
  assert.deepEqual(compressed.bounds,source.bounds);
  assert.equal((await item(2,5)).resourceId,parallel.resourceId);
  await until(async () => {
    const [first] = await points(shape(2,4),[[.48,.44]]);
    const [sibling] = await points(shape(2,5),[[.48,.44]]);
    return Math.max(first[0],first[1],first[2])-Math.min(first[0],first[1],first[2])>15 && close(first,sibling,25);
  },'compressed and original photographs both render on their original frames');
  await shot('checklist-pptx-80-selected-photo-compression');

  const cleanupFirst = process.env.MOKREW_PPTX_SCENARIO === 'pictureCleanup';
  if (cleanupFirst) {
    await saveDocument();
    assert.equal(unzipSync(readFileSync(path))[originalBackgroundPart],undefined);
    if (savedChecklistSamples) copyFileSync(path,join(savedChecklistSamples,'pptx-80-before-import.pptx'));
    passed('Unreferenced picture is discarded when saved before importing the same image');
  }
  await jump(3);
  await hit('open the inserts tab',ribbon + '[role=tab][data-office-tab=insert]');
  await hit('import multiple pictures as slides',button('图片逐页导入'));
  const picker = '.path-picker[open]';
  const address = ui(picker + ' .path-picker-toolbar input');
  const row = file => ui(picker + ' .path-picker-row[data-path=' + JSON.stringify(join(project,file)) + ']');
  await until(() => evaluate('Boolean(' + address + ')'),'picture import picker opens');
  await evaluate('(() => { const input = ' + address + '; const target = ' + JSON.stringify(project) +
    '; if (input.value !== target) { input.value = target; input.form.requestSubmit() } })()');
  await until(() => evaluate(row(labelImage) + '?.closest("[aria-busy]")?.getAttribute("aria-busy") === "false" && Boolean(' +
    row(aerialImage) + ')'),'import picker has finished listing the two test1 assets');
  await evaluate(row(labelImage) + '.click(); ' + row(aerialImage) + '.dispatchEvent(new MouseEvent("click",{ bubbles:true, metaKey:true }))');
  await hit('confirm two selected pictures', picker + ' .path-picker-accept:not(:disabled)');
  await until(async () => (await deck()).slides.length===6,'each selected picture creates one native slide');
  const importedPages=(await deck()).slides;
  assert.deepEqual(importedPages.slice(3,5).map(page=>page.name),[labelImage,aerialImage]);
  await until(()=>evaluate('Boolean('+ui(paper(4))+' && '+ui('.office-nav [data-slide-number="4"][aria-current="page"]')+')'),
    'the first imported picture becomes active after the original third slide');
  const checkImported = async () => {
    for (const [page,expected] of [[4,labelImage],[5,aerialImage]]) {
      await jump(page);
      const selected = (await deck()).slides[page-1];
      assert.equal(selected.name,expected,JSON.stringify((await deck()).slides.map(s=>[s.id,s.name])));
      assert.equal(selected.elements.length,1);
      const [picture] = selected.elements;
      assert.equal(picture.name,expected);
      await until(() => evaluate('Boolean(' + ui(shape(page,picture.id)+' img[src]') + ')'),'imported picture resource renders');
      const spot = page===4 ? [.49,.47] : [.48,.44];
      await until(async () => {
        const [pixel] = await points(shape(page,picture.id),[spot]);
        return page===4 ? close(pixel,enclosed) : Math.max(pixel[0],pixel[1],pixel[2])-Math.min(pixel[0],pixel[1],pixel[2])>15;
      },'actual imported image paints on slide ' + page);
    }
  };
  await checkImported();
  await shot('checklist-pptx-80-picture-imported-to-individual-slides');
  await saveDocument();
  const saved = unzipSync(readFileSync(path));
  assert.match(strFromU8(saved['ppt/slides/slide1.xml']),/<a:clrChange[^>]*useA="1"[^>]*>/u);
  assert.doesNotMatch(strFromU8(saved['ppt/slides/_rels/slide1.xml.rels']), /background-inspection\.png/u);
  // Picture import reuses identical media already available in the package.
  const importedBackground = (await deck()).slides[3].elements[0].resourceId;
  if (!cleanupFirst) assert.equal(importedBackground,originalBackgroundPart);
  assert.equal((await deck()).slides[4].elements[0].resourceId,sourceAerialPart);
  for (const part of [originalBackgroundPart,sourceAerialPart]) {
    const matching = Object.keys(saved).filter(name=>name.startsWith('ppt/media/') && Buffer.from(saved[name]).equals(Buffer.from(original[part])));
    assert.deepEqual(matching,[part===originalBackgroundPart ? importedBackground : part]);
  }
  assert.ok(strFromU8(saved['ppt/slides/_rels/slide5.xml.rels']).includes('../'+importedBackground.slice(4)));
  assert.ok(Buffer.from(saved[sourceAerialPart]).equals(Buffer.from(original[sourceAerialPart])));
  assert.ok(saved[compressed.resourceId].byteLength < saved[sourceAerialPart].byteLength*.38);
  const edited = saved[(await item(1,5)).resourceId];
  const decoded = await loadImage(Buffer.from(edited));
  const bitmap = createCanvas(decoded.width,decoded.height);
  const context2d = bitmap.getContext('2d');
  context2d.drawImage(decoded,0,0);
  assert.equal(context2d.getImageData(11,12,1,1).data[3],0);
  assert.ok(close(context2d.getImageData(245,180,1,1).data,enclosed));
  for (const [part,data] of Object.entries(original)) {
    if (['[Content_Types].xml','ppt/slides/slide1.xml','ppt/slides/_rels/slide1.xml.rels','ppt/slides/slide2.xml',
      'ppt/slides/_rels/slide2.xml.rels',originalBackgroundPart,'ppt/presentation.xml','ppt/_rels/presentation.xml.rels'].includes(part)) continue;
    assert.ok(Buffer.from(saved[part]).equals(Buffer.from(data)),part);
  }
  await reopenSavedOffice(name,surface);
  await edit();
  await jump(1);
  await verifyAlpha();
  await jump(2);
  assert.equal((await item(2,4)).resourceId,compressed.resourceId);
  assert.equal((await item(2,5)).resourceId,sourceAerialPart);
  await checkImported();
  await shot('checklist-pptx-80-picture-processing-saved-reopened');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(path,join(savedChecklistSamples,'pptx-80-picture-processing-desktop-reopened.pptx'));
  }
  passed('PPTX-E188','PPTX-E192','PPTX-E195','PPTX-E196');
}
