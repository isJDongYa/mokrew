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
import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync, strFromU8 } from 'fflate';
import { createCanvas, loadImage } from '@napi-rs/canvas';

const name = 'pptx-73-native-shape-picture-appearance.pptx';
const bitmap = 'pptx-73-shape-picture-fill-source.png';
export const pptxShapeAppearanceFixtures = [name,bitmap];

const regions = [
  { id:4, title:'形状阴影', kind:'outerShdw', marker:'data-shape-shadow', x:1.12, y:.5, values:{
    '半径（pt）':8,'效果颜色':'#19263b','不透明度 (%)':85,'距离（pt）':22,'方向（°）':0,
  }, check:(before,after) => before[0]-after[0]>60 && before[1]-after[1]>60 },
  { id:5, title:'形状软边', kind:'softEdge', marker:'data-shape-soft-edge', x:.05, y:.45, values:{
    '半径（pt）':16,
  }, check:(before,after) => after[0]-before[0]>70 && after[1]-before[1]>35 },
  { id:6, title:'形状辉光', kind:'glow', marker:'data-shape-glow', x:-.07, y:.5, values:{
    '半径（pt）':22,'效果颜色':'#e1184a','不透明度 (%)':100,
  }, check:(before,after) => before[1]-after[1]>35 && after[0]-after[1]>25 },
  { id:7, title:'形状倒影', kind:'reflection', marker:'data-shape-reflection', x:.5, y:1.25, values:{
    '半径（pt）':2,'不透明度 (%)':65,'距离（pt）':4,'倒影范围 (%)':60,
  }, check:(before,after) => before[0]-after[0]>35 && after[2]-after[0]>20 },
];
const colors = [[217,69,80],[28,146,114],[53,93,178],[218,180,66]];
const close = (pixel,color,tolerance=5) => color.every((channel,index) => Math.abs(channel-pixel[index]) <= tolerance);

export async function checkPptxShapeAppearanceDesktop(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, hit, ui, resize, shot,
    waitForForm, project, savedChecklistSamples, passed, activeDocument, host, call } = context;
  const path = join(project,name), picture = join(project,bitmap);
  const original = unzipSync(readFileSync(path));
  const originalImage = readFileSync(picture);
  const surface = '.document-body .slide-surface';
  const paper = page => surface + '[data-document-page="' + page + '"]:not([hidden])';
  const shape = (page,id) => paper(page) + ' [data-slide-text-object="slide:' + id + '"]';
  const ribbon = '.document-ribbon:not([hidden]) ';
  const button = title => ribbon + 'button[aria-label=' + JSON.stringify(title) + ']:not(:disabled)';
  const deck = async () => (await host.runtime.dispatch('document.preview',{id:await activeDocument()})).content.presentation;
  const item = async (page,id) => (await deck()).slides[page-1].elements.find(item => item.id === String(id));
  const choose = async (page,id) => {
    await hit('select drawing object ' + id,shape(page,id) + '[data-slide-shape]');
    await hit('open object format',ribbon + '[role=tab][data-office-tab=shape]');
  };
  const jump = async page => {
    await hit('show slide ' + page,'.office-nav [data-slide-number="' + page + '"]');
    await until(() => evaluate('Boolean(' + ui(paper(page)) + ')'),'slide ' + page + ' is visible');
  };
  const edit = async () => hit('edit drawing objects','button.document-mode[aria-label="编辑"]');
  async function frame(selector) {
    return evaluate('(() => { const node = ' + ui(selector) + '; const rect = node.getBoundingClientRect(); return rect.toJSON() })()');
  }
  async function pixels() {
    const screenshot = await call('Page.captureScreenshot',{format:'png'});
    const image = await loadImage(Buffer.from(screenshot.data,'base64'));
    const canvas = createCanvas(image.width,image.height);
    const ctx = canvas.getContext('2d');
    ctx.drawImage(image,0,0);
    return ctx;
  }
  async function spots(selector, positions) {
    const rect = await frame(selector);
    const ctx = await pixels();
    return positions.map(([x,y]) => [...ctx.getImageData(Math.round(rect.x+rect.width*x),Math.round(rect.y+rect.height*y),1,1).data]);
  }
  async function form(caption,values) {
    await hit(caption,button(caption));
    await until(() => evaluate('Boolean(document.querySelector(".form-popover form"))'),'effect form opens');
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
  async function pickPicture(caption) {
    await hit('open the shape picture-fill menu',button('形状图片填充'));
    await until(() => evaluate('Array.from(document.querySelectorAll("button")).some(node => node.textContent.trim() === ' + JSON.stringify(caption) + ')'),
      'the picture fill menu shows the requested placement');
    await evaluate('Array.from(document.querySelectorAll("button")).find(node => node.textContent.trim() === ' + JSON.stringify(caption) + ').click()');
    const picker = '.path-picker[open]';
    const address = ui(picker + ' .path-picker-toolbar input');
    const row = ui(picker + ' .path-picker-row[data-path=' + JSON.stringify(picture) + ']');
    await until(() => evaluate('Boolean(' + address + ')'),'shape picture fill opens desktop picker');
    await evaluate('(() => { const input = ' + address + '; const target = ' + JSON.stringify(project) +
      '; if (input.value !== target) { input.value = target; input.form.requestSubmit() } })()');
    await until(() => evaluate(row + '?.closest("[aria-busy]")?.getAttribute("aria-busy") === "false"'),
      'desktop picker has finished listing the fixture PNG');
    await evaluate(row + '.click()');
    await hit('accept the selected fixture PNG', picker + ' .path-picker-accept:not(:disabled)');
    await until(() => evaluate('!' + ui(picker)),'picture selected for shape fill');
  }
  async function verifyPicturePaint() {
    await until(() => evaluate('Boolean(' + ui(shape(2,4) + ' svg pattern image[href]') + ') && Boolean(' +
      ui(shape(2,5) + ' svg pattern image[href]') + ')'),'both native DrawingML fills paint their embedded image');
    await until(async () => {
      const stretch = await spots(shape(2,4),[[.3,.3],[.7,.3],[.3,.7],[.7,.7]]);
      return stretch.every((pixel,index) => close(pixel,colors[index]));
    },'stretch mode renders four distinct source quadrants within the ellipse');
    await until(async () => {
      const { x,y,width,height } = await frame(shape(2,5));
      const ctx = await pixels();
      const data = ctx.getImageData(Math.round(x+width*.2),Math.round(y+height*.2),Math.round(width*.6),Math.round(height*.6)).data;
      const counts = colors.map(() => 0);
      for (let at=0; at<data.length; at+=16) for (const [index,color] of colors.entries()) {
        if (close(data.subarray(at,at+4),color)) counts[index]++;
      }
      return counts.every(count => count >= 60);
    },'tile mode repeats all four bitmap colors inside the hexagon contour');
  }

  await resize(1700,1050);
  await openOffice(name,paper(1));
  await edit();
  for (const marker of regions) {
    await choose(1,marker.id);
    const selector = shape(1,marker.id);
    const location = [[marker.x,marker.y]];
    const [before] = await spots(selector,location);
    await form(marker.title,marker.values);
    await until(async () => (await item(1,marker.id)).effects[0]?.type === marker.kind,marker.kind + ' is a native effect');
    await until(() => evaluate('Boolean(' + ui(selector + ' [' + marker.marker + ']') + ')'),marker.kind + ' draws its effect geometry');
    const [after] = await spots(selector,location);
    assert.ok(marker.check(before,after),JSON.stringify({kind:marker.kind,before,after}));
  }
  await shot('checklist-pptx-73-shape-effects-editing');
  await jump(2);
  await choose(2,4);
  await pickPicture('选择图片并拉伸');
  await until(async () => (await item(2,4)).fill.mode === 'stretch','stretch fill commits in the presentation AST');
  await choose(2,5);
  await pickPicture('选择图片并平铺');
  await until(async () => (await item(2,5)).fill.mode === 'tile','tile fill commits in the presentation AST');
  await verifyPicturePaint();
  await shot('checklist-pptx-73-object-picture-fills');
  await saveDocument();
  const saved = unzipSync(readFileSync(path));
  for (const [part,data] of Object.entries(original)) {
    if (['ppt/slides/slide1.xml','ppt/slides/slide2.xml','ppt/slides/_rels/slide2.xml.rels','[Content_Types].xml'].includes(part)) continue;
    assert.ok(Buffer.from(saved[part]).equals(Buffer.from(data)),part);
  }
  const slide1 = strFromU8(saved['ppt/slides/slide1.xml']);
  const slide2 = strFromU8(saved['ppt/slides/slide2.xml']);
  for (const marker of regions) assert.match(slide1,new RegExp('<a:' + marker.kind + '\\b'));
  assert.match(slide2,/<a:blipFill>.*?<a:stretch><a:fillRect\s*\/><\/a:stretch><\/a:blipFill>/u);
  assert.match(slide2,/<a:blipFill>.*?<a:tile sx="100000" sy="100000"/u);
  for (const id of [4,5]) assert.ok(Buffer.from(saved[(await item(2,id)).fill.partPath]).equals(originalImage));
  await reopenSavedOffice(name,paper(1));
  for (const marker of regions) {
    await until(() => evaluate('Boolean(' + ui(shape(1,marker.id) + ' [' + marker.marker + ']') + ')'),'effect survives reopen: ' + marker.kind);
  }
  await shot('checklist-pptx-73-shape-effects-reopened');
  await edit();
  await jump(2);
  await verifyPicturePaint();
  await shot('checklist-pptx-73-shape-picture-fill-reopened');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(path,join(savedChecklistSamples,'pptx-73-shape-appearance-desktop-reopened.pptx'));
  }
  const measured=[];
  const inspect = async changed => {
    await until(async () => ((await item(2,4)).fill.transparency===50) === changed,'shape fill history');
    const current=(await item(2,4)).fill;
    assert.equal(current.sourceBounds.l,changed?50:0);
    const sample=[[.3,.3],[.7,.3],[.3,.7],[.7,.7]];
    const expected=changed ? [colors[1],colors[1],colors[3],colors[3]].map(rgb =>
      rgb.map((v,i)=>(v+[251,251,246][i])/2)) : colors;
    let actual;
    await until(async () => {
      actual=await spots(shape(2,4),sample);
      return actual.every((pixel,index)=>close(pixel,expected[index],7));
    },'actual pixels of cropped and half-transparent picture fill, state '+changed);
    measured.push({changed,current,actual});
  };
  await choose(2,4);
  await form('调整图片填充',{'左侧裁切 (%)':50,'填充透明度 (%)':50});
  await inspect(true);
  for(const [name,changed] of [['撤销',false],['重做',true]]){
    await hit(name,'.office-quick-actions button[aria-label="'+name+'"]:not(:disabled)');
    await inspect(changed);
  }
  await saveDocument();
  await reopenSavedOffice(name,paper(1));
  await edit();
  await jump(2);
  await inspect(true);
  if (savedChecklistSamples) {
    copyFileSync(path,join(savedChecklistSamples,'picture-fill-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples,'picture-fill.json'),JSON.stringify(measured,null,2)+'\n');
  }
  passed('PC-131');
  passed('PPTX-E178','PPTX-E181','PPTX-E182','PPTX-E183','PPTX-E184');
}
