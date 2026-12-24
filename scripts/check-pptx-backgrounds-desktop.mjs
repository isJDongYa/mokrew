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
import { copyFileSync, existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { createCanvas, loadImage } from '@napi-rs/canvas';

const name = 'pptx-56-native-background-picture-and-pattern.pptx';
export const pptxBackgroundFixtures = [name];

const close = (pixel, expected, tolerance = 4) => expected.every((value, index) => Math.abs(pixel[index] - value) <= tolerance);

export async function checkPptxBackgroundsDesktop(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, hit, ui, resize, shot,
    waitForForm, project, savedChecklistSamples, passed, activeDocument, host, call } = context;
  const paper = page => '.document-body .slide-surface[data-document-page="' + page + '"]:not([hidden])';
  const pixmap = async bytes => {
    const image = await loadImage(bytes);
    const canvas = createCanvas(image.width, image.height);
    const ctx = canvas.getContext('2d');
    ctx.drawImage(image, 0, 0);
    return { width: image.width, height: image.height, ctx };
  };
  const colors = async (page, expected) => until(async () => {
    const bounds = await evaluate(`(() => {
      const element = ${ui(paper(page))};
      if (!element) return;
      const surface = element.getBoundingClientRect();
      const viewport = element.closest('.document-body').getBoundingClientRect();
      const left = Math.ceil(Math.max(surface.left, viewport.left)) + 8;
      const top = Math.ceil(Math.max(surface.top, viewport.top)) + 8;
      const right = Math.floor(Math.min(surface.right, viewport.right)) - 8;
      const bottom = Math.floor(Math.min(surface.bottom, viewport.bottom)) - 8;
      return { x: left, y: top, width: right - left, height: bottom - top };
    })()`);
    if (!bounds || bounds.width < 100 || bounds.height < 100 || bounds.x < 0 || bounds.y < 0) return false;
    const screenshot = await call('Page.captureScreenshot', { format: 'png' });
    const { ctx } = await pixmap(Buffer.from(screenshot.data, 'base64'));
    const bytes = ctx.getImageData(bounds.x, bounds.y, bounds.width, bounds.height).data;
    const counts = expected.map(() => 0);
    for (let at = 0; at < bytes.length; at += 16) {
      const pixel = bytes.subarray(at, at + 4);
      for (const [index, value] of expected.entries()) if (close(pixel, value, 9)) counts[index]++;
    }
    return counts.every(count => count > 300);
  }, 'slide ' + page + ' paints ' + expected.map(color => color.join(',')).join(' and '));
  const part = join(project, name);
  const alternate = join(project, 'alternate-background.png');
  writeFileSync(alternate, unzipSync(readFileSync(part))['ppt/media/alternate-background.png']);

  const action = label => '.document-ribbon:not([hidden]) button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)';
  const deck = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation;
  const fill = async page => (await deck()).slides[page - 1].background.fill;
  const agent = async page => (await host.runtime.dispatch('document.preview', { id: await activeDocument(),
    view: 'pptx-agent-ast', selector: { scope: 'slide', page } })).content.pptx.slide;
  const tileReflected = () => until(() => evaluate(`(() => {
    const tile = ${ui(paper(2))};
    return tile?.dataset.slideBackground === 'tile'
      && decodeURIComponent(tile.style.backgroundImage).includes('scale(-1 1)');
  })()`), 'native texture is reflected in its painted repetition');
  const editDesign = async () => {
    await hit('edit presentation backgrounds', 'button.document-mode[aria-label="编辑"]');
    await until(() => evaluate('Boolean(' + ui('.document-mode[aria-label="只读"]:not([aria-busy])') + ')'), 'finish restoring the editable backgrounds');
    await hit('open design tab', '[role=tab][aria-label="设计"]');
  };
  const select = async page => {
    const thumbnail = '.office-nav [data-slide-number="' + page + '"]';
    await hit('select slide ' + page, thumbnail);
    await until(() => evaluate(ui(thumbnail) + '?.getAttribute("aria-current") === "page" && Boolean(' + ui(paper(page)) + ')'),
      'slide ' + page + ' is visible and active');
  };
  const form = async (label, fields) => {
    await hit(label, action(label));
    await evaluate(`(() => {
      const panel = document.querySelector('.form-popover form');
      const values = ${JSON.stringify(fields)};
      for (const control of panel.querySelectorAll('[aria-label]')) {
        const label = control.getAttribute('aria-label');
        if (Object.hasOwn(values, label)) control.value = values[label];
      }
      panel.requestSubmit();
    })()`);
    await waitForForm();
  };
  const pick = async label => {
    await hit(label, action(label));
    const picker = '.path-picker[open]';
    const address = ui(picker + ' .path-picker-toolbar input');
    const row = ui(picker + ' .path-picker-row[data-path=' + JSON.stringify(alternate) + ']');
    await until(() => evaluate('Boolean(' + address + ')'), 'desktop background image picker opens');
    await evaluate(`(() => { const address = ${address}; address.value = ${JSON.stringify(project)}; address.form.requestSubmit() })()`);
    await until(() => evaluate('Boolean(' + row + ')'), 'picker lists packaged test1 bitmap');
    await until(() => evaluate('!' + address + '.disabled'), 'finish browsing the background folder');
    await evaluate(row + '.click()');
    const accept = ui(picker + ' .path-picker-accept');
    await until(() => evaluate('!' + accept + '.disabled'), 'enable the selected local background bitmap');
    await evaluate(accept + '.click()');
    await until(async () => {
      const error = await evaluate(`${ui(picker + ' .path-picker-error')}?.textContent`);
      if (error) throw Error('Background selection failed: '+error);
      return evaluate('!' + ui(picker));
    }, 'selected background bitmap opens');
  };

  await resize(1780, 1100);
  await openOffice(name, paper(1));
  await hit('show one complete slide', '.document-reading-controls button[aria-label="单页查看"]');
  await hit('fit the entire slide', '.document-reading-controls button[aria-label="适应整页"]');
  await colors(1, [[206,35,75], [37,129,91], [40,88,191], [230,185,59]]);
  await editDesign();
  await pick('图片填充');
  await until(async () => (await fill(1)).partPath !== 'ppt/media/background-quadrants.png', 'import becomes a slide image relationship');
  assert.equal((await agent(1)).authoredBackground.fill.mode, 'stretch');
  await colors(1, [[218,79,54], [15,124,106], [199,149,27], [18,60,113]]);
  await shot('checklist-pptx-56-native-background-picture');

  const output = savedChecklistSamples ?? project;
  mkdirSync(output, { recursive: true });
  await call('Page.setDownloadBehavior', { behavior: 'allow', downloadPath: output });
  const exported = join(output, 'Picture background-background.png');
  assert.ok(!existsSync(exported),'background export target is new');
  const pngEnd=Buffer.from('0000000049454e44ae426082','hex');
  let downloaded;
  try {
    await hit('save rendered background as PNG', action('保存背景为图像'));
    await until(() => {
      // Chromium may create an empty destination before the download completes.
      if (!existsSync(exported)) return false;
      const bytes=readFileSync(exported);
      if (!bytes.subarray(-pngEnd.length).equals(pngEnd)) return false;
      downloaded=bytes;
      return true;
    }, 'desktop finishes the selected background PNG');
  } finally { await call('Page.setDownloadBehavior', { behavior: 'default' }) }
  const image = await pixmap(downloaded);
  assert.deepEqual([image.width, image.height], [1280, 720]);
  assert.ok(close(image.ctx.getImageData(12, 12, 1, 1).data, [218,79,54,255]));
  assert.ok(close(image.ctx.getImageData(1268, 708, 1, 1).data, [18,60,113,255]));

  await select(2);
  await colors(2, [[170,40,80], [18,139,118], [56,66,173], [228,173,46]]);
  await form('调整纹理平铺', {
    '水平比例（%）': '200', '垂直比例（%）': '175', '水平偏移（pt）': '2', '垂直偏移（pt）': '-1',
    '对齐方式': 'ctr', '交替翻转': 'x',
  });
  assert.deepEqual((await fill(2)).tile, { scaleX: 200, scaleY: 175, offsetX: 25400, offsetY: -12700, alignment: 'ctr', flip: 'x' });
  assert.equal((await agent(2)).authoredBackground.fill.tile.scaleX, 200);
  await colors(2, [[170,40,80], [18,139,118], [56,66,173], [228,173,46]]);
  await tileReflected();
  await shot('checklist-pptx-56-native-background-texture');

  await select(3);
  await colors(3, [[66,35,91], [233,242,221]]);
  await form('图案填充', { '图案': 'ltDnDiag', '前景色': '#7a1943', '背景色': '#e0f3ea' });
  assert.equal((await fill(3)).preset, 'ltDnDiag');
  assert.equal((await agent(3)).authoredBackground.fill.foreground.color, '#7A1943');
  await colors(3, [[122,25,67], [224,243,234]]);
  await shot('checklist-pptx-56-native-background-pattern');
  await saveDocument();
  const beforeRemoval = unzipSync(readFileSync(part));
  assert.match(Buffer.from(beforeRemoval['ppt/slides/slide2.xml']).toString(), /<a:tile sx="200000" sy="175000" tx="25400" ty="-12700"/u);
  assert.match(Buffer.from(beforeRemoval['ppt/slides/slide3.xml']).toString(), /<a:pattFill prst="ltDnDiag"/u);
  if (savedChecklistSamples) copyFileSync(part, join(output, 'pptx-56-backgrounds-desktop-before-removal.pptx'));

  await reopenSavedOffice(name, paper(1));
  await select(1);
  const inserted = (await fill(1)).partPath;
  await colors(1, [[218,79,54], [15,124,106], [199,149,27], [18,60,113]]);
  await editDesign();
  await hit('remove the selected image background', action('移除背景图片'));
  await until(async () => (await deck()).slides[0].backgroundOrigin === 'layout', 'removing picture restores native layout background');
  assert.equal((await agent(1)).authoredBackground, undefined);
  const color = (await fill(1)).color;
  await colors(1, [Array.from(Buffer.from(color.slice(1), 'hex'))]);
  await saveDocument();
  const bytes = unzipSync(readFileSync(part));
  assert.equal(bytes[inserted], undefined);
  assert.ok(bytes['ppt/media/background-quadrants.png']);
  await reopenSavedOffice(name, paper(1));
  await colors(1, [Array.from(Buffer.from(color.slice(1), 'hex'))]);
  await shot('checklist-pptx-56-native-background-removed-reopened');
  await editDesign();
  await select(2);
  await colors(2, [[170,40,80], [18,139,118], [56,66,173], [228,173,46]]);
  assert.equal((await fill(2)).tile.flip, 'x');
  await tileReflected();
  await select(3);
  await colors(3, [[122,25,67], [224,243,234]]);
  await select(4);
  await colors(4, [[206,35,75], [37,129,91], [40,88,191], [230,185,59]]);
  if (savedChecklistSamples) copyFileSync(part, join(output, 'pptx-56-backgrounds-desktop-reopened.pptx'));
  passed('PPTX-E084', 'PPTX-E085', 'PPTX-E086', 'PPTX-E087', 'PPTX-E088');
}
export const pptxBackgroundExportFixtures=['pptx-34-native-picture-batch-and-export.pptx'];
export async function checkPptxBackgroundExportDesktop(context) {
  const {pptxGuideDesktopDriver}=await import('./check-pptx-slide-guides-desktop.mjs');
  const {readdirSync}=await import('node:fs');
  const g=pptxGuideDesktopDriver(context);
  const {hit,call,ui,evaluate,until,saveDocument,reopenSavedOffice,resize,project,savedChecklistSamples,passed}=context;
  const file=pptxBackgroundExportFixtures[0];
  const page='.document-body .slide-surface[data-document-page="1"]:not([hidden])';
  const panel='.office-slide-background-picker';
  await resize(1740,1000);
  await g.open(file);
  await g.tab('设计');
  const state=async()=>{
    const s=(await g.deck()).slides[0];
    return {origin:s.backgroundOrigin,fill:s.background.fill};
  };
  const before=await state();
  const menu=async label=>{
    const point=await until(()=>evaluate(`(()=>{
      const paper=${ui(page)},r=paper.getBoundingClientRect();
      for(let y=r.top+8;y<r.bottom;y+=25)for(let x=r.left+10;x<r.right;x+=38) {
        if(document.elementFromPoint(x,y)===paper)return {x,y};
      }
    })()`),'blank point on the slide');
    for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',{
      type,...point,button:'right',buttons:type==='mousePressed'?2:0,clickCount:1});
    await hit('paper context command '+label,'.menu [role=menuitem][aria-label="'+label+'"]');
  };
  await menu('设置背景格式');
  const input=panel+' input[aria-label="背景颜色"]';
  await g.wait(input,'native fill in the background dialog');
  await evaluate('(()=>{const c='+ui(input)+';c.value="#54489c";c.dispatchEvent(new Event("input",{bubbles:true}))})()');
  await hit('apply the chosen fill',panel+' button[type=submit]');
  await until(async()=>(await state()).fill.color==='#54489C','chosen background in draft');
  await g.painted();
  const changed=await state();
  const status=await g.status();
  const save=async(key,run)=>{
    const folder=join(project,'export-'+key);
    mkdirSync(folder);
    await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:folder});
    try{
      await run();
      const png=await until(()=>readdirSync(folder).find(s=>s.endsWith('.png')),'download '+key);
      const path=join(folder,png);
      if(savedChecklistSamples)copyFileSync(path,join(savedChecklistSamples,key+'.png'));
      const src=await loadImage(readFileSync(path));
      const ctx=createCanvas(src.width,src.height).getContext('2d');
      ctx.drawImage(src,0,0);
      const bytes=ctx.getImageData(0,0,src.width,src.height).data;
      let background=0;
      for(let i=0;i<bytes.length;i+=4)if(bytes[i]===84&&bytes[i+1]===72&&bytes[i+2]===156&&bytes[i+3]===255)background++;
      const photos=[180,572,960].map(x=>Array.from(ctx.getImageData(x,290,1,1).data));
      if(key==='page')assert.ok(photos.every(pixel=>close(pixel,[244,240,227,255])));
      return {width:src.width,height:src.height,count:src.width*src.height,background,photos};
    }finally{await call('Page.setDownloadBehavior',{behavior:'default'})}
  };
  const isolated=await save('background',()=>menu('背景另存为图片'));
  const full=await save('page',async()=>{await g.tab('工具');await g.tool('导出当前幻灯片图像')});
  assert.equal(isolated.count,isolated.background);
  assert.equal(isolated.count,full.count);
  assert.ok(full.background>0&&full.background<full.count*.95);
  assert.equal((await g.status()).revision,status.revision);
  const expected=async after=>{
    await until(async()=>JSON.stringify(await state())===JSON.stringify(after),'restore the expected background scope');
    await g.painted();
  };
  await g.history('撤销');await expected(before);
  await g.history('重做');await expected(changed);
  await saveDocument();await reopenSavedOffice(file,page);
  assert.equal((await state()).fill.color,'#54489C');
  await g.edit();await g.tab('设计');
  await g.tool('设置背景格式');
  await hit('remove local fill',panel+' button[aria-label="重置本页背景"]');
  await expected(before);
  await g.history('撤销');await until(async()=>(await state()).fill.color==='#54489C','restore local fill');await g.painted();
  await g.history('重做');await expected(before);
  await saveDocument();await reopenSavedOffice(file,page);
  assert.deepEqual(await state(),before);
  if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'background-only.json'),JSON.stringify({before,changed,isolated,full},null,2)+'\n');
  passed('U-E04 U-E13 context fill, isolated PNG, full slide, reset, history and reopen');
}
