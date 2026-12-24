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
import { copyFileSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';
import { pptxGuideDesktopDriver } from './check-pptx-slide-guides-desktop.mjs';

const fixture = 'pptx-10-saved-view-and-guides.pptx';
export const pptxSlideSizeFixtures = [fixture];
const emuPerInch = 914_400;
const paper = '.office-center .document-body .slide-surface[data-document-page="1"]:not([hidden])';
const drawing = page => `${page} [data-slide-shape="5"]`;
const masterPaper = '.office-master-paper[aria-label="母版画布"]';
const layoutPaper = '.office-master-paper[aria-label="版式画布"]';
const show = '.office-slideshow[open]';
const stage = show + ' .office-slideshow-stage';
const showPaper = stage + ' .slide-surface';
const summary = '.document-ribbon .office-slide-size-summary';
const popup = '.form-popover[aria-label="自定义尺寸"]';
const button = label => `button[aria-label=${JSON.stringify(label)}]`;
const dimensions = (width, height) => ({ width: Math.round(width * emuPerInch), height: Math.round(height * emuPerInch) });
const geometry = deck => deck.slides.map(slide => ({ id: slide.id, layout: slide.layout.partPath,
  drawings: slide.elements.map(({ id, bounds }) => ({ id, bounds })) }));

export async function checkPptxSlideSizeDesktop(context) {
  const { evaluate, hit, passed, project, reopenSavedOffice, resize, saveDocument, savedChecklistSamples, shot,
    toggleMax, tree, ui, until } = context;
  const { deck, status, wait, box, edit, open, tab, tool, history, painted, nextFrame, mouse, present } = pptxGuideDesktopDriver(context);
  const file = join(project, fixture);
  const initialPackage = unzipSync(readFileSync(file));
  const summaryText = () => evaluate(`${ui(summary)}?.textContent`);
  const readRect = async (selector, ratio) => {
    await wait(selector, 'render the native surface with the updated slide size');
    return until(async () => {
      const rect = await box(selector);
      return rect.height > 0 && Math.abs(rect.width / rect.height - ratio) < .003 && rect;
    }, 'paint ' + selector + ' at the expected aspect ratio ' + ratio);
  };
  const preset = async (label, expected, caption) => {
    await tab('设计');
    await tool('宽高比');
    await hit('apply the actual slide aspect ratio preset', `[role=menuitem][aria-label=${JSON.stringify(label)}]`);
    await until(async () => (await deck()).slideSize.width === expected.width && await summaryText() === caption,
      'update the deck size and show its presentation-wide scope');
    assert.deepEqual((await deck()).slideSize, expected);
    await painted();
    return readRect(paper, expected.width / expected.height);
  };
  const setSize = async (width, height) => {
    const fields = ['宽（英寸）', '高（英寸）'].map(label => popup + ` input[aria-label=${JSON.stringify(label)}]`);
    await evaluate(`${ui(fields[0])}.value = ${JSON.stringify(String(width))}; ${ui(fields[1])}.value = ${JSON.stringify(String(height))};`);
    await hit('submit the custom dimensions', popup + ' button[type=submit]');
  };
  const closeShow = async () => {
    await hit('close the actual slideshow', show + ' ' + button('关闭'));
    await until(() => evaluate(`!${ui(show)}`), 'leave the actual slideshow');
  };
  const fit = async label => {
    await hit(label, '.slide-status-tools ' + button(label));
    await nextFrame();
    return box(paper);
  };

  await resize(1660, 990);
  await open(fixture);
  const initial = await deck();
  const originalGeometry = geometry(initial);
  assert.equal(originalGeometry.length, 3);
  const marker = originalGeometry[0].drawings.find(item => item.id === '5').bounds;
  const initialStatus = await status();
  const standard = await preset('标准 4:3', dimensions(10, 7.5), '10 × 7.5 英寸 · 全部 3 页');
  const wide = await preset('宽屏 16:9', dimensions(40 / 3, 7.5), '13.333 × 7.5 英寸 · 全部 3 页');
  assert.deepEqual(geometry(await deck()), originalGeometry);
  assert.equal((await status()).cursor, initialStatus.cursor + 2);
  await present();
  const wideShow = await readRect(showPaper, 16 / 9);
  await closeShow();

  await tab('设计');
  await tool('自定义尺寸');
  await wait(popup + ' form', 'open the real custom size form');
  assert.equal(Number(await evaluate(`${ui(popup + ' input[aria-label="宽（英寸）"]')}.value`)), 40 / 3);
  const beforeInvalid = await status();
  for (const width of [0, 57]) {
    await setSize(width, 5.25);
    await wait(popup + ' [role=alert]:not([hidden])', 'reject the out-of-range size in the active form');
    assert.match(await evaluate(`${ui(popup + ' [role=alert]')}.textContent`), /1 至 56/u);
    assert.equal((await status()).revision, beforeInvalid.revision);
  }
  const customSize = dimensions(4.125, 5.25);
  const ratio = customSize.width / customSize.height;
  await setSize(4.125, 5.25);
  await until(async () => (await deck()).slideSize.width === customSize.width && await evaluate(`!${ui(popup)}`),
    'commit the custom document size from the corrected form');
  await painted();
  assert.deepEqual((await deck()).slideSize, customSize);
  assert.equal(await summaryText(), '4.125 × 5.25 英寸 · 全部 3 页');
  assert.match(await evaluate(`${ui(summary)}.title`), /整份文稿.*坐标/u);
  const feedback = drawing(paper) + '[data-slide-outside-page]';
  await wait(feedback, 'mark the object protruding across the slide edge');
  assert.equal(await evaluate(`getComputedStyle(${ui(feedback)}).outlineStyle`), 'dotted');
  assert.deepEqual(geometry(await deck()), originalGeometry);
  await shot('pptx-122-custom-size-and-off-slide-object');
  await history('撤销');
  await until(async () => (await deck()).slideSize.width === initial.slideSize.width, 'undo to the widescreen native dimensions');
  await painted();
  assert.equal(await evaluate(`Boolean(${ui(feedback)})`), false);
  await history('重做');
  await until(async () => (await deck()).slideSize.width === customSize.width, 'redo the custom native dimensions');
  await painted();
  await wait(feedback, 'restore the out-of-slide object feedback on redo');

  const beforeZoom = await status();
  const actual = await fit('原始大小');
  assert.ok(Math.abs(actual.width - 4.125 * 96) <= 1 && Math.abs(actual.height - 5.25 * 96) <= 1, JSON.stringify(actual));
  const fitted = await fit('适应整页');
  assert.ok(Math.abs(fitted.width - actual.width) > 15);
  assert.equal((await status()).revision, beforeZoom.revision);
  assert.equal((await status()).cursor, beforeZoom.cursor);
  assert.deepEqual(geometry(await deck()), originalGeometry);

  const point = await until(() => evaluate(`(() => {
    const sheet = ${ui(paper)}?.getBoundingClientRect();
    const shape = ${ui(feedback)};
    const bounds = shape?.getBoundingClientRect();
    if (!sheet || !bounds || bounds.right <= sheet.right) return;
    const x = (sheet.right + bounds.right) / 2;
    for (const percent of [.18, .8, .4, .6]) {
      const y = bounds.top + bounds.height * percent;
      if (document.elementFromPoint(x, y)?.closest('[data-slide-shape]') === shape) return { x, y };
    }
  })()`), 'reach the actual target on the pasteboard beyond the paper edge');
  await mouse('mousePressed', point);
  await mouse('mouseReleased', point);
  await wait(feedback + '.office-active-object', 'select the actual out-of-slide drawing');
  assert.deepEqual((await deck()).slides[0].elements.find(item => item.id === '5').bounds, marker);

  const thumbs = await Promise.all([1, 2, 3].map(number => readRect(`.office-nav [data-slide-number="${number}"] .slide-surface`, ratio)));
  await tab('视图');
  await tool('幻灯片母版');
  const master = await readRect(masterPaper, ratio);
  const layoutPart = originalGeometry[0].layout;
  await hit('open the original native layout', `.office-master-nav [data-master-part=${JSON.stringify(layoutPart)}]`);
  const layout = await readRect(layoutPaper, ratio);
  await shot('pptx-122-native-layout-uses-custom-slide-size');
  await hit('close the slide master editor', button('关闭母版视图'));
  await painted();
  assert.deepEqual(geometry(await deck()), originalGeometry);

  await saveDocument();
  const savedBytes = readFileSync(file);
  const savedPackage = unzipSync(savedBytes);
  assert.deepEqual(Object.keys(savedPackage).sort(), Object.keys(initialPackage).sort());
  const changed = Object.keys(initialPackage).filter(part => !Buffer.from(initialPackage[part]).equals(savedPackage[part]));
  assert.deepEqual(changed, ['ppt/presentation.xml']);
  const { createPptxDocumentSession } = await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')).href);
  const independent = createPptxDocumentSession(file, savedBytes);
  let schema;
  try {
    assert.equal(independent.ast().presentation.slideSizeType, 'custom');
    assert.deepEqual(independent.ast().presentation.slideSize, customSize);
    schema = await independent.validateSchema({ part: 'ppt/presentation.xml' });
    assert.equal(schema.checkedParts, 1, JSON.stringify(schema));
    assert.equal(schema.invalidParts, 0, JSON.stringify(schema));
  } finally {
    independent.close();
  }
  await reopenSavedOffice(fixture, paper);
  await edit();
  assert.deepEqual((await deck()).slideSize, customSize);
  assert.deepEqual(geometry(await deck()), originalGeometry);
  await wait(feedback, 'restore persisted dimensions and the editing-only overflow feedback');
  await present();
  const projected = await readRect(showPaper, ratio);
  const matte = await box(stage);
  const padding = { left: projected.left - matte.left, right: matte.right - projected.right,
    top: projected.top - matte.top, bottom: matte.bottom - projected.bottom };
  assert.ok(padding.left > 100 && padding.right > 100 && Math.abs(padding.left - padding.right) <= 1);
  const mode=await evaluate(ui(show)+'.dataset.showMode');
  if(mode==='present'||mode==='kiosk'){
    assert.ok(Math.abs(padding.top)<=1&&Math.abs(padding.bottom)<=1,'full screen uses the complete display height');
    assert.ok(Math.abs(matte.height-await evaluate('innerHeight'))<=1);
  }else assert.ok(padding.top >= 5 && padding.bottom >= 5 && Math.abs(padding.top - padding.bottom) <= 1);
  const controls = await box(show + ' .office-slideshow-controls');
  assert.ok(controls.bottom <= await evaluate('innerHeight'), 'fit the full slide and the working controls in the viewing window');
  const showDrawing = await box(showPaper + ' [data-presentation-shape="5"]');
  assert.ok(Math.abs((showDrawing.left - projected.left) / projected.width - marker.x / customSize.width) < .001);
  assert.ok(showDrawing.right > projected.right);
  assert.equal(await evaluate(`getComputedStyle(${ui(showPaper)}).overflowX`), 'hidden');
  const onMatte = await evaluate(`document.elementFromPoint(${projected.right + 5}, ${showDrawing.top + showDrawing.height / 2})?.classList.contains('office-slideshow-stage')`);
  assert.equal(onMatte, true, 'paint the actual matte where the editing-only extension of the object was visible');
  assert.equal(await evaluate(`Boolean(${ui(show + ' [data-slide-outside-page]')})`), false);
  await shot('pptx-122-reopened-custom-show-with-matte');
  await closeShow();
  if (savedChecklistSamples) {
    copyFileSync(file, join(savedChecklistSamples, 'pptx-122-custom-size-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'pptx-122-slide-size-proof.json'), JSON.stringify({
      original: initial.slideSize, customSize, standard, wide, wideShow, originalGeometry, actual, fitted, thumbs, master,
      layout, projected, padding, controls, showDrawing, changed, checkedSchemaParts: schema.checkedParts,
    }, null, 2) + '\n');
  }
  passed('PPTX-122 native preset and custom page dimensions, off-slide editing, master/layout, thumbnails and saved show matte');
  await toggleMax(false);
}
export async function checkSlideSizePoliciesDesktop(context) {
  const { evaluate,hit,passed,project,reopenSavedOffice,resize,saveDocument,savedChecklistSamples,ui,until }=context;
  const { deck,status,box,edit,open,tab,tool,history,painted }=pptxGuideDesktopDriver(context);
  const marker=d=>d.slides[0].elements.find(e=>e.id==='5').bounds;
  const log=[];
  await resize(1660,990);
  await open(fixture);
  for(const mode of ['fit','cover']){
    const before=await deck();
    const size=before.slideSize;
    const bounds=marker(before);
    const next=mode==='fit'?dimensions(8,8):dimensions(12,6);
    await tab('设计');
    await painted();
    const original=await box(paper);
    const revision=(await status()).revision;
    const input=async()=>{
      await tool('自定义尺寸');
      await evaluate(`(()=>{
        const panel=${ui(popup)};
        panel.querySelector('select').value='${mode}';
        panel.querySelector('[aria-label="宽（英寸）"]').value='${next.width/emuPerInch}';
        panel.querySelector('[aria-label="高（英寸）"]').value='${next.height/emuPerInch}';
      })()`);
    };
    await input();
    await hit('dismiss '+mode,popup+' button[aria-label="取消"]');
    assert.equal((await status()).revision,revision);
    assert.deepEqual(await box(paper),original);
    assert.deepEqual(geometry(await deck()),geometry(before));
    await input();
    await hit('apply '+mode,popup+' button[type=submit]');
    await until(async()=>(await deck()).slideSize.width===next.width,'apply '+mode);
    await painted();
    const after=await deck();
    const scale=(mode==='fit'?Math.min:Math.max)(next.width/size.width,next.height/size.height);
    const expected={
      x:Math.round((bounds.x-size.width/2)*scale+next.width/2),y:Math.round((bounds.y-size.height/2)*scale+next.height/2),
      width:Math.round(bounds.width*scale),height:Math.round(bounds.height*scale),
    };
    assert.deepEqual(marker(after),expected);
    const canvas=await box(paper);
    const target=await box(drawing(paper));
    assert.ok(Math.abs((target.left-canvas.left)/canvas.width-expected.x/next.width)<.003);
    assert.equal(after.slides.length,before.slides.length);
    await history('撤销');
    await until(async()=>(await deck()).slideSize.width===size.width,'undo '+mode);
    await painted();
    assert.deepEqual(geometry(await deck()),geometry(before));
    await history('重做');
    await until(async()=>(await deck()).slideSize.width===next.width,'redo '+mode);
    await painted();
    await saveDocument();
    await reopenSavedOffice(fixture,paper.replace(':not([hidden])',''));
    const reopened=await deck();
    assert.deepEqual(geometry(reopened),geometry(after));
    log.push({mode,bounds,expected,actual:marker(reopened),scale,canvas,target,original});
    if(savedChecklistSamples)copyFileSync(join(project,fixture),join(savedChecklistSamples,mode+'.pptx'));
    if(mode==='fit')await edit();
  }
  if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'size-policies.json'),JSON.stringify(log,null,2)+'\n');
  passed('U-E08 cancel, fit and cover, geometry and rendered coordinate, history and reopen');
}
