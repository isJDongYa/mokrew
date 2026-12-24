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
import { basename, join } from 'node:path';
import { createCanvas, loadImage } from '@napi-rs/canvas';
import { unzipSync } from 'fflate';

const target = 'pptx-15-section-organization.pptx';
const donor = 'pptx-16-cross-file-slide-import.pptx';
const pictureDeck = 'pptx-06-embedded-pictures-and-links.pptx';
const strictDeck = 'regressions/xsd-strict-timing/pptx-v004-strict-animation-timeline-and-transitions.pptx';
const mediaDeck = 'regressions/xsd-vendor-transitions/ms-pptx-media-animation-attributes.pptx';
const witness = mode => 'native-import-witness-' + mode + '.pptx';
const page = number => '.office-center .document-body .slide-surface[data-document-page="' + number + '"]:not([hidden])';
const primary = 'Source control desk';
const handoff = 'Handoff record';
const navigation = number => '.office-nav [data-slide-number="' + number + '"]';
const picker = '.document-reading-controls select.slide-picker';
const ribbon = '.document-ribbon:not([hidden])';
const gallery = '.office-slide-import-dialog[open]';
const selectTheme = gallery + ' select[aria-label="主题"]';
const card = number => gallery + ' [data-import-slide-number=' + JSON.stringify(String(number)) + ']';
const insert = gallery + ' button[aria-label="插入"]';
const show = '.office-slideshow[open]';
const samplePoints = [[.18,.22],[.32,.75],[.72,.21],[.83,.77]];

export const pptxSlideImportFixtures = [target, donor, pictureDeck, strictDeck, mediaDeck];

export function preparePptxSlideImportCopies(project) {
  for (const theme of ['source', 'destination', 'picture', 'subset', 'media']) copyFileSync(join(project, target), join(project, witness(theme)));
}

export async function checkPptxImportSlidesDesktop(context) {
  const { activeDocument, evaluate, hit, host, mouseClick, openOffice, passed, pickerRow, pickerButton, project,
    reopenSavedOffice, resize, saveDocument, savedChecklistSamples, shot, toggleMax, ui, until, valueOf, waitForFolder } = context;
  const deck = async () => (await host.runtime.dispatch('document.preview', { id:await activeDocument() })).content.presentation;
  const state = async () => host.runtime.dispatch('document.status', { id:await activeDocument() });
  const edit = async () => {
    if ((await state()).mode !== 'edit') {
      await hit('enter the existing native presentation editor', 'button.document-mode[aria-label="编辑"]');
    }
    await until(async () => (await state()).mode === 'edit' &&
      await evaluate('Boolean(' + ui(ribbon + ' [role=tab][aria-label="开始"]') + ')'), 'open the native slide ribbon');
  };
  const expectContent = async (number, title) => until(() => evaluate(ui(page(number)) + '?.textContent.includes('
    + JSON.stringify(title) + ')'), 'render ' + title + ' on page ' + number);

  async function chooseSource(file, bottom = false) {
    await hit('open existing slide insertion tools', ribbon + ' [role=tab][aria-label="开始"]');
    if (bottom) await hit('U-R09 open the navigator insertion menu', '.office-nav .office-slide-nav-add');
    else await hit('open the new-slide menu', ribbon + ' button[aria-label="新建幻灯片选项"]');
    await hit('select Insert slides from presentation', '[role=menuitem][aria-label="从文稿插入幻灯片"]');
    await waitForFolder(project);
    const row = pickerRow(join(project, basename(file)));
    await until(() => evaluate(`Boolean(${row})`), 'choose the actual donor file from the workspace');
    await evaluate(`${row}.click(); ${pickerButton('确认')}.click()`);
    await until(() => evaluate(`!${context.pathPicker} && Boolean(${ui(card(1) + ' .slide-surface')})`),
      'open a gallery of actual source slide thumbnails');
    assert.equal(await evaluate(ui(insert) + '.disabled'), true);
    assert.match(await evaluate(ui(card(1)) + '.getAttribute("aria-label")'), /第 1 页/u);
    assert.match(await evaluate(ui(card(1) + ' [data-import-layout]') + '.textContent'), /→/u);
  }

  async function chooseSlides(theme, selectedPages = []) {
    await valueOf(selectTheme, theme);
    if (!selectedPages.length) await hit('select all real source pages', gallery + ' button[aria-label="全选"]');
    else for (const selected of selectedPages) await hit('select source page ' + selected, card(selected));
    const chosen = await evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(gallery + ' [data-import-slide-number][aria-pressed="true"]')}))
      .map(node => Number(node.dataset.importSlideNumber))`);
    if (selectedPages.length) assert.deepEqual(chosen, [...selectedPages].sort((a, b) => a - b));
    else assert.ok(chosen.length > 0);
    return chosen;
  }

  async function importCurrent(theme, file, selectedPages = []) {
    await chooseSource(file);
    await chooseSlides(theme, selectedPages);
    await hit('insert the selected source slides', insert + ':not(:disabled)');
    await until(() => evaluate('!' + ui(gallery)), 'finish the native cross-presentation import');
  }

  async function selectReadingPage(number) {
    const single = '.document-reading-controls button[aria-label="单页查看"]';
    if (await evaluate(`Boolean(${ui(single)})`)) await hit('open one complete page in the reader', single);
    await until(() => evaluate(`Boolean(${ui(picker)})`), 'make the native page picker available');
    const fit = '.document-reading-controls button[aria-label="适应整页"]';
    if (await evaluate(`Boolean(${ui(fit)})`)) await hit('fit import witness on screen', fit);
    await valueOf(picker, String(number));
  }

  function colorAt(number, color) {
    return until(() => evaluate(`Array.from(${ui(page(number))}?.querySelectorAll('.slide-shape, .office-slide-geometry > path') ?? [])
      .some(shape => {
        const style = getComputedStyle(shape);
        return [style.backgroundColor,style.fill].includes(${JSON.stringify(color)});
      })`), 'paint the actual slide swatch as ' + color);
  }

  async function links(start) {
    const action = (number, label) => page(number) + ' .office-slide-link[aria-label=' + JSON.stringify(label) + ']';
    await expectContent(start, primary);
    await hit('follow the copied internal jump to the new handoff slide', action(start, 'Open handoff record'));
    await expectContent(start + 1, handoff);
    assert.equal(await evaluate(ui(picker) + '?.value'), String(start + 1));
    await hit('follow the copied return action to the new dispatch slide', action(start + 1, 'Return to control desk'));
    await expectContent(start, primary);
    assert.equal(await evaluate(ui(picker) + '?.value'), String(start));
  }

  async function semanticLinks(theme, expected) {
    const { slides } = await deck();
    const [first, source, destination] = slides;
    assert.deepEqual([source.name,destination.name], [primary,handoff]);
    assert.deepEqual([source.theme.colors.accent1,destination.theme.colors.accent1], [expected,expected]);
    assert.equal(source.master.partPath === first.master.partPath, theme === 'destination');
    const rels = [];
    for (const [start, end] of [[source,destination],[destination,source]]) {
      const shape = start.elements.find(item => item.clickAction?.kind === 'slide');
      assert.equal(shape?.clickAction.target, end.partPath);
      const current = (await host.runtime.dispatch('document.preview', { id:await activeDocument(),
        view:'pptx-agent-ast', selector:{ scope:'shape', slideId:start.id, shapeId:shape.id } })).content.pptx;
      assert.equal(current.shape.clickAction.target, end.partPath);
      rels.push({ slide:start.id, part:start.partPath, relationshipId:shape.clickAction.relationshipId,
        targetSlide:end.id, targetPart:end.partPath });
    }
    const missing=source.elements.find(shape=>shape.hoverAction?.kind==='unresolved');
    const event=missing.hoverAction;
    const hover=(await host.runtime.dispatch('document.preview',{id:await activeDocument(),
      view:'pptx-agent-ast',selector:{scope:'shape',slideId:source.id,shapeId:missing.id}})).content.pptx.shape.hoverAction;
    assert.deepEqual(hover,event);
    assert.deepEqual([event.kind,event.actionSetting.kind,event.requiresRebind,event.relationshipId,event.targetSlideId,event.target],
      ['unresolved','slide',true,undefined,undefined,undefined]);
    return { theme, expected, master:source.master.partPath, links:rels, omitted:{id:missing.id,hover} };
  }

  await resize(1760, 1040);
  for (const [theme, htmlColor, nativeColor] of [
    ['source','rgb(21, 96, 130)','#156082'], ['destination','rgb(79, 129, 189)','#4F81BD'],
  ]) {
    const name = witness(theme);
    const file = join(project,name);
    const original = readFileSync(file);
    await openOffice(name, page(1));
    await edit();
    const before = await state();
    await chooseSource(donor, theme === 'destination');
    assert.match(await evaluate(ui(gallery + ' .office-slide-import-destination') + '.textContent'), /第 1 页之后/u);
    await chooseSlides(theme, [2, 1]);
    await until(() => evaluate(`Array.from(${ui(card(1))}.querySelectorAll('.slide-shape,.office-slide-geometry > path')).some(node => {
      const css = getComputedStyle(node);
      return [css.backgroundColor, css.fill].includes('rgb(21, 96, 130)');
    })`), 'paint the real source theme inside the thumbnail');
    if (theme === 'source') await shot('pptx-109-source-slide-thumbnail-picker');
    await hit('insert both source pages in source order', insert + ':not(:disabled)');
    await until(() => evaluate('!' + ui(gallery)), 'finish inserting both pages');
    await expectContent(2, primary);
    await colorAt(2, htmlColor);
    assert.deepEqual(readFileSync(file), original);
    const live = await semanticLinks(theme, nativeColor);
    {
      const inserted = await state();
      assert.equal(inserted.cursor, before.cursor + 1);
      await hit('undo the complete native slide import', '.office-quick-actions button[aria-label="撤销"]:not(:disabled)');
      await until(async () => !(await deck()).slides.some(slide => slide.name === primary), 'undo both imported slides in one step');
      await hit('redo the native slide import', '.office-quick-actions button[aria-label="重做"]:not(:disabled)');
      await expectContent(2, primary);
      assert.deepEqual(await semanticLinks(theme, nativeColor), live);
    }
    await hit('inspect the slide with a missing hover destination',page(2)+' [data-slide-shape="'+live.omitted.id+'"]');
    await hit('open Insert',ribbon+' [role=tab][aria-label="插入"]');
    await hit('inspect imported actions',ribbon+' button[aria-label="动作设置"]');
    const form='.form-popover[aria-label="动作设置"]';
    await until(()=>evaluate(ui(form)+'?.innerText.includes("目标幻灯片不可用")'),'unbound hover destination is explicit');
    assert.equal(await evaluate(ui(form+' [data-action-trigger=hover]')+'.value'),'keep');
    await hit('keep the unbound action',form+' [aria-label="取消"]');
    await shot('pptx-16-import-' + theme + '-live');
    await saveDocument();
    await reopenSavedOffice(name, page(1));
    await selectReadingPage(2);
    await links(2);
    await colorAt(2, htmlColor);
    const cold = await semanticLinks(theme, nativeColor);
    assert.deepEqual(cold, live);
    await mouseClick('.document-reading-controls:not([hidden]) button[aria-label="从当前页放映"]');
    const hoverMark=show+' [data-presentation-shape="'+live.omitted.id+'"][data-hover-unavailable=true]';
    await until(()=>evaluate('Boolean('+ui(hoverMark)+')'),'missing destination is marked on stage');
    await evaluate(ui(hoverMark)+'.dispatchEvent(new PointerEvent("pointermove",{bubbles:true,pointerType:"mouse"}))');
    await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))');
    assert.equal(await evaluate('Boolean('+ui(hoverMark)+')'),true);
    assert.equal(await evaluate(ui(show)+'?.innerText.includes('+JSON.stringify(primary)+')'),true);
    await hit('close slide show after missing hover',show+' button[aria-label="关闭"]');
    await shot('pptx-16-import-' + theme + '-cold');
    if (savedChecklistSamples) {
      copyFileSync(file, join(savedChecklistSamples, 'pptx-16-desktop-import-' + theme + '-cold.pptx'));
      writeFileSync(join(savedChecklistSamples, 'pptx-16-desktop-import-' + theme + '.json'), JSON.stringify({ live,cold },null,2) + '\n');
    }
    await toggleMax(false);
  }

  const name = witness('picture');
  await openOffice(name, page(1));
  await edit();
  await importCurrent('destination', pictureDeck);
  const slides = (await deck()).slides;
  const picturePage = slides.findIndex(slide => slide.elements.some(shape => shape.type === 'image' && shape.resourceId?.includes('-import'))) + 1;
  assert.ok(picturePage > 1);
  const pictured = slides[picturePage - 1].elements.find(shape => shape.type === 'image' && shape.resourceId?.includes('-import'));
  if (picturePage !== 2) await hit('open the imported slide with a bitmap', navigation(picturePage));
  const image = page(picturePage) + ' [data-slide-text-object="slide:' + pictured.id + '"] .slide-picture-frame > img';
  const pixels = async () => until(() => evaluate(`(() => {
    const image = ${ui(image)};
    if (!image?.complete || image.naturalWidth < 10) return null;
    const canvas = document.createElement('canvas');
    canvas.width = image.naturalWidth;
    canvas.height = image.naturalHeight;
    const graphics = canvas.getContext('2d');
    graphics.drawImage(image,0,0);
    return { size:[canvas.width,canvas.height],
      samples:${JSON.stringify(samplePoints)}.map(([x,y]) =>
        Array.from(graphics.getImageData(Math.floor(canvas.width*x),Math.floor(canvas.height*y),1,1).data)) };
  })()`), 'decode real transferred image bytes on the slide canvas');
  const livePicture = await pixels();
  const original = unzipSync(readFileSync(join(project, pictureDeck)));
  const sourceImage = await loadImage(Buffer.from(original[pictured.resourceId.replace(/-import\d+/u, '')]));
  const sourceCanvas = createCanvas(sourceImage.width, sourceImage.height);
  const graphics = sourceCanvas.getContext('2d');
  graphics.drawImage(sourceImage, 0, 0);
  const sourcePixels = samplePoints.map(([x,y]) => Array.from(graphics.getImageData(Math.floor(sourceImage.width*x),
    Math.floor(sourceImage.height*y),1,1).data));
  assert.deepEqual(livePicture, { size:[sourceImage.width,sourceImage.height], samples:sourcePixels });
  await shot('pptx-06-import-picture-live');
  await saveDocument();
  await reopenSavedOffice(name, page(1));
  await selectReadingPage(picturePage);
  assert.deepEqual(await pixels(), livePicture);
  await shot('pptx-06-import-picture-cold');
  if (savedChecklistSamples) {
    copyFileSync(join(project,name), join(savedChecklistSamples,'pptx-06-desktop-import-picture-cold.pptx'));
    writeFileSync(join(savedChecklistSamples,'pptx-06-desktop-import-picture.json'), JSON.stringify(livePicture,null,2) + '\n');
  }

  await toggleMax(false);
  const subsetName = witness('subset');
  const subsetFile = join(project, subsetName);
  await openOffice(subsetName, page(1));
  await edit();
  await hit('choose the second destination page', navigation(2));
  await until(() => evaluate('Boolean(' + ui(page(2)) + ')'), 'make the intended insertion page active');
  const untouched = (await deck()).slides.map(slide => slide.id);
  const untouchedStatus = await state();
  const untouchedFile = readFileSync(subsetFile);
  const strictFile = join(project, basename(strictDeck));
  const strictBefore = readFileSync(strictFile);
  await chooseSource(strictDeck);
  await chooseSlides('source', [1]);
  await hit('attempt a conformance-incompatible import', insert + ':not(:disabled)');
  const reason = await until(() => evaluate(ui(gallery + ' [role="alert"]') + '?.textContent'), 'show the native conformance error without closing');
  assert.match(reason, /matching Strict or Transitional/u);
  assert.deepEqual((await deck()).slides.map(slide => slide.id), untouched);
  assert.deepEqual([(await state()).cursor, (await state()).revision], [untouchedStatus.cursor, untouchedStatus.revision]);
  assert.deepEqual(readFileSync(subsetFile), untouchedFile);
  assert.deepEqual(readFileSync(strictFile), strictBefore);
  await shot('pptx-109-import-failure-keeps-target');
  await hit('cancel the failed source after checking the error', gallery + ' button[aria-label="取消"]');
  const donorBefore = readFileSync(join(project, donor));
  await chooseSource(donor);
  assert.match(await evaluate(ui(gallery + ' .office-slide-import-destination') + '.textContent'), /第 2 页之后/u);
  await chooseSlides('source', [1]);
  await hit('insert only source page one after the second destination page', insert + ':not(:disabled)');
  await expectContent(3, primary);
  const imported = (await deck()).slides[2];
  assert.deepEqual((await deck()).slides.filter(slide => slide.id !== imported.id).map(slide => slide.id), untouched);
  const unavailable = imported.elements.find(shape => shape.clickAction?.kind === 'unresolved');
  assert.equal(unavailable.clickAction.actionSetting.kind, 'slide');
  assert.equal(unavailable.clickAction.relationshipId, undefined);
  await saveDocument();
  await reopenSavedOffice(subsetName, page(1));
  await selectReadingPage(3);
  const disabled = page(3) + ' .office-slide-link[aria-label="Open handoff record"][aria-disabled="true"]';
  const disabledLink = await until(() => evaluate(`(() => {
    const link = ${ui(disabled)};
    return link && { hint: link.getAttribute('aria-description'), cursor: getComputedStyle(link).cursor };
  })()`), 'show a distinguishable link with no imported destination');
  assert.deepEqual(disabledLink, { hint: '目标幻灯片不可用', cursor: 'not-allowed' });
  await mouseClick(disabled);
  await expectContent(3, primary);
  assert.equal(await evaluate(ui(picker) + '?.value'), '3');
  await shot('pptx-109-omitted-link-disabled');
  assert.deepEqual(readFileSync(join(project, donor)), donorBefore);

  await toggleMax(false);
  const mediaName = witness('media');
  const mediaSource = join(project, basename(mediaDeck));
  const mediaBefore = readFileSync(mediaSource);
  await openOffice(mediaName, page(1));
  await edit();
  await chooseSource(mediaDeck);
  await until(() => evaluate(`Array.from(${ui(card(1))}.querySelectorAll('.office-slide-media-frame > img'))
    .some(poster => poster.complete && poster.naturalWidth > 0)`), 'decode the source-deck video poster in the picker');
  await chooseSlides('source', [1]);
  await hit('insert the source page with real video and animation', insert + ':not(:disabled)');
  await expectContent(2, 'Harbor source and captions');
  const importedMedia = (await deck()).slides[1];
  const video = importedMedia.elements.find(shape => shape.type === 'video');
  const [effect] = importedMedia.animations;
  assert.ok(video.resourceId.includes('-import'));
  assert.deepEqual([effect.trigger, effect.mediaBookmarkTrigger.mediaShapeId, effect.mediaBookmarkTrigger.bookmarkName],
    ['mediaBookmark', video.id, 'At gate']);
  await saveDocument();
  await reopenSavedOffice(mediaName, page(1));
  await selectReadingPage(2);
  assert.deepEqual((await deck()).slides[1].animations, importedMedia.animations);
  await mouseClick('.document-reading-controls:not([hidden]) button[aria-label="从当前页放映"]');
  const liveMedia = show + ' [data-presentation-shape=' + JSON.stringify(video.id) + ']';
  const animation = show + ' [data-presentation-shape=' + JSON.stringify(effect.targetShapeId) + ']';
  await hit('wait for the imported playable frame',liveMedia + ' .office-slide-play');
  await until(() => evaluate(`${ui(liveMedia + ' video')}?.videoWidth > 0 && ${ui(animation)}?.getAnimations().length > 0`),
    'play the moved video and trigger its saved native bookmark on stage');
  await shot('pptx-109-imported-video-animation-on-stage');
  await hit('close the imported slide show', show + ' button[aria-label="关闭"]');
  assert.deepEqual(readFileSync(mediaSource), mediaBefore);
  if (savedChecklistSamples) {
    for (const sample of [subsetName, mediaName]) copyFileSync(join(project, sample), join(savedChecklistSamples, sample));
    writeFileSync(join(savedChecklistSamples, 'pptx-109-source-picker-proof.json'), JSON.stringify({
      failure: reason, unchangedSlides: untouched, inserted: imported.id, position: 3, disabledLink,
      video: video.resourceId, bookmark: effect.mediaBookmarkTrigger,
    }, null, 2) + '\n');
  }
  passed('PPTX-109 source thumbnails, one-step undo, omitted hyperlinks, atomic rejection and transferred bookmark playback');
  passed('PPTX-E055','PPTX-E056','PPTX-E057','PPTX-E058');
}
