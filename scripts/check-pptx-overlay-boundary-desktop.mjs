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
import { loadImage } from '@napi-rs/canvas';
import { unzipSync } from 'fflate';
import { capturePptxAudience } from './check-pptx-presenter-desktop.mjs';

const name = 'pptx-18-canvas-geometry-and-groups.pptx';
const image = 'pptx-55-replacement-poster.png';
export const pptxOverlayBoundaryFixtures = [name, image];

const paper = page => `.document-body .slide-surface[data-document-page="${page}"]:not([hidden])`;
const ribbon = '.document-ribbon:not([hidden])';
const button = label => `button[aria-label="${label}"]:not(:disabled)`;
const control = label => ribbon + ' ' + button(label);
const picker = '.path-picker[open]';
const rangeDialog = '.form-popover[aria-label="设置放映"]';
const screenDialog = '.form-popover[aria-label="放映屏幕"]';
const stage = '.office-slideshow[open] .office-slideshow-stage';

export async function checkPptxOverlayBoundaryDesktop(context) {
  const { activeDocument, call, debugHttp, evaluate, hit, host, mouseClick, mousePoint, openOffice, passed, pickerAddress, project,
    reopenSavedOffice, resize, saveDocument, savedChecklistSamples, shot, ui, until, valueOf, waitForFolder } = context;
  const path = join(project, name);
  const entries = unzipSync(readFileSync(path));
  const state = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
  const deck = async () => (await host.runtime.dispatch('document.preview',
    { id: await activeDocument(), view: 'workbench' })).content.presentation;
  const tab = label => hit(label, ribbon + ` [role=tab][aria-label="${label}"]`);
  const visible = selector => evaluate(`Boolean(${ui(selector)}?.getClientRects().length)`);
  const focus = (selector, label) => until(() => evaluate(`document.activeElement === ${ui(selector)}`), label).catch(async cause => {
    const actual = await evaluate(`({
      active: document.activeElement?.outerHTML.slice(0,200),
      tab: document.querySelector('.document-ribbon:not([hidden]) [role="tab"][aria-selected=true]')?.ariaLabel,
      role: document.activeElement?.tagName, label: document.activeElement?.getAttribute('aria-label'),
      target: ${ui(selector)}?.getAttribute('aria-label'),
    })`);
    throw new Error(JSON.stringify(actual), { cause });
  });
  const closed = (selector, witness) => until(async () => !await visible(selector), witness);
  const key = async (key, code, modifiers = 0) => {
    for (const type of ['rawKeyDown', 'keyUp']) {
      await call('Input.dispatchKeyEvent', { type, key, code: key, windowsVirtualKeyCode: code, modifiers });
    }
  };
  const edit = async () => {
    await hit('enter the actual presentation editor', '.document-mode[aria-label="编辑"]');
    await until(() => visible('.document-mode[aria-label="只读"]:not([aria-busy])'), 'finish editing the chosen working copy');
  };
  const history = label => hit(label, '.office-quick-actions ' + button(label));
  const unchanged = async starting => assert.deepEqual(
    { revision: (await state()).revision, cursor: (await state()).cursor },
    { revision: starting.revision, cursor: starting.cursor });
  const imageModel = async () => (await deck()).slides[0].elements.find(shape => shape.name === image);
  const imageView = (surface, id) => surface + ` [data-slide-shape="${id}"] img`;
  const complete = selector => evaluate(`Boolean(${ui(selector)}?.complete && ${ui(selector)}.naturalWidth > 0)`);
  const startAt = rangeDialog + ' input[aria-label="起始页"]';
  const endAt = rangeDialog + ' input[aria-label="结束页"]';
  const scope = rangeDialog + ' select[aria-label="放映范围"]';
  const range = async (start, end) => {
    await valueOf(scope, 'range');
    await valueOf(startAt, String(start));
    await valueOf(endAt, String(end));
  };
  const pickRow = filename => picker + ' .path-picker-row[data-path=' + JSON.stringify(join(project, filename)) + ']';

  await resize(1710, 980);
  await openOffice(name, paper(1));
  await edit();
  const starting = await state();
  const initial = await deck();
  const layoutTrigger = control('版式');
  const layout = '.office-slide-layout-picker';
  await tab('开始');
  await mouseClick(layoutTrigger);
  await until(() => visible(layout + ' [data-layout-part] .office-slide-layout-preview'), 'draw the anchored layout cards');
  await key('ArrowRight', 39);
  await key('Escape', 27);
  await closed(layout, 'Escape closes the layout picker');
  await focus(layoutTrigger, 'return to the layout trigger');
  await unchanged(starting);

  await tab('插入');
  const shapeMenu = '[role=menu] [role=menuitem][aria-label="矩形"]';
  await mouseClick(control('形状'));
  await until(() => visible(shapeMenu), 'offer shape presets close to the command');
  await key('Escape', 27);
  await closed(shapeMenu, 'dismiss the shape presets without choosing a drawing tool');
  await focus(control('形状'), 'return to the shapes command');
  assert.equal(await evaluate(`${ui(control('形状'))}?.getAttribute('aria-pressed')`), 'false');

  const grid = '.office-slide-table-picker';
  await mouseClick(control('表格'));
  const choice = await until(() => evaluate(`Boolean(${ui(grid + ' .office-slide-table-choice')})`), 'show the table dimension grid');
  assert.ok(choice);
  await key('Escape', 27);
  await closed(grid, 'close the dimensions without placing a table');
  await focus(control('表格'), 'return to the table grid trigger');
  await unchanged(starting);

  await tab('切换');
  const transitions = '.office-slide-transition-gallery';
  await mouseClick(control('切换图库'));
  const wipe = transitions + ' [data-transition-choice="wipe"]';
  await until(() => visible(wipe), 'mount the anchored transition examples');
  const point = await mousePoint(wipe);
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...point });
  await until(() => evaluate(`${ui(wipe)}?.querySelector('.office-slide-transition-sample')?.getAnimations().length > 0`),
    'animate a real transition sample on hover');
  await key('Escape', 27);
  await closed(transitions, 'remove the animated gallery on Escape');
  await focus(control('切换图库'), 'return to the transition gallery command');
  await unchanged(starting);
  assert.deepEqual((await deck()).slides[0].transition, initial.slides[0].transition);

  await tab('插入');
  let returnTarget;
  const browse = async () => {
    const compact = await evaluate(`${ui(control('图片'))}.closest('[data-office-group]')?.dataset.officeGroup === 'compact'`);
    returnTarget = compact ? control('媒体') + '.office-group-trigger' : control('图片');
    if (compact) await mouseClick(returnTarget);
    await mouseClick(compact ? '.office-group-popup ' + button('图片') : control('图片'));
    await until(() => visible(picker), 'open the workbench file dialog at the workspace');
    await evaluate(`(() => { const field = ${pickerAddress}; field.value = ${JSON.stringify(project)}; field.form.requestSubmit() })()`);
    await waitForFolder(project);
  };
  await browse();
  await mouseClick(pickRow(name));
  await mouseClick(picker + ' .path-picker-accept:not(:disabled)');
  await until(() => evaluate(`${ui(picker + ' .path-picker-error:not([hidden])')}?.textContent.includes('支持的文件格式')`),
    'a non-image path keeps the picker open with the file error');
  await unchanged(starting);
  await mouseClick(pickRow(image));
  await mouseClick(picker + ' ' + button('取消'));
  await closed(picker, 'cancel the selected picture before import');
  await focus(returnTarget, 'return to the picture command after cancelling its dialog');
  await unchanged(starting);
  assert.equal(await imageModel(), undefined);

  await browse();
  await mouseClick(pickRow(image));
  await mouseClick(picker + ' .path-picker-accept:not(:disabled)');
  await closed(picker, 'the picture dialog closes after importing into its owning slide');
  const inserted = await until(imageModel, 'the same page receives the confirmed native picture');
  assert.equal((await state()).cursor, starting.cursor + 1);
  assert.equal((await deck()).slides[1].elements.length, initial.slides[1].elements.length);
  await until(() => complete(imageView(paper(1), inserted.id)), 'paint the selected image on the authoring canvas');
  const insertedControl = control('图片');
  const grouped = await evaluate(`${ui(insertedControl)}?.closest('[data-office-group]')?.dataset.officeGroup === 'compact'`);
  await focus(grouped ? control('图片') + '.office-group-trigger' : insertedControl, 'after insertion return to the live picture command');
  await history('撤销');
  await until(async () => !await imageModel(), 'undo the single picture insertion');
  await history('重做');
  await until(async () => (await imageModel())?.id === inserted.id, 'redo the same native image identity');

  await until(() => complete(imageView(paper(1), inserted.id)), 'finish repainting the restored picture and contextual ribbon');
  await tab('放映');
  const setup = control('设置放映');
  const beforeRange = await state();
  await mouseClick(setup);
  await focus(scope, 'the range dialog focuses the range selector');
  await key('Tab', 9, 8);
  await focus(rangeDialog + ' button[type=submit]', 'the range dialog contains reverse Tab');
  await range(2, 2);
  await mouseClick(rangeDialog + ' ' + button('取消'));
  await closed(rangeDialog, 'cancel a modified range');
  await focus(setup, 'return to the show settings action after cancel');
  await unchanged(beforeRange);
  assert.deepEqual((await deck()).showProperties, initial.showProperties);
  await mouseClick(setup);
  await range(2, 1);
  await mouseClick(rangeDialog + ' button[type=submit]');
  await until(() => visible(rangeDialog + ' [role="alert"]:not([hidden])'), 'report the invalid range inside the same dialog');
  await unchanged(beforeRange);
  await range(1, 1);
  const confirmRange = rangeDialog + ' button[type=submit]';
  await evaluate(`${ui(confirmRange)}.scrollIntoView({ block: 'nearest' })`);
  await until(() => mousePoint(confirmRange).catch(() => undefined), 'make the retry action visible below the reported range error');
  await mouseClick(confirmRange);
  await closed(rangeDialog, 'the valid range closes the dialog');
  await focus(setup, 'return to the rebuilt show setting after confirmation');
  assert.deepEqual((await deck()).showProperties.selection, { kind: 'range', start: 1, end: 1 });
  assert.equal((await state()).cursor, beforeRange.cursor + 1);
  await history('撤销');
  await until(async () => JSON.stringify((await deck()).showProperties) === JSON.stringify(initial.showProperties), 'undo the show range');
  await history('重做');
  await until(async () => (await deck()).showProperties.selection.kind === 'range', 'redo the show range');
  const beforeScreen = await state();

  const display = screenDialog + ' select[aria-label="放映屏幕"]';
  const screenTrigger = control('演讲者视图');
  await mouseClick(screenTrigger);
  await focus(display, 'focus the real display chooser in the presentation dialog');
  const displays = await evaluate('window.mokrew.presentationDisplays()');
  const values = await evaluate(`Array.from(${ui(display)}.options, option => Number(option.value))`);
  assert.deepEqual(values, displays.map(screen => screen.id));
  assert.ok(displays.length >= 1);
  await shot('pptx-ui-025-native-display-chooser');
  await mouseClick(screenDialog + ' ' + button('取消'));
  await closed(screenDialog, 'cancel the current display choice');
  await focus(screenTrigger, 'return to presenter controls after cancelling the display chooser');
  assert.equal(await visible(stage), false);
  await unchanged(beforeScreen);

  await saveDocument();
  const saved = unzipSync(readFileSync(path));
  const pictureBytes = readFileSync(join(project, image));
  const picturePart = Object.keys(saved).find(part => part.endsWith('.png') && Buffer.compare(saved[part], pictureBytes) === 0);
  assert.ok(picturePart, 'the native package contains the confirmed PNG bytes');
  const nativeDesign = Object.keys(entries).filter(part => /^ppt\/(slideMasters|slideLayouts|theme)\//u.test(part));
  assert.ok(nativeDesign.length > 0);
  for (const part of nativeDesign) assert.deepEqual(saved[part], entries[part], part);
  await reopenSavedOffice(name, paper(1));
  assert.deepEqual((await deck()).showProperties.selection, { kind: 'range', start: 1, end: 1 });
  assert.equal((await imageModel()).id, inserted.id);
  await edit();
  await tab('放映');
  await hit('play the saved one-slide scope', control('从头放映'));
  await until(() => evaluate(`${ui(stage)}?.dataset.slideId === ${JSON.stringify(initial.slides[0].id)}`), 'actual show uses the configured slide');
  await until(() => complete(stage + ` [data-presentation-shape="${inserted.id}"] img`), 'paint the saved PNG in the actual slideshow');
  assert.equal(await evaluate(`${ui('.office-slideshow[open] select[aria-label="跳转幻灯片"]')}.options.length`), 1);
  await shot('pptx-ui-025-reopened-picture-and-show-range');
  await key('Escape', 27);
  await closed(stage, 'leave the saved one-slide show');

  await evaluate(`(() => {
    const open = window.open;
    window.open = function (...args) {
      const audience = open.apply(this, args);
      if (args[1]?.startsWith('mokrew-presentation-')) window.pptxBoundaryAudience = audience;
      return audience;
    };
  })()`);
  await mouseClick(screenTrigger);
  await focus(display, 'choose the real macOS display for the reopened presentation');
  const chosenId = await evaluate(`Number(${ui(display)}.value)`);
  const chosenDisplay = displays.find(screen => screen.id === chosenId);
  assert.ok(chosenDisplay);
  await mouseClick(screenDialog + ' button[type=submit]');
  const audienceSlide = await until(() => evaluate(`(() => {
    const child = window.pptxBoundaryAudience;
    const audienceStage = child?.document.querySelector('.office-slideshow-stage');
    const picture = audienceStage?.querySelector('[data-presentation-shape="${inserted.id}"] img');
    return picture?.complete && picture.naturalWidth > 0 ? audienceStage.dataset.slideId : null;
  })()`), 'paint the saved picture in the real audience native window');
  assert.equal(audienceSlide, initial.slides[0].id);
  const { pixels: audiencePng, scale, targetId } = await capturePptxAudience(context);
  const painted = await loadImage(audiencePng);
  assert.deepEqual([painted.width, painted.height], [chosenDisplay.width, chosenDisplay.height].map(side => Math.round(side * scale)));
  await hit('close the presenter and the audience window', '.office-slide-presenter-dialog[open] ' + button('关闭'));
  const hasAudienceTarget = async () => (await fetch(debugHttp + '/json/list', { signal: AbortSignal.timeout(3000) })
    .then(reply => reply.json())).some(page => page.id === targetId);
  await until(async () => !await hasAudienceTarget(), 'closing the presenter releases its audience window').catch(async cause => {
    const parent = await evaluate(`({
      hasDialog: Boolean(document.querySelector('.office-slide-presenter-dialog')),
      open: Boolean(document.querySelector('.office-slide-presenter-dialog[open]')),
      visible: document.visibilityState, proxyClosed: window.pptxBoundaryAudience?.closed,
    })`).catch(error => error.message);
    throw new Error(JSON.stringify({ audienceTarget: await hasAudienceTarget(), parent }), { cause });
  });
  await focus(screenTrigger, 'ending the presentation returns to the presenter launch action');

  if (savedChecklistSamples) {
    copyFileSync(path, join(savedChecklistSamples, 'pptx-ui-025-picture-and-range-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'pptx-ui-025-physical-audience.png'), audiencePng);
    writeFileSync(join(savedChecklistSamples, 'pptx-ui-025-overlay-proof.json'), JSON.stringify({
      cancelled: ['layout', 'shape', 'table', 'transition', 'file', 'show range', 'audience display'],
      inserted: { slideId: initial.slides[0].id, shapeId: inserted.id, name: image, picturePart },
      savedRange: (await deck()).showProperties.selection, displays,
      audience: { slideId: audienceSlide, width: painted.width, height: painted.height, scale }, unchangedDesignParts: nativeDesign,
    }, null, 2) + '\n');
  }
  passed('PPTX-UI-025');
}
