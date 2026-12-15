import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { createCanvas, loadImage } from '@napi-rs/canvas';

const name = 'pptx-47-transition-directions-and-morph.pptx';
export const pptxTransitionFixtures = [name];

export async function checkPptxTransitionsDesktop(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed,
    hit, mouseClick, mousePoint, valueOf, toggleMax, resize, project, savedChecklistSamples, waitForForm,
    call, ui, activeDocument, host } = context;
  const surface = page => '.document-body .slide-surface[data-document-page="' + page + '"]';
  const show = '.office-slideshow[open]';
  const stage = show + ' .office-slideshow-stage';
  const ribbon = '.document-ribbon:not([hidden])';
  const tab = label => ribbon + ' [role=tab][aria-label=' + JSON.stringify(label) + ']';
  const control = (label, tag = 'button') => ribbon + ' ' + tag + '[aria-label=' + JSON.stringify(label) + ']';
  const picker = control('切换效果', 'select');
  const gallery = '.office-slide-transition-gallery';
  const choice = type => gallery + ' button[data-transition-choice=' + JSON.stringify(type) + ']';
  const stopPreview = control('停止切换预览') + ':not(:disabled)';
  const deck = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation.slides;
  const status = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
  const quick = label => '.office-quick-actions button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)';
  const direction = control('切换方向', 'select');
  const form = '.form-popover form';
  const file = join(project, name);
  const entry = (parts, path) => new TextDecoder().decode(parts[path]);
  const original = unzipSync(readFileSync(file));
  const edit = () => hit('open the native slide editor', '.document-mode[aria-label="编辑"]');
  const transitions = () => hit('open the Transitions ribbon', tab('切换'));
  const navigate = page => hit('select presentation page ' + page, '.office-nav [data-slide-number="' + page + '"]');
  const fieldValue = selector => evaluate(ui(selector) + '?.value');
  const select = (selector, expected) => until(async () => await fieldValue(selector) === expected, 'show ' + expected + ' in ' + selector);
  const setSelect = async (selector, expected) => {
    await evaluate('window.previousTransitionControl = ' + ui(selector));
    await valueOf(selector, expected);
    await until(() => evaluate('!window.previousTransitionControl.isConnected'), 'the ribbon reloads the edited native property');
    await select(selector, expected);
  };
  const content = (where, label) => until(() => evaluate(ui(where) + '?.textContent.includes(' + JSON.stringify(label) + ')'), 'render ' + label);
  const timing = () => hit('open native slide timing', control('效果和计时'));
  const dismiss = async () => {
    await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'Escape', code: 'Escape', windowsVirtualKeyCode: 27 });
    await call('Input.dispatchKeyEvent', { type: 'keyUp', key: 'Escape', code: 'Escape', windowsVirtualKeyCode: 27 });
    await waitForForm();
  };
  const values = () => evaluate(`Array.from(${ui(form)}.querySelectorAll('select,input'), input => input.value)`);
  const configure = desired => evaluate(`(() => {
    const form = ${ui(form)};
    const fields = Array.from(form.querySelectorAll('select,input'));
    ${JSON.stringify(desired)}.forEach((value, index) => { fields[index].value = value });
    form.requestSubmit();
  })()`);
  const start = async () => {
    await hit('open the Slide show ribbon', tab('放映'));
    await hit('start from the current slide', control('从当前页放映'));
  };
  const stop = () => hit('close the slide show', show + ' button[aria-label="关闭"]');
  const paintSample = async page => {
    const clip = await evaluate(`(() => {
      const box = ${ui(surface(page))}.getBoundingClientRect();
      return { x: Math.round(box.left + box.width / 4), y: Math.round(box.top + box.height / 4), width: 2, height: 2, scale: 1 };
    })()`);
    const { data } = await call('Page.captureScreenshot', { format: 'png', clip });
    const bitmap = await loadImage(Buffer.from(data, 'base64'));
    const canvas = createCanvas(bitmap.width, bitmap.height);
    const ctx = canvas.getContext('2d');
    ctx.drawImage(bitmap, 0, 0);
    return [...ctx.getImageData(0, 0, 1, 1).data];
  };

  await resize(1536, 944);
  await openOffice(name, surface(1));
  await content(surface(1), 'Breakwater sound cue');
  await edit();
  await transitions();
  await select(picker, 'push');
  await select(direction, 'u');
  await timing();
  assert.deepEqual(await values(), ['med', '750', 'no', '']);
  await dismiss();
  await start();
  await content(stage, 'Breakwater sound cue');
  const lockedPage = await evaluate(ui(stage) + '.dataset.slideId');
  await evaluate(ui(stage) + '.click()');
  assert.equal(await evaluate(ui(stage) + '.dataset.slideId'), lockedPage, 'disabled click advance keeps the slide in the show');
  await stop();

  await transitions();
  const beforeGallery = await status();
  await mouseClick(control('切换图库'));
  await until(() => evaluate(ui(choice('push')) + '?.getAttribute("aria-pressed") === "true"'), 'show the current transition in the visual gallery');
  await until(() => evaluate('getComputedStyle(' + ui(gallery) + ').opacity === "1"'), 'finish the visual gallery entrance');
  const hover = await mousePoint(choice('wipe'));
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...hover });
  const sampleTiming = await until(() => evaluate(`(() => {
    const tile = ${ui(choice('wipe'))};
    const sample = tile?.querySelector('.office-slide-transition-sample');
    const motion = sample?.getAnimations()[0];
    if (!motion) return;
    motion.pause();
    motion.currentTime = 175;
    return { duration: motion.effect.getTiming().duration, clip: motion.effect.getKeyframes()[0].clipPath };
  })()`), 'play an actual wipe in the hovered transition thumbnail');
  assert.equal(sampleTiming.duration, 480);
  assert.match(sampleTiming.clip, /^inset\(/u);
  assert.equal((await status()).revision, beforeGallery.revision);
  await shot('pptx-ui-102-transition-gallery');
  await mouseClick(choice('wipe'));
  await until(() => evaluate('!' + ui(gallery)), 'select the thumbnail and close the gallery');
  await select(picker, 'wipe');
  assert.equal((await status()).cursor, beforeGallery.cursor + 1);
  await setSelect(direction, 'd');
  await timing();
  await configure(['slow', '1250', 'yes', '']);
  await waitForForm();
  await mouseClick(control('预览切换'));
  const preview = await evaluate(`(() => {
    const surface = ${ui(surface(1))};
    const effect = surface.getAnimations()[0];
    if (!effect) return null;
    effect.pause();
    effect.currentTime = 850;
    window.editorTransitionForTest = { surface, effect, audio: surface.querySelector('audio') };
    return { duration: effect.effect.getTiming().duration, frames: effect.effect.getKeyframes() };
  })()`);
  assert.equal(preview?.duration, 1250);
  assert.match(preview.frames[0].clipPath, /^inset\(0(?:px)? 0(?:px)? 100%(?: 0(?:px)?)?\)$/u);
  const previewSource = await until(() => evaluate(`(() => {
    const audio = window.editorTransitionForTest.audio;
    return audio?.currentTime > .02 && audio.currentSrc;
  })()`), 'the authored transition audio plays with the editor preview');
  assert.ok(previewSource.startsWith('blob:'));
  await shot('checklist-pptx-47-wipe-preview');
  await mouseClick(stopPreview);
  const releasedPreview = () => until(() => evaluate(`(() => {
    const { surface, effect, audio } = window.editorTransitionForTest;
    return effect.playState === 'idle' && !surface.hasAttribute('data-slide-editor-preview')
      && !surface.getAnimations({subtree: true}).length && !surface.querySelector('[data-slide-transition-outgoing]')
      && audio.paused && !audio.isConnected && !audio.hasAttribute('src');
  })()`), 'release the transition effect and its audio resource');
  await releasedPreview();
  await mouseClick(control('预览切换'));
  await until(() => evaluate(`(() => {
    const surface = ${ui(surface(1))};
    const effect = surface.getAnimations()[0];
    const audio = surface.querySelector('audio');
    if (!effect || !audio) return false;
    effect.pause();
    window.editorTransitionForTest = { surface, effect, audio };
    return true;
  })()`), 'start a separate temporary preview before changing page');
  await navigate(2);
  await releasedPreview();
  await select(picker, 'push');
  await navigate(1);
  await select(picker, 'wipe');
  await timing();
  await configure(['slow', '1250', 'yes', '1600']);
  await waitForForm();

  await navigate(2);
  await select(picker, 'push');
  await hit('open selected-slide transition application', control('应用到指定页'));
  const targets = await evaluate(`Array.from(${ui(form + ' select')}.options, option => [option.text, option.value])`);
  assert.deepEqual(targets.map(([label]) => label), ['所有其他幻灯片（3 页）', '第 1 页', '第 3 页', '第 4 页']);
  const fourth = targets.find(([label]) => label === '第 4 页');
  assert.ok(fourth);
  await configure([fourth[1]]);
  await waitForForm();
  await navigate(4);
  await select(picker, 'push');
  await select(direction, 'l');
  await navigate(3);
  await select(picker, 'morph');
  await timing();
  await configure(['slow', '1050', 'no', '']);
  await waitForForm();
  await saveDocument();
  const saved = unzipSync(readFileSync(file));
  assert.deepEqual(saved['ppt/media/harbor-cue.wav'], original['ppt/media/harbor-cue.wav']);
  assert.match(entry(saved, 'ppt/slides/slide1.xml'),
    /<p:transition(?=[^>]*advClick="1")(?=[^>]*advTm="1600")(?=[^>]*:dur="1250")[^>]*><p:wipe dir="d"/u);
  assert.match(entry(saved, 'ppt/slides/slide1.xml'), /<p:snd r:embed="rIdHarborCue" name="harbor-cue.wav"/u);
  assert.deepEqual(saved['ppt/slides/slide2.xml'], original['ppt/slides/slide2.xml']);
  assert.match(entry(saved, 'ppt/slides/slide3.xml'), /<mc:Choice Requires="p159">[\s\S]+?<p159:morph option="byWord"\s*\/>[\s\S]+?<mc:Fallback>[\s\S]+?<p:fade thruBlk="1"/u);
  assert.match(entry(saved, 'ppt/slides/slide4.xml'), /advTm="3500"[^>]*><p:push dir="l"/u);

  await reopenSavedOffice(name, surface(1));
  await content(surface(1), 'Breakwater sound cue');
  await edit();
  await navigate(1);
  await transitions();
  await select(picker, 'wipe');
  await select(direction, 'd');
  await timing();
  assert.deepEqual(await values(), ['slow', '1250', 'yes', '1600']);
  await shot('checklist-pptx-47-reopened-timing');
  await dismiss();
  await start();
  await content(stage, 'Breakwater sound cue');
  await content(stage, 'Push transition');
  await content(stage, 'Mooring plan morph');
  await stop();
  await navigate(3);
  await transitions();
  await select(picker, 'morph');
  await content(surface(3), 'Mooring plan morph');
  await shot('checklist-pptx-47-reopened-morph');
  const beforeFallback = await paintSample(3);
  assert.ok(beforeFallback.slice(0, 3).some(channel => channel > 64));
  const fallbackDuration = await evaluate(`(() => {
    ${ui(control('预览切换'))}.click();
    const animation = ${ui(surface(3))}.getAnimations()[0];
    if (!animation) return null;
    const duration = animation.effect.getTiming().duration;
    animation.pause();
    animation.currentTime = duration / 2;
    return duration;
  })()`);
  assert.equal(fallbackDuration, 1000, 'the authored fallback uses its own slow duration');
  await until(async () => (await paintSample(3)).slice(0, 3).every(channel => channel <= 4),
    'the actual rendered Morph fallback fades through black');
  await shot('checklist-pptx-47-reopened-morph-fallback-black');
  await evaluate(ui(surface(3)) + '.getAnimations().forEach(animation => animation.finish())');
  await until(async () => (await paintSample(3)).every((channel, index) => channel === beforeFallback[index]),
    'the transition returns to the same rendered slide');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(file, join(savedChecklistSamples, 'pptx-47-desktop-reopened.pptx'));
  }
  await navigate(1);
  await select(picker, 'wipe');
  const toCompare = async () => (await deck()).map(slide => {
    const t = slide.transition;
    return [t?.type, t?.direction, t?.durationMs, t?.advanceOnClick, t?.advanceAfterMs, t?.sound?.name];
  });
  const beforeApplyAll = await toCompare();
  const allWipes = beforeApplyAll.map(() => beforeApplyAll[0]);
  const beforeBatch = await status();
  await hit('apply the current effect to the displayed page range', control('应用到指定页'));
  const beforeSubmission = await values();
  assert.deepEqual(beforeSubmission, ['*']);
  await shot('pptx-ui-102-transition-apply-all');
  await configure(['*']);
  await waitForForm();
  assert.deepEqual(await toCompare(), allWipes);
  assert.equal((await status()).cursor, beforeBatch.cursor + 1);
  await hit('undo the entire other-slide range', quick('撤销'));
  await until(async () => (await status()).cursor === beforeBatch.cursor, 'undo every copied transition in one action');
  assert.deepEqual(await toCompare(), beforeApplyAll);
  await hit('redo the entire other-slide range', quick('重做'));
  await until(async () => (await status()).cursor === beforeBatch.cursor + 1, 'redo every transition in one action');
  assert.deepEqual(await toCompare(), allWipes);
  await saveDocument();
  await reopenSavedOffice(name, surface(1));
  assert.deepEqual(await toCompare(), allWipes);
  await edit();
  await navigate(2);
  await hit('open the Slide show ribbon', tab('放映'));
  await mouseClick(control('从当前页放映'));
  await content(stage, 'Push transition');
  const stageEffectDuration = await until(() => evaluate(`(() => {
    const surface = ${ui(stage + ' .slide-surface')};
    const animation = surface?.getAnimations().find(candidate => candidate.effect.getKeyframes()[0].clipPath);
    if (!animation) return;
    window.showTransitionForTest = { surface, animation, audio: ${ui(show + ' audio.office-slideshow-transition-audio')} };
    return animation.effect.getTiming().duration;
  })()`), 'measure the newly copied effect on the actual show stage');
  assert.equal(stageEffectDuration, 1250);
  await mouseClick(show + ' button[aria-label="下一页"]');
  await content(stage, 'Mooring plan morph');
  assert.equal(await evaluate('window.showTransitionForTest.animation.playState'), 'idle');
  await until(() => evaluate(`!${ui(stage)}?.querySelector('.office-slide-transition-layer,[data-transition-playback]') &&
    !window.showTransitionForTest.surface.isConnected`), 'remove the interrupted transition surface and the outgoing layer');
  await stop();
  await until(() => evaluate('window.showTransitionForTest.audio.paused && !window.showTransitionForTest.audio.hasAttribute("src")'),
    'release the active show audio on close');
  if (savedChecklistSamples) {
    copyFileSync(file, join(savedChecklistSamples, 'pptx-47-transition-all-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'transition-ui-evidence.json'), JSON.stringify({
      targets, beforeApplyAll, afterApplyAll: allWipes, sampleTiming, stageEffectDuration,
    }, null, 2) + '\n');
  }
  await toggleMax(false);
  passed('PPTX-P200', 'PPTX-P201', 'PPTX-P202', 'PPTX-P203', 'PPTX-P204', 'PPTX-P205',
    'PPTX-E270', 'PPTX-E271', 'PPTX-E272', 'PPTX-E274', 'PPTX-E275', 'PPTX-E276', 'PPTX-E277');
}
