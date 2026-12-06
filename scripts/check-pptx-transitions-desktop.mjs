import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { createCanvas, loadImage } from '@napi-rs/canvas';

const name = 'pptx-47-transition-directions-and-morph.pptx';
export const pptxTransitionFixtures = [name];

export async function checkPptxTransitionsDesktop(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed,
    hit, valueOf, toggleMax, resize, project, savedChecklistSamples, waitForForm, call, ui } = context;
  const surface = page => '.document-body .slide-surface[data-document-page="' + page + '"]';
  const show = '.office-slideshow[open]';
  const stage = show + ' .office-slideshow-stage';
  const ribbon = '.document-ribbon:not([hidden])';
  const tab = label => ribbon + ' [role=tab][aria-label=' + JSON.stringify(label) + ']';
  const control = (label, tag = 'button') => ribbon + ' ' + tag + '[aria-label=' + JSON.stringify(label) + ']';
  const picker = control('切换效果', 'select');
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
  await setSelect(picker, 'wipe');
  await setSelect(direction, 'd');
  await timing();
  await configure(['slow', '1250', 'yes', '']);
  await waitForForm();
  const preview = await evaluate(`(() => {
    ${ui(control('预览切换'))}.click();
    const effect = ${ui(surface(1))}.getAnimations()[0];
    if (!effect) return null;
    effect.pause();
    effect.currentTime = 850;
    return { duration: effect.effect.getTiming().duration, frames: effect.effect.getKeyframes() };
  })()`);
  assert.equal(preview?.duration, 1250);
  assert.match(preview.frames[0].clipPath, /^inset\(0(?:px)? 0(?:px)? 100%(?: 0(?:px)?)?\)$/u);
  await shot('checklist-pptx-47-wipe-preview');
  await evaluate(ui(surface(1)) + '.getAnimations().forEach(animation => animation.finish())');
  await timing();
  await configure(['slow', '1250', 'yes', '1600']);
  await waitForForm();

  await navigate(2);
  await select(picker, 'push');
  await hit('open selected-slide transition application', control('应用到指定页'));
  const targets = await evaluate(`Array.from(${ui(form + ' select')}.options, option => [option.text, option.value])`);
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
  await toggleMax(false);
  passed('PPTX-P200', 'PPTX-P201', 'PPTX-P202', 'PPTX-P203', 'PPTX-P204', 'PPTX-P205',
    'PPTX-E270', 'PPTX-E271', 'PPTX-E272', 'PPTX-E274', 'PPTX-E275', 'PPTX-E276', 'PPTX-E277');
}
