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
import { unzipSync } from 'fflate';
import { pptxGuideDesktopDriver } from './check-pptx-slide-guides-desktop.mjs';

const fixture = 'pptx-v004-strict-animation-timeline-and-transitions.pptx';
export const pptxFocusShortcutFixtures = ['regressions/xsd-strict-timing/' + fixture];
const paper = '.office-center .document-body .slide-surface[data-document-page="1"]:not([hidden])';
const row = id => '.office-properties:not([hidden]) [data-slide-animation=' + JSON.stringify(id) + ']';
const stage = '.office-slideshow[open] .office-slideshow-stage';
const selected = '.office-properties:not([hidden]) [data-animation-control="select"][aria-pressed="true"]';
const button = label => 'button[aria-label=' + JSON.stringify(label) + ']';

export async function checkPptxFocusShortcutsDesktop(context) {
  const { call, evaluate, hit, mouseClick, passed, project, reopenSavedOffice, resize, savedChecklistSamples,
    shot, ui, until } = context;
  const { deck, open, painted, status, tab, tool, wait } = pptxGuideDesktopDriver(context);
  const path = join(project,fixture);
  const original = readFileSync(path);
  const effects = async () => (await deck()).slides[0].animations.map(effect => effect.id);
  const objects = async () => (await deck()).slides[0].elements.map(item => item.id);
  const press = async (key, modifiers = 0, repeated = false) => {
    const code = key.length === 1 ? 'Key' + key.toUpperCase() : key;
    const digit = key.length === 1 ? key.toUpperCase().charCodeAt(0) : { Delete:46, Backspace:8, Escape:27 }[key];
    const options = { key, code, modifiers, windowsVirtualKeyCode:digit };
    await call('Input.dispatchKeyEvent',{type:'rawKeyDown',...options});
    if (repeated) await call('Input.dispatchKeyEvent',{type:'rawKeyDown',...options,autoRepeat:true});
    await call('Input.dispatchKeyEvent',{type:'keyUp',...options});
  };
  const state = async () => ({ effects:await effects(), objects:await objects(), cursor:(await status()).cursor });
  const exact = expected => until(async () => JSON.stringify(await state()) === JSON.stringify(expected), 'paint the single expected shortcut transaction');
  const history = [];

  await resize(1650,980);
  await open(fixture);
  const layout = (await deck()).slides[0].layout.partPath;
  await tab('动画');
  await tool('动画窗格');
  const baseline = await state();
  assert.ok(baseline.effects.length > 1);
  const first = baseline.effects[0];
  const firstControl = row(first) + ' [data-animation-control="select"]';
  const desired = { ...baseline, effects:baseline.effects.slice(1), cursor:baseline.cursor + 1 };
  const choose = async () => {
    await wait(firstControl,'offer a tangible native animation row');
    await mouseClick(firstControl);
    await until(() => evaluate(`document.activeElement === ${ui(firstControl)}`),'focus the animation row with the actual pointer');
  };
  await evaluate(`(() => {
    window.pptxKeyRoute = [];
    window.addEventListener('keydown', event => {
      if (['a','c'].includes(event.key.toLowerCase())) setTimeout(() => window.pptxKeyRoute.push({
        key:event.key, prevented:event.defaultPrevented, focused:event.target.closest('[data-slide-animation]')?.dataset.slideAnimation,
      }),0);
    }, { capture:true });
  })()`);
  for (const [modifiers, alias, remove, redo] of [[4,'Command','Backspace','z'],[2,'Control','Delete','y']]) {
    await choose();
    await evaluate('window.pptxKeyRoute.length = 0');
    await press('a',modifiers);
    await press('c',modifiers);
    await until(() => evaluate('window.pptxKeyRoute.length === 2'),'observe both keyboard routes after dispatch');
    assert.deepEqual(await evaluate('window.pptxKeyRoute.slice(-2)'),[
      { key:'a', prevented:true, focused:first }, { key:'c', prevented:true, focused:first },
    ]);
    assert.deepEqual(await state(),baseline);
    assert.equal(await evaluate(`document.getSelection().toString()`),'');
    await press(remove,0,true);
    await exact(desired);
    await painted();
    assert.equal(await evaluate(`${ui(selected)}?.closest('[data-slide-animation]')?.dataset.slideAnimation`),baseline.effects[1]);
    await shot('pptx-ui-026-animation-after-' + alias.toLowerCase());
    await press('z',modifiers,true);
    await exact(baseline);
    await painted();
    await evaluate(`${ui(firstControl)}.focus({ preventScroll:true })`);
    await press(redo,modifiers | (redo === 'z' ? 8 : 0),true);
    await exact(desired);
    await painted();
    await evaluate(`${ui(row(baseline.effects[1]) + ' [data-animation-control="select"]')}.focus({ preventScroll:true })`);
    if (modifiers === 4) {
      await press('z',modifiers);
      await exact(baseline);
      await painted();
    } else {
      await press('s',modifiers,true);
      await until(async () => !(await status()).dirty,'save the one mutation through the focused animation pane');
      assert.notDeepEqual(readFileSync(path),original);
    }
    history.push({ alias, clear:remove, redo, fileSaved:modifiers === 2, cursor:desired.cursor });
  }
  const parts = unzipSync(readFileSync(path)), previous = unzipSync(original);
  const changed = Object.keys(previous).filter(part => !Buffer.from(previous[part]).equals(parts[part]));
  assert.deepEqual(changed,['ppt/slides/slide1.xml']);
  await reopenSavedOffice(fixture,paper);
  assert.deepEqual(await effects(),desired.effects);
  assert.deepEqual(await objects(),baseline.objects);
  assert.equal((await deck()).slides[0].layout.partPath,layout);
  await mouseClick('.document-reading-controls:not([hidden]) ' + button('从当前页放映'));
  await wait(stage,'play the native animation output in the actual stage');
  assert.equal(await evaluate(`document.activeElement === ${ui(stage)}`),true);
  const playing = await status();
  for (const modifiers of [4,2]) {
    for (const key of ['a','c','s','z']) await press(key,modifiers,true);
    await press('Delete',0,true);
  }
  assert.equal((await status()).revision,playing.revision);
  assert.deepEqual(await effects(),desired.effects);
  await shot('pptx-ui-026-native-animation-stage-focus');
  await hit('close the native presentation','.office-slideshow[open] ' + button('关闭'));
  if (savedChecklistSamples) {
    copyFileSync(path,join(savedChecklistSamples,'pptx-ui-026-animation-shortcut-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples,'pptx-ui-026-keyboard-proof.json'),JSON.stringify({
      platform:process.platform, baseline, desired, history, changed, layout, stageRevision:playing.revision,
    },null,2)+'\n');
  }
  passed('PPTX-UI-026 actual animation and audience focus, Command and Control mappings, one mutation under key repeat');
}
