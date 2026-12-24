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
import { unzipSync } from 'fflate';

const fixture = 'regressions/pptx-97-transition-compatibility-branches.pptx';
const name = basename(fixture);
const slide = number => '.office-center .document-body .slide-surface[data-document-page="' + number + '"]:not([hidden])';
const ribbon = '.document-ribbon:not([hidden])';
const control = (label, tag = 'button') => ribbon + ' ' + tag + '[aria-label=' + JSON.stringify(label) + ']';
const effect = control('切换效果', 'select');
const matching = control('平滑匹配方式', 'select');
const form = '.form-popover form';
const authoredSlide = 'Mooring plan morph';
const targetSlide = 'Timing end marker';
const genericSlide = 'Push transition';

export const pptxTransitionCompatibilityFixtures = [fixture];

export async function checkPptxTransitionCompatibilityDesktop(context) {
  const { activeDocument, evaluate, hit, host, openOffice, passed, project, reopenSavedOffice,
    resize, saveDocument, savedChecklistSamples, shot, ui, until, valueOf, waitForForm } = context;
  const path = join(project, name);
  const original = readFileSync(path);
  const scoped = async page => (await host.runtime.dispatch('document.preview', {
    id: await activeDocument(), view:'pptx-agent-ast', selector:{ scope:'timing', page },
  })).content.pptx;
  const activate = () => hit('open the native Transitions ribbon', control('切换', '[role=tab]'));
  const edit = async () => {
    await hit('enter the native slide editor', '.document-mode[aria-label="编辑"]');
    await until(() => evaluate('Boolean(' + ui('.document-mode[aria-label="只读"]:not([aria-busy])') + ')'),
      'finish restoring the editor view before moving to another slide');
  };
  const go = async (page, title) => {
    const thumbnail = '.office-nav [data-slide-number="' + page + '"]';
    await hit('select slide ' + page, thumbnail);
    await until(() => evaluate(`${ui(thumbnail)}?.getAttribute('aria-current') === 'page'
      && ${ui(slide(page))}?.textContent.includes(${JSON.stringify(title)})`),
      'render authored content of slide ' + page);
  };
  const value = selector => evaluate(ui(selector) + '?.value');
  const see = (selector, expected) => until(async () => await value(selector) === expected, 'read current ribbon value ' + expected);
  const set = async (selector, next) => {
    await evaluate('window.previousMorphControl = ' + ui(selector));
    await valueOf(selector, next);
    await until(() => evaluate('!window.previousMorphControl.isConnected'), 'reload the actual ribbon after native AST edit');
    await see(selector, next);
  };
  const timing = () => hit('open the actual transition timing popover', control('效果和计时'));
  const formValues = () => evaluate(`Array.from(${ui(form)}.querySelectorAll('select,input'), element => element.value)`);
  const submit = async values => {
    await evaluate(`(() => {
      const form = ${ui(form)};
      const fields = [...form.querySelectorAll('select,input')];
      ${JSON.stringify(values)}.forEach((value, index) => { fields[index].value = value });
      form.requestSubmit();
    })()`);
    await waitForForm();
  };

  await resize(1760, 1040);
  await openOffice(name, slide(1));
  await edit();
  await go(3, authoredSlide);
  await activate();
  await see(effect, 'morph');
  await see(matching, 'byWord');
  const source = await scoped(3);
  assert.equal(source.transition.durationMs, 1250);
  assert.equal(source.transitionFallback.type, 'fade');
  assert.equal(source.transitionFallback.throughBlack, true);
  assert.equal(source.transitionFallback.sound.name, 'legacy-harbor.wav');
  await shot('pptx-97-authored-morph-branch');
  await set(matching, 'byChar');
  await timing();
  assert.deepEqual(await formValues(), ['slow','1250','yes','']);
  await submit(['slow','975.25','no','2600']);
  const edited = await scoped(3);
  assert.deepEqual(edited.transition, {
    type:'morph', morphOption:'byChar', advanceAfterMs:2600, advanceOnClick:false, durationMs:975.25, speed:'slow',
  });
  await hit('apply the native transition to a specified slide', control('应用到指定页'));
  const targets = await evaluate(`Array.from(${ui(form + ' select')}.options, option => [option.text, option.value])`);
  const destination = targets.find(([label]) => label === '第 4 页');
  assert.ok(destination);
  await submit([destination[1]]);
  await go(4, targetSlide);
  await see(effect, 'morph');
  await see(matching, 'byChar');
  const copied = await scoped(4);
  assert.deepEqual(copied.transition, edited.transition);
  assert.notEqual(copied.transitionFallback.sound.relationshipId, edited.transitionFallback.sound.relationshipId);
  assert.equal(copied.transitionFallback.sound.resourceId, edited.transitionFallback.sound.resourceId);
  await shot('pptx-97-live-copied-morph');

  await go(2, genericSlide);
  await see(effect, 'push');
  await set(effect, 'morph');
  await see(matching, 'byObject');
  const created = await scoped(2);
  assert.equal(created.transitionFallback.type, 'push');
  assert.equal(created.transitionFallback.direction, 'l');
  assert.equal(created.transition.advanceAfterMs, 3500);
  const preview = control('预览切换');
  assert.match(await evaluate(ui(preview) + '.title'), /匹配 [1-9]/u);
  const match = await evaluate(`(() => {
    ${ui(preview)}.click();
    const surface = ${ui(slide(2))};
    const objects = [...surface.querySelectorAll('[data-slide-text-object]')].flatMap(node => node.getAnimations())
      .filter(a => a.effect.getKeyframes().every(f => f.translate && f.scale));
    return { mode: surface.dataset.transitionPlayback, count: objects.length };
  })()`);
  assert.equal(match.mode,'object');
  assert.ok(match.count > 0);
  await until(() => evaluate('!' + ui(slide(2)) + '.dataset.transitionPlayback'), 'remove every morph track after preview');
  assert.deepEqual(readFileSync(path), original);
  await saveDocument();
  await reopenSavedOffice(name, slide(1));
  const cold = await scoped(4);
  assert.deepEqual(cold.transition, copied.transition);
  assert.deepEqual(cold.transitionFallback, copied.transitionFallback);
  await edit();
  await go(4, targetSlide);
  await activate();
  await see(effect, 'morph');
  await see(matching, 'byChar');
  await shot('pptx-97-cold-copied-morph');
  await go(2, genericSlide);
  await see(matching, 'byObject');
  assert.deepEqual((await scoped(2)).transitionFallback, created.transitionFallback);
  await go(3, authoredSlide);
  await see(matching, 'byChar');
  await timing();
  assert.deepEqual(await formValues(), ['slow','975.25','no','2600']);

  const before = unzipSync(original), after = unzipSync(readFileSync(path));
  assert.deepEqual(Object.keys(after).sort(), Object.keys(before).sort());
  const changed = Object.keys(after).filter(part => !Buffer.from(after[part]).equals(before[part])).sort();
  assert.deepEqual(changed, ['ppt/slides/_rels/slide4.xml.rels','ppt/slides/slide2.xml','ppt/slides/slide3.xml','ppt/slides/slide4.xml']);
  for (const number of [3,4]) {
    const xml = Buffer.from(after['ppt/slides/slide' + number + '.xml']).toString();
    assert.match(xml, /<p159:morph option="byChar"\s*\/>/u);
    assert.match(xml, /p14:dur="0.92s"/u);
    assert.match(xml, /p14:dur="578.125ms"/u);
    assert.match(xml, /<p15:prstTrans prst="curtains" invY="1"\s*\/>/u);
    assert.match(xml, /<p14:flip dir="r"\s*\/>/u);
    assert.match(xml, /<p:fade thruBlk="1"\s*\/>/u);
  }
  if (savedChecklistSamples) {
    copyFileSync(path, join(savedChecklistSamples, 'pptx-97-desktop-transition-compatible-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'pptx-97-desktop-transition-compatibility.json'),
      JSON.stringify({ source, edited, copied, cold, created, changed }, null, 2) + '\n');
  }
  passed('PPTX-P199','PPTX-P200','PPTX-P201','PPTX-P202','PPTX-P203','PPTX-P204','PPTX-P205',
    'PPTX-E270','PPTX-E271','PPTX-E274','PPTX-E276','PPTX-E277');
}
