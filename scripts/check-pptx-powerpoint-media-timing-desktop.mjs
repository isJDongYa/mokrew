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
import { readFileSync } from 'node:fs';
import { join } from 'node:path';

const media = 'V015-h264-color-card-poster.pptx';
const timing = 'V016-intake-gate-trigger.pptx';
const expectedPoster = 'pptx-80-background-inspection.png';
export const pptxPowerPointMediaTimingFixtures = [media,timing].map(name => join('powerpoint-interop', name)).concat(expectedPoster);

export async function checkPptxPowerPointMediaTimingDesktop(context) {
  const { call,evaluate,hit,mouseClick,openOffice,passed,project,resize,shot,toggleMax,ui,until,valueOf } = context;
  const slide = '.document-body .slide-surface[data-document-page="1"]:not([hidden])';
  const poster = `${slide} .office-slide-media-frame img`;
  const dialog = '.office-slideshow[open]';
  const stage = `${dialog} .office-slideshow-stage`;
  const trigger = `${stage} [data-presentation-shape="4"]`;
  const target = `${stage} [data-presentation-shape="5"]`;
  await resize(1536,944);
  await openOffice(media,slide);
  await until(() => evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(poster)})).some(image=>image.naturalWidth > 0)`),
    'load a poster image in the saved H.264 deck');
  const expected = readFileSync(join(project,expectedPoster)).toString('base64');
  const compared = await evaluate(`(async () => {
    const bytes = Uint8Array.from(atob(${JSON.stringify(expected)}), value=>value.charCodeAt(0));
    const bitmap = await createImageBitmap(new Blob([bytes],{type:'image/png'}));
    const context = new OffscreenCanvas(bitmap.width,bitmap.height).getContext('2d',{willReadFrequently:true});
    const raster = image => {
      context.clearRect(0,0,bitmap.width,bitmap.height);
      context.drawImage(image,0,0);
      return context.getImageData(0,0,bitmap.width,bitmap.height).data;
    };
    const reference = raster(bitmap);
    const matches = [...document.querySelectorAll(${JSON.stringify(poster)})].filter(image=>{
      const bounds = image.getBoundingClientRect();
      if (!bounds.width || !bounds.height || image.naturalWidth!==bitmap.width || image.naturalHeight!==bitmap.height) return false;
      return raster(image).every((value,index)=>value===reference[index]);
    });
    return {matches:matches.length};
  })()`);
  assert.equal(compared.matches,1,'the rendered video poster has the exact replacement pixels');
  await shot('pptx-v015-h264-replacement-poster');
  await toggleMax(false);

  await call('Emulation.setEmulatedMedia',{ features:[{ name:'prefers-reduced-motion',value:'no-preference' }] });
  await openOffice(timing,slide);
  await hit('open native slide editing mode','.document-mode[aria-label="编辑"]');
  await hit('show the Slide Show ribbon','.document-ribbon:not([hidden]) [role=tab][aria-label="放映"]');
  await mouseClick('.document-ribbon:not([hidden]) button[aria-label="从当前页放映"]');
  await until(() => evaluate(`${ui(trigger)}?.textContent.includes("Intake gate") && getComputedStyle(${ui(target)}).opacity === "0"`),
    'keep Process check hidden while its trigger is visible');
  await shot('pptx-v016-before-intake-gate');
  await mouseClick(trigger);
  const effect = await until(() => evaluate(`${ui(target)}?.getAnimations().map(item=>item.effect?.getTiming()).find(item=>item?.duration===420)`),
    'start the 420 ms native fade by clicking Intake gate');
  assert.equal(effect.delay,250);
  await until(() => evaluate(`${ui(target)}?.textContent.includes("Process check") && getComputedStyle(${ui(target)}).opacity === "1"`),
    'render the target on the same slide after the authored delay and fade');
  await shot('pptx-v016-after-intake-gate');
  const at = id => until(() => evaluate(ui(stage) + '?.dataset.slideId === ' + JSON.stringify(id)), 'reach V16 slide ' + id);
  const previous = dialog + ' button[aria-label="上一页"]';
  const picker = dialog + ' select[aria-label="跳转幻灯片"]';
  const state = opacity => until(() => evaluate(`(() => {
    const stage = ${ui(stage)}, trigger = ${ui(trigger)}, target = ${ui(target)};
    return trigger?.getAttribute('role') === 'button' && target &&
      getComputedStyle(target).opacity === '${opacity}' &&
      stage.querySelectorAll('.slide-surface').length === 1 &&
      !stage.querySelector('.office-slide-transition-layer') &&
      target.getAnimations().length === ${Number(opacity)};
  })()`), 'verify one live V16 target with opacity ' + opacity);
  await state(1);
  await mouseClick(dialog + ' button[aria-label="下一页"]');
  await at('257');
  await mouseClick(previous);
  await at('256');
  await state(1);
  await mouseClick(previous);
  await state(0);
  await mouseClick(trigger);
  await state(1);
  await valueOf(picker, '1');
  await at('257');
  await valueOf(picker, '0');
  await at('256');
  await state(0);
  await mouseClick(trigger);
  await state(1);
  await shot('pptx-v016-revealed-after-jump');
  await hit('exit slideshow',`${dialog} button[aria-label="关闭"]`);
  await toggleMax(false);
  passed('PPTX V015/V016 exact-file mokrew rendering and trigger preflight');
}
