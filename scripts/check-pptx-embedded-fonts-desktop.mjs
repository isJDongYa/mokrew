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
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const name = 'pptx-46-embedded-font-metrics-and-fallback.pptx';
const embeddedFamily = 'Echo Ink Fixture Metric';
const missingFamily = 'Echo Ink Absent Slide Typeface 64';
export const pptxEmbeddedFontFixtures = [name];
export async function checkPptxEmbeddedFontsDesktop(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed, hit, valueOf, toggleMax,
    resize, project, savedChecklistSamples, ui, waitForForm, call, host, activeDocument } = context;
  const surface = '.document-body .slide-surface';
  const slide = number => surface + '[data-document-page="' + number + '"]:not([hidden])';
  const face = (number,id) => slide(number) + ' [data-slide-text-object="slide:' + id + '"] .slide-text-paragraph:nth-of-type(2) span';
  const caption = label => 'button[aria-label=' + JSON.stringify(label) + ']';
  const filePath = join(project,name);
  const original = unzipSync(readFileSync(filePath));
  const exists = (selector,label) => until(() => evaluate('Boolean(' + ui(selector) + ')'),label);
  async function jump(index) {
    await valueOf('.slide-picker',String(index));
    await exists(slide(index),'font specimen slide ' + index);
    await evaluate('document.fonts.ready.then(() => new Promise(resolve => requestAnimationFrame(() => resolve(true))))');
  }
  async function single() {
    await hit('single slide reader','.document-reading-controls:not([hidden]) .page-mode-controls button:nth-of-type(2)');
  }
  async function inspectEmbedded() {
    await exists(face(1,4) + '[data-slide-font-embedded=' + JSON.stringify(embeddedFamily) + ']', 'native embedded family used');
    const metrics = await evaluate(`(() => {
      const spec = ${JSON.stringify([4,5,6,7].map(id => face(1,id)))}.map(selector => document.querySelector(selector));
      const resolved = spec.map(node => {
        const computed = getComputedStyle(node);
        const range = document.createRange();
        range.selectNodeContents(node);
        return { family:computed.fontFamily.split(',')[0].replaceAll('"',''), width:range.getBoundingClientRect().width,
          weight:computed.fontWeight, style:computed.fontStyle, nodeMode:node.dataset.slideFontEmbedded };
      });
      const installed = [...document.fonts].filter(font => font.family === resolved[0].family).map(font => [font.weight,font.style,font.status]);
      return { resolved, installed };
    })()`);
    assert.ok(metrics.resolved.every(run => run.family.startsWith('mokrew Slide Font') && run.nodeMode === embeddedFamily));
    assert.deepEqual(metrics.resolved.map(run => [run.weight,run.style]),[['400','normal'],['700','normal'],['400','italic'],['700','italic']]);
    assert.deepEqual(metrics.installed.sort(),[
      ['bold','italic','loaded'],['bold','normal','loaded'],['normal','italic','loaded'],['normal','normal','loaded'],
    ]);
    assert.ok(metrics.resolved.every(run => run.width > 20));
    return metrics.resolved.map(run => run.width);
  }
  async function inspectSubstitution(width) {
    await exists(face(2,4) + '[data-slide-font-missing=' + JSON.stringify(missingFamily) + '][data-slide-font-substitute="sans-serif"]',
      'missing source font renders with explicit substitute');
    const missing = '.document-pane .office-font-warning:not([hidden])';
    await hit('show missing font substitutions', missing);
    await exists('[role=menuitem][aria-label=' + JSON.stringify(missingFamily + ' · 已替换为 sans-serif') + ']',
      'status names original and substituted face');
    await call('Input.dispatchKeyEvent',{type:'keyDown',key:'Escape',windowsVirtualKeyCode:27});
    await call('Input.dispatchKeyEvent',{type:'keyUp',key:'Escape',windowsVirtualKeyCode:27});
    const fallback = await evaluate('[' + ui(face(2,4)) + ',' + ui(face(2,5)) + '].map(node => [getComputedStyle(node).fontFamily,node.getBoundingClientRect().width])');
    assert.equal(fallback[0][0],fallback[1][0]);
    assert.ok(Math.abs(fallback[0][1]-fallback[1][1]) < 1);
    assert.ok(Math.abs(width-fallback[0][1]) > 6,'loaded face metrics differ from a fallback');
  }

  await resize(1536,950);
  await openOffice(name,surface);
  await single();
  await jump(1);
  const widths = await inspectEmbedded();
  await shot('checklist-pptx-46-embedded-font-faces');
  await jump(2);
  await inspectSubstitution(widths[0]);
  await shot('checklist-pptx-46-font-substitution');
  await jump(1);
  await hit('enter editable presentation',caption('编辑') + '.document-mode');
  await exists('.document-mode[aria-label="只读"]:not([aria-busy])', 'finish entering the editable presentation');
  await hit('search the ribbon commands', '.document-ribbon:not([hidden]) ' + caption('查找命令'));
  const search = '.office-command-search input[type=search]';
  await exists(search, 'open the command finder');
  await evaluate(`(() => {
    const field = ${ui(search)};
    field.value = '替换文字';
    field.dispatchEvent(new Event('input', { bubbles: true }));
  })()`);
  await hit('replace title without touching font settings', '.office-command-result[aria-label="替换文字"]:not(:disabled)');
  await exists('.form-popover input[aria-label="替换为"]', 'mount the native text replacement fields');
  await evaluate(`(() => {
    const form = document.querySelector('.form-popover form') || document.querySelector('form.form-popover');
    form.querySelector('[aria-label="查找"]').value='Pressure gauge lettering';
    form.querySelector('[aria-label="替换为"]').value='Temporary font draft';
    const original = FontFace.prototype.load;
    const gate = new Promise(resolve => { window.resumeSlideFonts = () => {
      FontFace.prototype.load = original;
      resolve();
    } });
    window.lateSlideTitles = [];
    window.lateSlideObserver = new MutationObserver(() => {
      if (document.querySelector('.document-body .slide-surface')?.textContent.includes('Temporary font draft'))
        window.lateSlideTitles.push('stale');
    });
    window.lateSlideObserver.observe(document.body, {childList:true,subtree:true,characterData:true});
    FontFace.prototype.load = function() {
      const face = original.call(this);
      if (!this.family.includes('mokrew Slide Font')) return face;
      window.slideFontDelayed = true;
      return gate.then(()=>face);
    };
    form.requestSubmit();
  })()`);
  try {
    await until(()=>evaluate('window.slideFontDelayed && Boolean(document.querySelector("[data-slide-fonts-pending]"))'),
      'hold embedded fonts at the first revision');
    const id=await activeDocument();
    const {revision}=await host.runtime.dispatch('document.status',{id});
    await host.runtime.dispatch('document.command',{id,revision,command:{kind:'presentation.replaceText',slideId:'256',
      search:'Temporary font draft',replacement:'Pressure gauge type review'}});
  } finally {
    await evaluate('window.resumeSlideFonts()');
  }
  await waitForForm();
  await until(()=>evaluate(`${ui(slide(1))}?.textContent.includes('Pressure gauge type review') && !document.querySelector('[data-slide-fonts-pending]')`),
    'publish only the newest content after the delayed font resolves');
  assert.deepEqual(await evaluate('window.lateSlideObserver.disconnect(), window.lateSlideTitles'),[]);
  await inspectEmbedded();
  await saveDocument();
  const zip = unzipSync(readFileSync(filePath));
  for (const [part,bytes] of Object.entries(original)) if (part !== 'ppt/slides/slide1.xml') assert.deepEqual(zip[part],bytes,part);
  await reopenSavedOffice(name,surface);
  await single();
  await jump(1);
  const reopened = await inspectEmbedded();
  assert.ok(reopened.every((width,index) => Math.abs(width-widths[index]) < .4));
  assert.match(await evaluate(ui(slide(1)) + '.textContent'),/Pressure gauge type review/u);
  await shot('checklist-pptx-46-font-metrics-reopened');
  await jump(2);
  await inspectSubstitution(reopened[0]);
  await shot('checklist-pptx-46-font-substitution-reopened');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(filePath,join(savedChecklistSamples,'pptx-46-embedded-fonts-desktop-reopened.pptx'));
  }
  passed('PPTX-R035','PPTX-R036');
  await toggleMax(false);
}
