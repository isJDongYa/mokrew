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

const name = 'pptx-50-mtx-compressed-embedded-font.pptx';
export const pptxFontMtxFixtures = [name];

export async function checkPptxFontMtxDesktop(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed, hit, valueOf, toggleMax,
    resize, project, savedChecklistSamples, ui, waitForForm } = context;
  const surface = '.document-body .slide-surface';
  const page = surface + '[data-document-page="1"]:not([hidden])';
  const glyphs = id => page + ' [data-slide-text-object="slide:' + id + '"] .slide-text-paragraph:nth-of-type(2) span';
  const caption = label => 'button[aria-label=' + JSON.stringify(label) + ']';
  const filePath = join(project,name);
  const original = unzipSync(readFileSync(filePath));
  async function firstSlide() {
    await hit('single slide reader','.document-reading-controls:not([hidden]) .page-mode-controls button:nth-of-type(2)');
    await valueOf('.slide-picker','1');
    await until(() => evaluate('Boolean(' + ui(glyphs(4) + '[data-slide-font-embedded="FontAwesome"]') + ')'),
      'MTX face assigned to visible run');
    await evaluate('document.fonts.ready.then(() => new Promise(resolve => requestAnimationFrame(() => resolve(true))))');
  }
  async function compare() {
    const measurements = await evaluate(`(() => {
      const ranges = [${ui(glyphs(4))},${ui(glyphs(5))}];
      const results = ranges.map(run => {
        const layout = getComputedStyle(run);
        const family = layout.fontFamily.split(',')[0].replaceAll('"','');
        const loaded = [...document.fonts].some(face => face.family === family && face.status === 'loaded');
        const canvas = new OffscreenCanvas(220,100);
        const ctx = canvas.getContext('2d');
        ctx.font = '54px "' + family + '"';
        ctx.textBaseline = 'alphabetic';
        ctx.fillText(run.textContent,4,65);
        const pixels = ctx.getImageData(0,0,220,100).data;
        const width = ctx.measureText(run.textContent).width;
        return { loaded, width, pixels, family };
      });
      let ink = 0;
      let difference = 0;
      for (let i = 3; i < results[0].pixels.length; i+=4) {
        if (results[0].pixels[i] > 72) ink++;
        if (Math.abs(results[0].pixels[i] - results[1].pixels[i]) > 25) difference++;
      }
      return { fonts: results.map(({ loaded,width,family }) => ({ loaded,width,family })), ink, difference };
    })()`);
    assert.ok(measurements.fonts.every(font => font.loaded && font.width > 100),JSON.stringify(measurements));
    assert.notEqual(measurements.fonts[0].family,measurements.fonts[1].family);
    assert.ok(Math.abs(measurements.fonts[0].width - measurements.fonts[1].width) <= .1,JSON.stringify(measurements));
    assert.ok(measurements.ink > 1700 && measurements.difference / measurements.ink < .02,JSON.stringify(measurements));
  }

  await resize(1536,950);
  await openOffice(name,surface);
  await firstSlide();
  await compare();
  await shot('checklist-pptx-50-mtx-compressed-font');
  await hit('enter editable presentation',caption('编辑') + '.document-mode');
  await hit('replace title without modifying the font','.document-ribbon:not([hidden]) ' + caption('替换文字'));
  await evaluate(`(() => {
    const form = document.querySelector('.form-popover form') || document.querySelector('form.form-popover');
    form.querySelector('[aria-label="查找"]').value='Compressed typeface verification';
    form.querySelector('[aria-label="替换为"]').value='Compressed typeface verified';
    form.requestSubmit();
  })()`);
  await waitForForm();
  await saveDocument();
  const zip = unzipSync(readFileSync(filePath));
  for (const [part,bytes] of Object.entries(original)) if (part !== 'ppt/slides/slide1.xml') assert.deepEqual(zip[part],bytes,part);
  await reopenSavedOffice(name,surface);
  await firstSlide();
  await compare();
  assert.match(await evaluate(ui(page) + '.textContent'),/Compressed typeface verified/u);
  await shot('checklist-pptx-50-mtx-font-saved-reopened');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(filePath,join(savedChecklistSamples,'pptx-50-mtx-font-desktop-reopened.pptx'));
  }
  passed('PPTX-R035 MTX');
  await toggleMax(false);
}
