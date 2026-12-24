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
import { unzipSync, strFromU8 } from 'fflate';

const name = 'pptx-59-unsupported-media-and-poster.pptx';
export const pptxMediaFallbackFixtures = [name];

export async function checkPptxMediaFallbackDesktop(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed, hit, valueOf,
    resize, project, savedChecklistSamples, ui, toggleMax } = context;
  const surface = '.document-body .slide-surface';
  const page = number => surface + '[data-document-page="' + number + '"]:not([hidden])';
  const shape = (pageNumber,id) => page(pageNumber) + ' [data-slide-text-object="slide:' + id + '"]';
  const media = (pageNumber,id) => shape(pageNumber,id) + ' .office-slide-media-frame';
  const poster = (pageNumber,id) => media(pageNumber,id) + ' > img';
  const status = (id,reason) => media(1,id) + '[data-slide-media-status="' + reason + '"] .office-slide-media-status';
  const play = (pageNumber,id) => media(pageNumber,id) + ' .office-slide-play';
  const caption = label => 'button[aria-label=' + JSON.stringify(label) + ']';
  const ribbon = '.document-ribbon:not([hidden]) ';
  const filePath = join(project,name);
  const original = unzipSync(readFileSync(filePath));
  const exists = (selector,label) => until(() => evaluate('Boolean(' + ui(selector) + ')'),label);
  async function jump(index) {
    await valueOf('.slide-picker',String(index));
    await exists(page(index),'media fallback page ' + index);
    await evaluate('document.fonts.ready.then(() => new Promise(resolve => requestAnimationFrame(() => resolve(true))))');
  }
  async function single() {
    await hit('single slide reader','.document-reading-controls:not([hidden]) .page-mode-controls button:nth-of-type(2)');
  }
  async function verifyPoster(pageNumber,id) {
    const selector = poster(pageNumber,id);
    await until(() => evaluate(ui(selector) + '?.naturalWidth > 0'),'authored PNG decodes and renders');
    const snapshot = await evaluate(`(() => {
      const image = ${ui(selector)};
      const rect = image.getBoundingClientRect();
      const canvas = new OffscreenCanvas(16,16);
      const ctx = canvas.getContext('2d');
      ctx.drawImage(image,0,0,16,16);
      return { png:image.src.startsWith('data:image/png;'), size:[image.naturalWidth,image.naturalHeight],
        painted:[rect.width,rect.height], pixels:[...ctx.getImageData(0,0,16,16).data] };
    })()`);
    assert.equal(snapshot.png,true);
    assert.ok(snapshot.painted[0] > 130 && snapshot.painted[1] > 70,JSON.stringify(snapshot.painted));
    return snapshot;
  }
  async function verifyFailures() {
    await exists(status(4,'unsupported-format'),'unsupported AVI is labeled on its own frame');
    await exists(status(6,'missing-source'),'missing linked file is labeled on its own frame');
    assert.equal(await evaluate(ui(status(4,'unsupported-format')) + '.getAttribute("aria-label")'),
      'Legacy AVI playback · 此媒体格式无法播放');
    assert.equal(await evaluate(ui(status(6,'missing-source')) + '.getAttribute("aria-label")'),
      'Missing linked preview · 缺少媒体源');
    assert.equal(await evaluate(ui(play(1,4)) + ' === null && ' + ui(play(1,6)) + ' === null'),true);
    const before = await verifyPoster(1,5);
    await hit('try decoding the unsupported codec with its known MP4 MIME type',play(1,5));
    await exists(status(5,'decode-error'),'actual decoder rejection restores the MP4 poster and labels its frame');
    assert.equal(await evaluate(ui(status(5,'decode-error')) + '.getAttribute("aria-label")'),
      'MP4 Part 2 playback · 媒体无法解码');
    assert.deepEqual(await verifyPoster(1,5),before);
    for (const id of [4,6]) assert.deepEqual((await verifyPoster(1,id)).pixels,before.pixels);
    assert.equal(await evaluate("performance.getEntriesByType('resource').some(entry=>entry.name.includes('MokrewFixtureSourceWasRemoved'))"),false);
    return before.pixels;
  }

  await resize(1536,950);
  await openOffice(name,surface);
  await single();
  await jump(1);
  const originalPixels = await verifyFailures();
  await shot('checklist-pptx-59-media-status-and-author-poster');
  await jump(2);
  assert.deepEqual((await verifyPoster(2,4)).pixels,originalPixels);
  await hit('start supported H.264 video',play(2,4));
  await until(() => evaluate(ui(media(2,4) +' video') + '?.currentTime > .06'),'supported H.264 still plays');
  await jump(1);
  await hit('enter PPTX edit mode',caption('编辑') + '.document-mode');
  await hit('select video frame with unsupported codec',shape(1,5) + '[data-slide-shape]');
  await hit('open View ribbon',ribbon + '[role=tab][data-office-tab=view]');
  await hit('open object properties pane',ribbon + caption('属性窗格'));
  const y = '.document-pane input[aria-label="上（pt）"]:not(:disabled)';
  await exists(y,'native video frame top coordinate');
  const oldTop = await evaluate(ui(shape(1,5)) + '.style.top');
  await valueOf(y,'182');
  await until(() => evaluate(ui(shape(1,5)) + '?.style.top !== ' + JSON.stringify(oldTop)),'move native video frame');
  await saveDocument();
  const saved = unzipSync(readFileSync(filePath));
  for (const [part,content] of Object.entries(original)) if (part !== 'ppt/slides/slide1.xml') assert.deepEqual(saved[part],content,part);
  assert.match(strFromU8(saved['ppt/slides/slide1.xml']),/<a:off x="4450000" y="2311400"\/>/u);
  await reopenSavedOffice(name,surface);
  await single();
  await jump(1);
  assert.deepEqual(await verifyFailures(),originalPixels);
  await shot('checklist-pptx-59-unsupported-media-saved-reopened');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(filePath,join(savedChecklistSamples,'pptx-59-media-fallback-desktop-reopened.pptx'));
  }
  passed('PPTX-R048','PPTX-V018');
  await toggleMax(false);
}
