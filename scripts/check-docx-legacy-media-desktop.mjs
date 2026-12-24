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
import {localDocxDriver} from './check-docx-visual-desktop.mjs';
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { createCanvas, loadImage } from '@napi-rs/canvas';
import { unzipSync } from 'fflate';

const filename = 'docx-70-archived-gate-markings.docx';
const fallback = '.document-body [data-word-vml-image="tidal-vml-fallback"] img[src]';
const ole = '.document-body [data-word-embedded-object="archive-capsule-preview"] img[src]';
const ink = '.document-body [data-word-ink="70"]';
const paper = '.document-body .office-page[data-document-page="1"]';
const addition = 'The archive supervisor reviewed the recovered gate markings.';

export const wordLegacyMediaFixtures = [filename];

export async function checkDocxLegacyMedia(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, hit, click, valueOf, toggleMax, project,
    savedChecklistSamples, ui, call, waitForForm, passed } = context;
  const path = join(project,filename);
  const before = unzipSync(readFileSync(path));
  const shown = (selector, text) => until(() => evaluate(ui(selector) + '?.innerText.includes(' + JSON.stringify(text) + ')'), 'paint ' + text);
  const relocate = selector => evaluate(ui(selector) + '.scrollIntoView({ block:"center" })');
  const readyImage = async (selector, label) => {
    await until(() => evaluate(ui(selector) + '?.naturalWidth > 0'), 'decode ' + label);
    assert.equal(await evaluate(ui(selector) + '.alt'),label);
  };
  const verifyInk = async name => {
    await until(() => evaluate(ui(ink) + '?.querySelectorAll("polyline").length === 2'), 'render only the two pen-down traces');
    assert.equal(await evaluate(ui(ink) + '.getAttribute("aria-label")'),'Surveys logged in archived ink');
    const lines = await evaluate(`Array.from(${ui(ink)}.querySelectorAll("polyline"),node => [
      node.getAttribute("stroke"), node.getAttribute("stroke-linecap"), node.getAttribute("points").split(" ").length,
    ])`);
    assert.deepEqual(lines,[['#256383','round',4],['#a34732','square',3]]);
    await relocate(ink);
    const box = await evaluate(`(() => {
      const rect = ${ui(ink)}.getBoundingClientRect();
      return { x:Math.floor(rect.left), y:Math.floor(rect.top), width:Math.ceil(rect.width), height:Math.ceil(rect.height) };
    })()`);
    const capture = await call('Page.captureScreenshot',{ format:'png' });
    const preview = await loadImage(Buffer.from(capture.data,'base64'));
    assert.ok(box.width > 100 && box.height > 50);
    assert.ok(box.x >= 0 && box.y >= 0 && box.x + box.width <= preview.width && box.y + box.height <= preview.height);
    const canvas = createCanvas(box.width,box.height);
    const ctx = canvas.getContext('2d');
    ctx.drawImage(preview, box.x, box.y, box.width, box.height, 0, 0, box.width, box.height);
    const pixels = ctx.getImageData(0,0,box.width,box.height).data;
    const expected = [[37,99,131],[163,71,50]];
    const matches = [0,0];
    for (let index = 0; index < pixels.length; index += 4) {
      for (const [color, rgb] of expected.entries()) {
        if (rgb.every((channel, idx) => Math.abs(pixels[index + idx] - channel) <= 2)) matches[color] += 1;
      }
    }
    assert.ok(matches.every(count => count > 30),JSON.stringify(matches));
    await shot(name);
  };

  await openOffice(filename,paper);
  await shown(paper,'Archived Gate Markings');
  await readyImage(fallback,'Emergency gate seal fallback');
  await readyImage(ole,'Archive capsule verification scan');
  assert.doesNotMatch(await evaluate(ui('.document-body') + '.innerText'),/Inactive future rendering branch/u);
  await relocate(fallback);
  await shot('checklist-docx-70-original-vml-fallback');
  await verifyInk('checklist-docx-70-original-ink');
  await hit('open the native editor','.document-mode[aria-label="编辑"]');
  await hit('open Word Insert tools','[role=tab][aria-label="插入"]');
  await hit('write a native paragraph alongside the archived drawings','.document-ribbon button[aria-label="插入段落"]');
  await until(() => evaluate('Boolean(' + ui('.form-popover textarea') + ')'),'the native paragraph form opens');
  await valueOf('.form-popover textarea',addition);
  await click('.form-popover button[type=submit]');
  await waitForForm();
  const d = localDocxDriver(context);
  const count = async n => until(async () => (await d.word()).blocks.filter(block => block.text === addition).length === n, 'adjacent paragraph count '+n);
  await count(1);
  await d.history('撤销');await count(0);
  await d.history('重做');await count(1);
  await saveDocument();
  await reopenSavedOffice(filename,paper);
  await shown(paper,addition);
  await readyImage(fallback,'Emergency gate seal fallback');
  await relocate(fallback);
  await shot('checklist-docx-70-reopened-vml-fallback');
  await readyImage(ole,'Archive capsule verification scan');
  await relocate(ole);
  await shot('checklist-docx-70-reopened-ole-preview');
  await verifyInk('checklist-docx-70-reopened-native-ink');

  const written = unzipSync(readFileSync(path));
  assert.deepEqual(Object.keys(written).sort(),Object.keys(before).sort());
  assert.deepEqual(Object.keys(written).filter(key => !Buffer.from(written[key]).equals(Buffer.from(before[key]))),['word/document.xml']);
  assert.equal(Buffer.from(written['word/embeddings/archive-report.bin']).subarray(0,8).toString('hex'),'d0cf11e0a1b11ae1');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{ recursive:true });
    copyFileSync(path,join(savedChecklistSamples,'docx-70-saved-desktop.docx'));
  }
  await toggleMax(false);
  passed('DOCX-P260','DOCX-P261','DOCX-P262');
}
