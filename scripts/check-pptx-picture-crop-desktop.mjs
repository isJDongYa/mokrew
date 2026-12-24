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
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const sample = 'pptx-23-picture-editing-and-shared-assets.pptx';
export const pptxPictureCropFixtures = [sample];

export async function checkPptxPictureCropDesktop(context) {
  const { activeDocument, evaluate, hit, host, openOffice, passed, project,
    reopenSavedOffice, resize, saveDocument, savedChecklistSamples, shot, toggleMax, ui, until, waitForForm } = context;
  const page = '.document-body .slide-surface[data-document-page="1"]:not([hidden])';
  const shape = id => page + ' [data-slide-text-object="slide:' + id + '"]';
  const bitmap = id => shape(id) + ' .slide-picture-frame > img';
  const ribbon = '.document-ribbon:not([hidden])';
  const pictures = async () => {
    const id = await activeDocument();
    return (await host.runtime.dispatch('document.preview', { id })).content.presentation.slides[0].elements;
  };
  const target = file => pictures().then(elements => elements.find(element => element.name === file));
  const cropOf = async (id, name, values) => {
    const item = await target(name);
    assert.equal(item.id, id);
    assert.deepEqual(item.crop, values);
  };
  const choose = caption => hit(caption, ribbon + ' [role=tab][aria-label=' + JSON.stringify(caption) + ']');
  const select = async (id, additive = false) => {
    const selectable = shape(id) + '[data-slide-shape]';
    await until(() => evaluate('Boolean(' + ui(selectable) + ')'), 'load the editable picture selector');
    if (additive) {
      await evaluate(ui(selectable) + '.dispatchEvent(new MouseEvent("click", { bubbles: true, metaKey: true }))');
    } else {
      await hit('select picture ' + id, selectable);
    }
    await until(() => evaluate('Boolean(' + ui(selectable + '.office-active-object') + ')'), 'select native picture ' + id);
  };
  const saveEvidence = filename => {
    const saved = readFileSync(join(project, sample));
    if (savedChecklistSamples) {
      mkdirSync(savedChecklistSamples, { recursive: true });
      writeFileSync(join(savedChecklistSamples, filename), saved);
    }
    return unzipSync(saved);
  };
  const begin = () => hit('enter picture edit mode', 'button.document-mode[aria-label="编辑"]');
  const applyCrop = async (caption, bounds) => {
    await hit(caption, ribbon + ' button[aria-label=' + JSON.stringify(caption) + ']:not(:disabled)');
    await until(() => evaluate('Boolean(' + ui('.form-popover form') + ')'), 'render the crop inputs');
    await evaluate('(() => { const form = ' + ui('.form-popover form') + '; for (const [name, value] of Object.entries('
      + JSON.stringify(bounds) + ')) { form.querySelector("[aria-label=" + JSON.stringify(name) + "]").value = value; } form.requestSubmit(); })()');
    await waitForForm();
  };
  const realCrop = async (id, expected, minimumWidth) => {
    await until(() => evaluate('(() => { const img = ' + ui(bitmap(id)) + '; return Boolean(img?.naturalWidth > 0'
      + ' && parseFloat(img.style.width) > ' + minimumWidth + ' && parseFloat(img.style.left) < ' + expected
      + ' && getComputedStyle(img.parentElement).overflow === "hidden"); })()'), 'render the native clipped picture ' + id);
  };

  await resize(1540, 960);
  await openOffice(sample, page);
  const a = await target('Gauge original');
  const b = await target('Gauge spare');
  const locked = await target('Gauge locked');
  const original = unzipSync(readFileSync(join(project, sample)));
  const savedImageMatches = entries => {
    assert.deepEqual(entries[a.resourceId], original[a.resourceId]);
    assert.deepEqual(entries[b.resourceId], original[b.resourceId]);
  };
  const single = { left: 22, top: 12.75, right: 10, bottom: 4 };
  await begin();
  await select(a.id);
  await choose('图片工具');
  await applyCrop('裁剪', { '左 (%)': single.left, '上 (%)': single.top, '右 (%)': single.right, '下 (%)': single.bottom });
  await realCrop(a.id, -32, 146);
  await saveDocument();
  const first = saveEvidence('pptx-23-single-native-crop-reopened.pptx');
  savedImageMatches(first);
  assert.match(Buffer.from(first['ppt/slides/slide1.xml']).toString(), /<a:srcRect\b[^>]*l="22000" t="12750" r="10000" b="4000"/u);
  await reopenSavedOffice(sample, page);
  await cropOf(a.id, a.name, single);
  await cropOf(b.id, b.name, b.crop);
  await realCrop(a.id, -32, 146);
  await shot('checklist-pptx-23-single-native-crop-reopened');
  passed('PPTX-E190');

  await begin();
  await select(a.id);
  await select(b.id, true);
  const batch = { left: 28, top: 6, right: 14, bottom: 5 };
  await choose('图片工具');
  await applyCrop('批量裁剪', { '左 (%)': batch.left, '上 (%)': batch.top, '右 (%)': batch.right, '下 (%)': batch.bottom });
  await realCrop(a.id, -46, 171);
  await realCrop(b.id, -46, 171);
  await saveDocument();
  const second = saveEvidence('pptx-23-batch-native-crop-reopened.pptx');
  savedImageMatches(second);
  assert.equal([...Buffer.from(second['ppt/slides/slide1.xml']).toString().matchAll(/<a:srcRect\b[^>]*l="28000"/gu)].length, 2);
  await reopenSavedOffice(sample, page);
  await cropOf(a.id, a.name, batch);
  await cropOf(b.id, b.name, batch);
  await cropOf(locked.id, locked.name, locked.crop);
  await realCrop(a.id, -46, 171);
  await realCrop(b.id, -46, 171);
  await shot('checklist-pptx-23-batch-native-crop-reopened');
  passed('PPTX-E191');
  await toggleMax(false);
}
