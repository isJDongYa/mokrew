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
import { createCanvas, loadImage } from '@napi-rs/canvas';

const name = 'pptx-90-icon-paint-and-shared-vector-resources.pptx';
export const pptxSvgPaintFixtures = ['regressions/' + name];

export async function checkPptxSvgPaintDesktop(scenario) {
  const { activeDocument, call, evaluate, hit, host, mousePoint, openOffice, passed, project, reopenSavedOffice,
    resize, saveDocument, savedChecklistSamples, shot, toggleMax, ui, until } = scenario;
  const paper = page => '.document-body .slide-surface[data-document-page="' + page + '"]:not([hidden])';
  const node = (page, id) => paper(page) + ' [data-slide-text-object="slide:' + id + '"]';
  const image = (page, id) => node(page, id) + ' .slide-picture-frame > img';
  const button = caption => 'button[aria-label=' + JSON.stringify(caption) + ']:not(:disabled)';
  await resize(1780, 1000);
  await openOffice(name, paper(1));
  const deck = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument(), view: 'workbench' })).content.presentation;
  const picture = async (page, name) => (await deck()).slides[page - 1].elements.find(item => item.name === name);
  const working = await picture(1, 'Working gate icon');
  const same = await picture(1, 'Same slide peer');
  const theme = await picture(1, 'Theme outline peer');
  const peer = await picture(2, 'Cross slide peer');
  const initial = readFileSync(join(project, name));
  const originalArchive = unzipSync(initial);
  const readPixel = (selector, x, y) => evaluate(`(() => {
    const source = ${ui(selector)};
    if (!source?.complete || !source.naturalWidth) return [];
    const canvas = document.createElement('canvas');
    canvas.width = 288;
    canvas.height = 176;
    const context = canvas.getContext('2d', { willReadFrequently: true });
    context.drawImage(source, 0, 0, canvas.width, canvas.height);
    return Array.from(context.getImageData(${x}, ${y}, 1, 1).data);
  })()`);
  const expectedPixel = async (shape, xy, rgba, label) => until(async () => {
    const result = await readPixel(image(1, shape.id), ...xy);
    return result.length === 4 && rgba.every((channel, index) => Math.abs(result[index] - channel) <= 2);
  }, label);

  const fillBefore = [233, 221, 200, 255];
  const fillAfter = [224, 92, 79, 255];
  const strokeBefore = [55, 103, 124, 255];
  const strokeAfter = [100, 62, 137, 255];
  const body = [65, 94], route = [58, 127];
  await expectedPixel(working, body, fillBefore, 'authored CSS provides the input shape fill');
  await expectedPixel(working, route, strokeBefore, 'currentColor supplies the authored dashed stroke');
  await hit('open SVG paint editing', 'button.document-mode[aria-label="编辑"]');
  const tab = '[role=tab][aria-label="图片工具"]';
  const selectGraphic = async () => {
    const selector = node(1, working.id) + '[data-slide-shape]';
    await until(() => evaluate(`Boolean(${ui(selector)})`), 'the SVG picture enters edit mode before selection');
    const point = await until(() => mousePoint(selector), 'native graphic can be hit after its page mounts');
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...point, button: 'left', buttons: 1, clickCount: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...point, button: 'left', clickCount: 1 });
    await hit('open the picture format ribbon', tab);
  };
  const change = async (title, values) => {
    await hit(title, button(title));
    await until(() => evaluate('Boolean(' + ui('.form-popover form') + ')'), 'open the SVG paint form');
    await evaluate(`(() => {
      const form = document.querySelector('.form-popover form');
      for (const [name, value] of Object.entries(${JSON.stringify(values)})) form.querySelector('[aria-label="' + name + '"]').value = value;
      form.requestSubmit();
    })()`);
  };
  await selectGraphic();
  await change('图标填充', { '填充颜色': '#e05c4f' });
  await expectedPixel(working, body, fillAfter, 'native SVG fill takes precedence over authored class color');
  await expectedPixel(working, [101, 67], fillAfter, 'the graphic fill recolors a painted gradient without losing its definition');
  await expectedPixel(working, [228, 55], fillAfter, 'inherited currentColor uses the edited fill');
  await expectedPixel(working, route, strokeBefore, 'filling the graphic leaves its stroke unchanged');
  await expectedPixel(same, body, fillBefore, 'same-slide picture with shared source retains its original fill');
  const filled = await picture(1, working.name);
  assert.notDeepEqual(filled.pictureSources, working.pictureSources);
  assert.deepEqual(filled.crop, working.crop);
  assert.deepEqual(filled.bounds, working.bounds);
  assert.deepEqual(filled.clickAction, working.clickAction);
  await hit('undo SVG fill', button('撤销'));
  await expectedPixel(working, body, fillBefore, 'undo restores the authored graphic');
  await hit('redo SVG fill', button('重做'));
  await expectedPixel(working, body, fillAfter, 'redo restores the same saved SVG appearance');
  await saveDocument();
  const filledFile = readFileSync(join(project, name));
  await reopenSavedOffice(name, paper(1));
  assert.deepEqual((await picture(1, working.name)).pictureSources, filled.pictureSources);
  await expectedPixel(working, body, fillAfter, 'cold reopen renders the saved graphic fill');
  await expectedPixel(working, route, strokeBefore, 'cold fill save retains the original stroke');
  await expectedPixel(same, body, fillBefore, 'cold fill save retains the shared peer fill');
  await evaluate(`${ui(paper(1))}.scrollIntoView({ block: 'start' })`);
  await shot('checklist-pptx-90-graphic-fill-reopened');
  passed('PPTX-E203');

  await hit('open SVG paint editing after cold reopen', 'button.document-mode[aria-label="编辑"]');
  await selectGraphic();
  await change('图标描边', { '描边颜色': '#643e89', '描边宽度（SVG 单位）': '8' });
  await expectedPixel(working, route, strokeAfter, 'SVG outline recolors the existing open dashed path');
  await expectedPixel(working, [101, 67], fillAfter, 'stroke width mutation keeps the previously edited fill');
  await expectedPixel(same, route, strokeBefore, 'other pictures retain their original outline');
  const stroked = await picture(1, working.name);
  for (const [page, previous] of [[1, same], [1, theme], [2, peer]]) {
    assert.deepEqual(await picture(page, previous.name), previous, previous.name);
  }
  assert.deepEqual(stroked.crop, working.crop);
  assert.deepEqual(stroked.bounds, working.bounds);
  assert.deepEqual(stroked.clickAction, working.clickAction);
  await saveDocument();
  const final = readFileSync(join(project, name));
  const packed = unzipSync(final);
  const originalVector = working.pictureSources.vector.resourceId;
  const originalFallback = working.pictureSources.fallbackResourceId;
  for (const part of [originalVector, originalFallback, 'ppt/slides/slide2.xml', 'ppt/slides/slide3.xml',
    'ppt/slides/_rels/slide2.xml.rels', 'ppt/slides/_rels/slide3.xml.rels']) {
    assert.deepEqual(packed[part], originalArchive[part], part);
  }
  const afterVector = Buffer.from(packed[stroked.pictureSources.vector.resourceId]).toString();
  assert.match(afterVector, /id="upper-bolt"[^>]*fill:#e05c4f !important/u);
  assert.match(afterVector, /id="route"[^>]*stroke:#643e89 !important;stroke-width:8 !important/u);
  assert.doesNotMatch(afterVector, /id="(?:clip-geometry|latch-mask-hole)"[^>]* !important/u);
  assert.match(afterVector, /id="meter"[^>]*fill="url\(#display\) #438f80"/u);
  assert.match(afterVector, /stroke-dasharray="11 6"/u);
  const png = await loadImage(Buffer.from(packed[stroked.pictureSources.fallbackResourceId]));
  const canvas = createCanvas(288, 176);
  const context = canvas.getContext('2d');
  context.drawImage(png, 0, 0, 288, 176);
  const rgba = ([x, y]) => [...context.getImageData(x, y, 1, 1).data];
  assert.deepEqual(rgba([101, 67]), fillAfter, 'the synchronized compatibility raster has the selected fill');
  assert.deepEqual(rgba(route), strokeAfter, 'the compatibility raster has the selected stroke');
  await reopenSavedOffice(name, paper(1));
  const reopenedGraphic = await picture(1, working.name);
  assert.deepEqual(reopenedGraphic.pictureSources, stroked.pictureSources);
  assert.deepEqual(reopenedGraphic.bounds, working.bounds);
  await expectedPixel(working, body, fillAfter, 'cold stroke save keeps the earlier fill');
  await expectedPixel(working, route, strokeAfter, 'cold reopen renders the saved stroke');
  await expectedPixel(same, route, strokeBefore, 'cold stroke save preserves the shared peer outline');
  const witnesses = savedChecklistSamples || process.env.MOKREW_TEST_SCREENSHOTS;
  if (witnesses) {
    mkdirSync(witnesses, { recursive: true });
    writeFileSync(join(witnesses, 'checklist-pptx-90-desktop-fill.pptx'), filledFile);
    writeFileSync(join(witnesses, 'checklist-pptx-90-desktop-styled.pptx'), final);
  }
  await evaluate(`${ui(paper(1))}.scrollIntoView({ block: 'start' })`);
  await shot('checklist-pptx-90-graphic-paint');
  passed('PPTX-E204');
  await toggleMax(false);
  await resize(1280, 900);
}
