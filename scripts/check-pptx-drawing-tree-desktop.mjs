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
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const drawings = 'pptx-02-shapes-groups-and-layering.pptx';
const pictures = 'pptx-06-identity-and-authored-alt-text.pptx';
const frames = 'pptx-07-qualified-graphic-frame-payloads.pptx';
export const pptxDrawingTreeFixtures = [drawings, ...[pictures, frames].map(name => 'regressions/parser-source/' + name)];
const page = n => '.document-body .slide-surface[data-document-page="' + n + '"]:not([hidden])';
const shape = (n, id) => page(n) + ' [data-slide-text-object="slide:' + id + '"]';
const reader = '.document-reading-controls:not([hidden])';
const originalPage = 'ppt/slides/slide1.xml';
const label = 'Verified drawing tree';
const description = 'Photograph of the valve inspection station';

export async function checkPptxDrawingTreeDesktop({ activeDocument, evaluate, hit, host, openOffice, passed, project,
  reopenSavedOffice, resize, saveDocument, savedChecklistSamples, shot, toggleMax, ui, until, valueOf }) {
  const preview = async () => host.runtime.dispatch('document.preview', { id: await activeDocument() });
  const realPage = async n => {
    await valueOf('.slide-picker', String(n));
    await until(() => evaluate('Boolean(' + ui(page(n)) + ')'), 'resolve the selected drawing page');
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
  };
  async function fit() {
    await hit('show only the target slide', reader + ' .page-mode-controls button:nth-of-type(2)');
    await hit('fit the complete drawing page', reader + ' button[aria-label="适应整页"]');
    await realPage(1);
  }
  const select = (id, n = 1) => ui(shape(n, id));
  const replaceTitle = async (name, title) => {
    const checked = unzipSync(readFileSync(join(project, name)));
    await realPage(1);
    await hit('enter the native slide editor', 'button.document-mode[aria-label="编辑"]');
    const { document } = await preview();
    await host.runtime.dispatch('document.command', { id: document.id, revision: document.revision, command: {
      kind: 'presentation.replaceText', slideId: '256', search: title, replacement: label,
    } });
    await until(() => evaluate(`${select(2)}?.textContent.trim() === ${JSON.stringify(label)}`), 'draw the current AST title');
    await saveDocument();
    const current = unzipSync(readFileSync(join(project, name)));
    assert.deepEqual(Object.keys(checked).sort(), Object.keys(current).sort());
    assert.deepEqual(Object.keys(checked).filter(part => !Buffer.from(checked[part]).equals(current[part])), [originalPage]);
    await reopenSavedOffice(name, page(1));
    await fit();
    await until(() => evaluate(`${select(2)}?.textContent.trim() === ${JSON.stringify(label)}`), 'draw the saved title after reopening');
    if (savedChecklistSamples) copyFileSync(join(project, name), join(savedChecklistSamples, name.replace('.pptx', '-desktop-reopened.pptx')));
  };

  async function checkOrder() {
    const order = await evaluate(`Array.from(${ui(page(1))}.querySelectorAll(':scope > [data-slide-text-object]'), node=>node.dataset.slideTextObject)`);
    assert.deepEqual(order, ['9','2','3','4','5','6','7','8'].map(id => 'slide:'+id));
    const layering = await evaluate(`(() => {
      const lower = ${select(5)}, upper = ${select(6)};
      const a = lower.getBoundingClientRect(), b = upper.getBoundingClientRect();
      const x = (Math.max(a.left,b.left) + Math.min(a.right,b.right)) / 2;
      const y = (Math.max(a.top,b.top) + Math.min(a.bottom,b.bottom)) / 2;
      const elements = document.elementsFromPoint(x,y).map(node=>node.closest('[data-slide-text-object]')?.dataset.slideTextObject);
      return [elements.indexOf('slide:5'),elements.indexOf('slide:6')];
    })()`);
    assert.ok(layering[0] > layering[1] && layering[1] >= 0);
  }

  await resize(1536, 970);
  await openOffice(drawings, page(1));
  await fit();
  await checkOrder();
  await replaceTitle(drawings, 'Native shape order');
  await checkOrder();
  await shot('pptx-02-native-order-verified-reopened');
  await realPage(2);
  const { content: { presentation } } = await preview();
  const rotated = presentation.slides[1].elements.find(item => item.id === '6');
  assert.deepEqual(rotated.bounds, { x: 6_019_800, y: 2_781_300, width: 3_371_850, height: 990_600 });
  const position = await evaluate(`(() => {
    const node = ${select(6,2)}, p=${ui(page(2))};
    const type = getComputedStyle(node), canvas = p.getBoundingClientRect();
    const m = new DOMMatrix(type.transform);
    return { rotate:Math.atan2(m.b,m.a)*180/Math.PI, x:parseFloat(node.style.left), y:parseFloat(node.style.top),
      w:parseFloat(node.style.width), h:parseFloat(node.style.height), page:canvas.width };
  })()`);
  assert.ok(Math.abs(position.rotate - 22) < .001 && position.page > 100, JSON.stringify(position));
  assert.ok(Math.abs(position.x - rotated.bounds.x/presentation.slideSize.width*100) < .001);
  assert.ok(Math.abs(position.y - rotated.bounds.y/presentation.slideSize.height*100) < .001);
  assert.ok(Math.abs(position.w - rotated.bounds.width/presentation.slideSize.width*100) < .001);
  assert.ok(Math.abs(position.h - rotated.bounds.height/presentation.slideSize.height*100) < .001);
  await shot('pptx-02-native-rotation-verified-reopened');
  await realPage(3);
  assert.equal(await evaluate(`Boolean(${select(8,3)}?.matches('.office-slide-group') && ${select(8,3)}.contains(${select(5,3)}))`), true);
  await shot('pptx-02-native-groups-verified-reopened');
  passed('PPTX-P121','PPTX-P124','PPTX-P128','PPTX-P129','PPTX-P130');
  await toggleMax(false);

  await openOffice(pictures, page(1));
  await fit();
  const readPicture = async () => {
    await until(() => evaluate(`(() => {
      const img = ${ui(shape(1,5) + ' img')};
      return img?.alt === ${JSON.stringify(description)} && img.naturalWidth > 10 && img.getBoundingClientRect().width > 0;
    })()`), 'render and decode the authored image with its genuine alternative description');
    const deck = (await preview()).content.presentation;
    const native = deck.slides[0].elements.find(item => item.id === '6');
    assert.equal(native.name, 'Public inert help link');
    assert.notEqual(native.name, native.text);
    assert.equal(native.clickAction.target, 'https://example.com/');
    assert.equal(deck.slides[0].elements.find(item => item.id === '5').title, 'Inspection equipment');
  };
  await readPicture();
  await replaceTitle(pictures, 'Embedded artwork and links');
  await readPicture();
  await shot('pptx-06-authored-image-alt-verified-reopened');
  passed('PPTX-P119','PPTX-P125','PPTX-P126');
  await toggleMax(false);

  await openOffice(frames, page(1));
  await fit();
  const readFrames = async () => {
    const deck = (await preview()).content.presentation;
    assert.equal(deck.slides[0].elements.find(item => item.id === '88').type, 'graphic');
    await until(() => evaluate(`(() => {
      const table = ${ui(shape(1,5) + ' table')}, opaque = ${select(88)};
      return table?.rows.length >= 3 && opaque?.textContent.includes('Vendor drawing descriptor retained') && !opaque.querySelector('table,canvas');
    })()`), 'render the real table and the original vendor text as separate drawing objects');
    await realPage(2);
    await until(() => evaluate(`(() => {
      const chart = ${ui(shape(2,5) + ' canvas')};
      if (!chart || chart.width < 20 || chart.getBoundingClientRect().width < 20) return false;
      const pixels = chart.getContext('2d').getImageData(0, 0, chart.width, chart.height).data;
      return pixels.some((component, i) => i % 4 === 3 && component > 0);
    })()`), 'render the native chart canvas with painted pixels');
    await realPage(1);
  };
  await readFrames();
  await replaceTitle(frames, 'Editable station table');
  await readFrames();
  await shot('pptx-07-qualified-frame-table-and-vendor-reopened');
  await realPage(2);
  await shot('pptx-07-qualified-native-chart-reopened');
  passed('PPTX-P120');
  await toggleMax(false);
}
