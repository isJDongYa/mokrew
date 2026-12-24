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
import { createCanvas, loadImage } from '@napi-rs/canvas';

const name = 'pptx-77-native-character-effects-and-3d.pptx';
export const pptxTextEffectsFixtures = [name];

export async function checkPptxTextEffectsDesktop(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, hit, ui, resize, shot,
    waitForForm, project, savedChecklistSamples, passed, activeDocument, host, call } = context;
  const page = number => '.document-body .slide-surface[data-document-page="' + number + '"]:not([hidden])';
  const shape = number => page(number) + ' [data-slide-text-object="slide:77' + number + '"]';
  const node = number => page(number) + ' [data-slide-shape="77' + number + '"]';
  const effects = (number, type) => shape(number) + ' [data-slide-text-effects~=' + JSON.stringify(type) + ']';
  const figure = number => shape(number) + ' [data-slide-text-rotation]';
  const button = label => '.document-ribbon:not([hidden]) button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)';
  const tab = label => hit(label, '[role=tab][aria-label=' + JSON.stringify(label) + ']');
  const model = async number => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation.slides[number - 1].elements[0];
  const select = async number => {
    await hit('select slide ' + number, '.office-nav [data-slide-number="' + number + '"]');
    await hit('select editable typography on slide ' + number, node(number));
    await tab('绘图工具');
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
  };
  const fitReader = async () => {
    const singlePage = '.document-reading-controls button[aria-label="单页查看"]';
    if (await evaluate('Boolean(' + ui(singlePage) + ')')) await hit('show one slide for paint verification', singlePage);
    await hit('fit full slide', '.document-reading-controls button[aria-label="适应整页"]');
  };
  const go = async number => {
    const picker = ui('.document-reading-controls .slide-picker');
    await until(() => evaluate('Boolean(' + picker + ')'), 'the page navigator is present');
    await evaluate(`${picker}.value = ${JSON.stringify(String(number))}; ${picker}.dispatchEvent(new Event('change', { bubbles: true }))`);
  };
  const form = async (label, values) => {
    await hit(label, button(label));
    await until(() => evaluate('Boolean(document.querySelector(".form-popover form"))'), label + ' popover');
    await evaluate(`(() => {
      const form = document.querySelector('.form-popover form');
      for (const [field, value] of ${JSON.stringify(Object.entries(values))}) form.querySelector('[aria-label="' + field + '"]').value = value;
      form.requestSubmit();
    })()`);
    await waitForForm();
  };
  const bounds = (selector, side = 'all') => evaluate(`(() => {
    const node = ${ui(selector)};
    if (!node) return;
    const b = node.getBoundingClientRect();
    const sides = ${JSON.stringify(side)} === 'below' ? [b.left, b.bottom + 3, b.right, b.bottom + b.height * 1.2] : [b.left - 30, b.top - 20, b.right + 55, b.bottom + 35];
    return [Math.max(0, sides[0]), Math.max(0, sides[1]), Math.min(innerWidth, sides[2]), Math.min(innerHeight, sides[3])];
  })()`);
  const raster = (selector, matches, label, side, minimum = 30) => until(async () => {
    const area = await bounds(selector, side);
    if (!area || area[2] <= area[0] || area[3] <= area[1]) return false;
    const screenshot = await call('Page.captureScreenshot', { format: 'png' });
    const img = await loadImage(Buffer.from(screenshot.data, 'base64'));
    const canvas = createCanvas(img.width, img.height);
    const pixels = canvas.getContext('2d');
    pixels.drawImage(img, 0, 0);
    const values = pixels.getImageData(Math.ceil(area[0]), Math.ceil(area[1]), Math.floor(area[2] - area[0]), Math.floor(area[3] - area[1])).data;
    let count = 0;
    for (let at = 0; at < values.length; at += 12) if (matches(values[at], values[at + 1], values[at + 2])) count++;
    return count > minimum;
  }, label);
  const shadow = () => raster(effects(1, 'outerShdw'), (r,g,b) => r > 120 && r > g + 55 && b > g + 32,
    'the authored purple shadow paints displaced pixels around real lettering');
  const glow = () => raster(effects(2, 'glow'), (r,g,b) => r > 190 && r > g + 20 && g > b + 17,
    'the authored amber glow paints outside the blueprint glyphs');
  const reflection = () => raster(effects(3, 'reflection'), (r,g,b) => r > 45 && b > r + 17 && g > r + 12,
    'a translucent blue mirror of the actual text appears below the baseline', 'below');
  const extrusion = () => raster(figure(4), (r,g,b) => r > 140 && r > g + 48 && g > b + 25,
    'the authored copper-toned glyph extrusion is visible beside the front');
  const rotation = () => until(async () => {
    const element = await model(5);
    return element.textBody.properties.textRotation3d?.z === 11 && await evaluate(`(() => {
      const node = ${ui(figure(5))};
      if (!node || node.dataset.slideTextRotation !== '-24,38,11') return false;
      const value = new DOMMatrix(getComputedStyle(node).transform);
      return Math.abs(value.m13) > .5 && Math.abs(value.m23) > .1 && getComputedStyle(node.parentElement).perspective !== 'none';
    })()`);
  }, 'the native camera projects the live text in all three dimensions');

  await resize(1760, 1080);
  await openOffice(name, page(1));
  await fitReader();
  await hit('enable native text effects', 'button.document-mode[aria-label="编辑"]');
  await select(1);
  await form('文字阴影', { '效果颜色': '#932f78', '模糊（pt）': '0.5', '不透明度（%）': '100', '距离（pt）': '19', '方向（度）': '8' });
  await shadow();
  await shot('checklist-pptx-77-native-shadow');
  await select(2);
  await form('文字辉光', { '效果颜色': '#de7b19', '模糊（pt）': '13', '不透明度（%）': '95' });
  await glow();
  await shot('checklist-pptx-77-native-glow');
  await select(3);
  await form('文字反射', { '模糊（pt）': '1', '不透明度（%）': '84', '距离（pt）': '5', '反射长度（%）': '85' });
  await reflection();
  await shot('checklist-pptx-77-native-reflection');
  await select(4);
  await form('文字三维格式', { '深度（pt）': '33', '深度颜色': '#b15b2c', '轮廓（pt）': '1.2', '轮廓颜色': '#17283d',
    '材质': 'plastic', '棱角': 'angle', '棱角宽度（pt）': '3', '棱角高度（pt）': '4' });
  await until(async () => (await model(4)).textBody.properties.textFormat3d?.depth === 33
    && await evaluate(`Number(${ui(figure(4))}?.querySelectorAll('[data-slide-extrusion-layer]').length) > 10`),
  'the real 3D glyph layer stack uses the edited 33pt native depth');
  await extrusion();
  await shot('checklist-pptx-77-native-extrusion');
  await select(5);
  const flat = await bounds(shape(5) + ' .slide-text-paragraph span');
  await form('文字三维旋转', { '投影': 'perspectiveFront', 'X 轴（度）': '-24', 'Y 轴（度）': '38', 'Z 轴（度）': '11', '透视视角（度）': '55' });
  await rotation();
  const tilted = await bounds(shape(5) + ' .slide-text-paragraph span');
  assert.ok(Math.abs(tilted[2] - tilted[0] - (flat[2] - flat[0])) > 12);
  await shot('checklist-pptx-77-native-camera-projection');
  await saveDocument();
  const stored = join(project, name);
  const packageBytes = unzipSync(readFileSync(stored));
  for (const [number, pattern] of [[1, /<a:outerShdw[^>]*dist="241300"/u], [2, /<a:glow[^>]*rad="165100"/u],
    [3, /<a:reflection[^>]*sy="-100000"/u], [4, /<a:sp3d[^>]*extrusionH="419100"/u],
    [5, /<a:rot[^>]*lat="20160000"[^>]*lon="2280000"[^>]*rev="660000"/u]]) {
    assert.match(Buffer.from(packageBytes['ppt/slides/slide' + number + '.xml']).toString(), pattern);
  }
  await reopenSavedOffice(name, '.slide-surface');
  await fitReader();
  await go(1); await shadow();
  await go(2); await glow();
  await go(3); await reflection();
  await go(4); await extrusion();
  await go(5); await rotation();
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(stored, join(savedChecklistSamples, 'pptx-77-native-character-effects-desktop-reopened.pptx'));
  }
  passed('PPTX-E151','PPTX-E152','PPTX-E153','PPTX-E154','PPTX-E155');
}
