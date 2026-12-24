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
import { createCanvas, loadImage } from '@napi-rs/canvas';
import { unzipSync } from 'fflate';

const sample = 'pptx-20-object-painters-and-drawing.pptx';
export const pptxFormatBrushFixtures = [sample];
const surface = '.document-body .slide-surface:not([hidden])';
const paper = page => surface + '[data-document-page=' + JSON.stringify(String(page)) + ']';
const drawing = (page, id) => paper(page) + ' [data-slide-text-object=' + JSON.stringify('slide:' + id) + ']';
const control = label => 'button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)';
const ribbon = '.document-ribbon:not([hidden]) ';

export async function checkPptxFormatBrushDesktop(context) {
  const { activeDocument, call, evaluate, host, mouseClick, openOffice, passed, project, reopenSavedOffice, resize,
    saveDocument, savedChecklistSamples, shot, toggleMax, ui, until } = context;
  const read = () => readFileSync(join(project, sample));
  const deck = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument(), view: 'workbench' })).content.presentation;
  const item = (page, name) => page.elements.find(shape => shape.name === name);
  const style = shape => ({ fill: shape.fill, line: shape.line, effects: shape.effects });
  const reachable = selector => evaluate(`(() => {
    const node = ${ui(selector)};
    if (!node?.getClientRects().length) return false;
    const box = node.getBoundingClientRect();
    return Boolean(node.contains(document.elementFromPoint(box.x + box.width / 2, box.y + box.height / 2)));
  })()`);
  const pointer = async (selector, label) => {
    await until(() => reachable(selector), label);
    await mouseClick(selector);
  };
  const edit = () => pointer(control('编辑') + '.document-mode', 'enter native PPTX edit mode');
  const nav = async page => {
    const selector = '.office-nav .office-nav-item[data-slide-number=' + JSON.stringify(String(page)) + ']';
    await pointer(selector, 'activate slide ' + page);
    await until(() => evaluate('Boolean(' + ui(selector + '[aria-current=page]') + ')'), 'make the actual slide current');
  };
  const measure = async selector => {
    await until(() => reachable(selector), 'make the receiver visible for pixel measurement');
    // Wait for fonts and the compositor to settle after slide navigation.
    const location = await evaluate(`(async () => {
      await document.fonts.ready;
      for (let i = 0; i < 3; i++) await new Promise(resolve => requestAnimationFrame(resolve));
      const box = ${ui(selector)}.getBoundingClientRect();
      return { x: box.x, y: box.y, width: box.width, height: box.height, viewportWidth: innerWidth, viewportHeight: innerHeight };
    })()`);
    const { data } = await call('Page.captureScreenshot', { format: 'png', fromSurface: true, captureBeyondViewport: false });
    const image = await loadImage(Buffer.from(data, 'base64'));
    const canvas = createCanvas(image.width, image.height);
    const pixels = canvas.getContext('2d');
    pixels.drawImage(image, 0, 0);
    const samplePixel = (u, v) => {
      const x = Math.round((location.x + location.width * u) * image.width / location.viewportWidth);
      const y = Math.round((location.y + location.height * v) * image.height / location.viewportHeight);
      const data = pixels.getImageData(x - 1, y - 1, 3, 3).data;
      return [0, 1, 2].map(channel => Math.round(Array.from({ length: 9 }, (_, pixel) => data[pixel * 4 + channel])
        .reduce((total, value) => total + value, 0) / 9));
    };
    return { under: [[.858, .867], [.873, .857], [.849, .878]].map(([u, v]) => samplePixel(u, v)),
      outside: samplePixel(.97, .94), fill: samplePixel(.5, .18) };
  };
  const clickBrush = async () => {
    await pointer(ribbon + '[role=tab][aria-label="开始"]', 'show native clipboard commands');
    const controlPath = ribbon + control('格式刷');
    if (await reachable(controlPath)) return pointer(controlPath, 'arm the format brush with a real click');
    await pointer('button.office-group-trigger[aria-label="剪贴板"]', 'open the compact clipboard commands');
    return pointer('.office-group-popup ' + control('格式刷'), 'arm the compact format brush');
  };

  await resize(1560, 950);
  const original = read();
  await openOffice(sample, paper(1));
  await edit();
  const [first, second] = (await deck()).slides;
  const from = item(first, 'Release design'), to = item(second, 'Receiving target');
  assert.equal(from.effects[0].type, 'outerShdw');
  assert.equal(to.effects.length, 0);
  const receiver = drawing(2, to.id);
  await nav(2);
  const paintedBefore = await measure(receiver);
  await shot('checklist-pptx-format-brush-before');
  await nav(1);
  await pointer(drawing(1, from.id), 'select the source shape in the actual canvas');
  await until(() => evaluate(`${ui(drawing(1, from.id))}?.classList.contains('office-active-object')`), 'activate the source drawing');
  const checkBrush = async active => until(() => evaluate('Boolean(' + ui('.document-body[data-slide-brush="format"]') + ')===' + active), 'format painter active=' + active);
  const undo = async (id,expected,redo=false) => {
    await pointer('.office-quick-actions ' + control(redo?'重做':'撤销'),'replay painter step');
    await until(async()=>JSON.stringify(style((await deck()).slides[1].elements.find(s=>s.id===id)))===JSON.stringify(expected),'replay exact target style');
  };
  const secondary=item(second,'Independent signal');
  await pointer(ribbon+' [role=tab][aria-label="开始"]','open format painter');
  await pointer(ribbon+control('连续格式刷'),'activate repeated painting');
  await checkBrush(true);
  await nav(2);
  for(const destination of [to,secondary]){
    await pointer(drawing(2,destination.id),'apply the original style to '+destination.name);
    await until(async()=>JSON.stringify(style(item((await deck()).slides[1],destination.name)))===JSON.stringify(style(from)),'repeat original style');
    await checkBrush(true);
    assert.deepEqual(item((await deck()).slides[1],destination.name).textBody,destination.textBody);
  }
  for(const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  await checkBrush(false);
  await undo(secondary.id,style(secondary));
  await undo(to.id,style(to));
  await undo(to.id,style(from),true);
  await undo(secondary.id,style(from),true);
  await undo(secondary.id,style(secondary));
  await undo(to.id,style(to));
  passed('U-B01 repeated style across two shapes and Escape');
  await nav(1);
  await pointer(drawing(1,from.id),'pick source for a single paint');
  await clickBrush();
  await until(() => evaluate('Boolean(' + ui('.document-body[data-slide-brush="format"]') + ')'), 'observe the armed format brush');
  await nav(2);
  await pointer(receiver, 'apply the object effects to the receiving ellipse');
  const after = await until(async () => {
    const current = item((await deck()).slides[1], to.name);
    return current.effects.length === from.effects.length && await evaluate('!' + ui('.document-body[data-slide-brush]')) ? current : undefined;
  }, 'commit and repaint the native format brush result');
  assert.deepEqual(style(after), style(from));
  for (const key of ['id', 'bounds', 'geometry', 'textBody']) assert.deepEqual(after[key], to[key]);
  assert.deepEqual(read(), original);
  const paintedLive = await measure(receiver);
  const shade = (before, after) => before.flatMap((rgb, index) => rgb.map((channel, color) => channel - after[index][color]));
  assert.ok(Math.max(...shade(paintedBefore.under, paintedLive.under)) >= 12,
    'the composited pixels outside the ellipse become darker with the copied shadow');
  assert.ok(paintedLive.outside.every((value, index) => Math.abs(value - paintedBefore.outside[index]) <= 2),
    'the distant paper remains within raster sampling tolerance');
  // The center band intersects glyphs on machines with different fallback fonts.
  const checkFill = (painted, shape) => {
    const rgb = Buffer.from(shape.fill.color.slice(1), 'hex');
    assert.ok(painted.fill.every((value, i) => Math.abs(value - rgb[i]) <= 3),
      'ellipse fill ' + painted.fill.join(',') + ' must match ' + shape.fill.color);
  };
  assert.notDeepEqual(paintedLive.fill, paintedBefore.fill);
  checkFill(paintedBefore, to);
  checkFill(paintedLive, from);
  await shot('checklist-pptx-format-brush-live');
  await saveDocument();
  const compiled = read();
  const earlier = unzipSync(original), later = unzipSync(compiled);
  assert.deepEqual(Object.keys(earlier).sort(), Object.keys(later).sort());
  assert.deepEqual(Object.keys(earlier).filter(part => !Buffer.from(earlier[part]).equals(later[part])), [second.partPath]);
  await reopenSavedOffice(sample, surface);
  await edit();
  await nav(2);
  const cold = item((await deck()).slides[1], to.name);
  assert.deepEqual(style(cold), style(after));
  for (const key of ['id', 'bounds', 'geometry', 'textBody']) assert.deepEqual(cold[key], to[key]);
  const paintedCold = await measure(receiver);
  checkFill(paintedCold, from);
  assert.ok(Math.max(...shade(paintedBefore.under, paintedCold.under)) >= 12,
    'reopened pixels outside the restored ellipse include its native shadow');
  assert.ok(shade(paintedLive.under, paintedCold.under).every(value => Math.abs(value) <= 6),
    'live and reopened shadow colors agree within raster sampling tolerance ' + JSON.stringify([paintedLive, paintedCold]));
  await shot('checklist-pptx-format-brush-cold');
  await toggleMax(false);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    writeFileSync(join(savedChecklistSamples, 'pptx-20-format-brush-desktop-cold.pptx'), compiled);
    writeFileSync(join(savedChecklistSamples, 'format-brush-proof.json'), JSON.stringify({
      before: paintedBefore, live: paintedLive, cold: paintedCold,
      targetId: to.id, unchanged: ['bounds', 'geometry', 'textBody'], effect: cold.effects[0],
      changedPart: second.partPath,
    }, null, 2) + '\n');
  }
  passed('PPTX-E121');
}
