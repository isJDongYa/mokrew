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
import { copyFileSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { pptxGuideDesktopDriver } from './check-pptx-slide-guides-desktop.mjs';
import { openSlidePathPointTool } from './check-pptx-path-points-desktop.mjs';

const fixture = 'pptx-20-object-painters-and-drawing.pptx';
export const pptxFreeformFixtures = [fixture];

export async function checkPptxFreeformDesktop(context) {
  const { call, evaluate, hit, mouseClick, mousePoint, passed, project, reopenSavedOffice, resize, saveDocument, savedChecklistSamples,
    shot, ui, until } = context;
  const { deck, edit, open, history, mouse, status, tab, tool, wait, nextFrame, box, painted } = pptxGuideDesktopDriver(context);
  const paper = '.office-center .document-body .slide-surface[data-document-page="2"]:not([hidden])';
  const overlay = paper + ' .office-slide-freeform-preview';
  const native = async () => (await deck()).slides[1];
  const chooseTool = async id => {
    await tab('插入');
    await tool('形状');
    const selector = '.office-slide-shape-picker button[data-slide-shape-preset="' + id + '"]:not(:disabled)';
    await wait(selector, 'offer a real freeform tool in the shape gallery');
    await nextFrame();
    await mouseClick(selector);
    await wait('.document-body[data-slide-draw-tool="' + id + '"]', 'activate the draft tool on the current slide');
  };
  const key = async (key, code) => {
    for (const type of ['rawKeyDown', 'keyUp']) await call('Input.dispatchKeyEvent', { type, key, code: key, windowsVirtualKeyCode: code });
  };
  const position = async (x, y) => {
    const rect = await box(paper);
    return { x: rect.x + rect.width * x, y: rect.y + rect.height * y };
  };
  const click = async (pos, count = 1, modifiers = 0) => {
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...pos, button: 'left', buttons: 1, clickCount: count, modifiers });
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...pos, button: 'left', buttons: 0, clickCount: count, modifiers });
  };
  const pointCount = async count => wait(overlay + '[data-freeform-points="' + count + '"]', 'preview ' + count + ' real draft vertices');
  const clear = () => until(() => evaluate(`!${ui(overlay)} && !${ui('.document-body[data-slide-draw-tool]')}`),
    'remove the draft and leave the drawing tool');
  const source = readFileSync(join(project, fixture));

  await resize(1650, 980);
  await open(fixture);
  const navigate = async () => {
    await hit('open the second actual slide', '.office-nav [data-slide-number="2"]');
    await wait(paper, 'paint the paper for freeform placement');
    await hit('fit the current slide before drawing', '.slide-status-tools button[aria-label="适应整页"]');
    await nextFrame();
  };
  await navigate();
  const first = await position(.24,.28), second = await position(.51,.37), third = await position(.43,.61);
  const layout = (await native()).layout.partPath;
  const original = await status();
  const ids = new Set((await native()).elements.map(shape => shape.id));
  const added = name => (native()).then(slide => slide.elements.find(shape => !ids.has(shape.id) && shape.name === name));
  await chooseTool('freeform');
  await click(first);
  await pointCount(1);
  await click(first, 2);
  assert.equal((await status()).cursor, original.cursor);
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...second, modifiers: 8 });
  const stretched = await evaluate(`${ui(overlay + ' path')}.getAttribute('d')`);
  assert.match(stretched,/M.+ L/u);
  await click(second, 1, 8);
  await pointCount(2);
  await click(third);
  await pointCount(3);
  assert.equal((await status()).revision, original.revision);
  await key('Escape',27);
  await pointCount(2);
  await key('Escape',27);
  await pointCount(1);
  await key('Escape',27);
  await clear();
  assert.equal((await native()).elements.length, ids.size);

  await chooseTool('freeform');
  await click(first);
  await click(second, 1, 8);
  await click(third);
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...first });
  await wait(overlay + '[data-freeform-closed]', 'show the closing rubber-band preview before writing it');
  await shot('pptx-066-freeform-closing-preview');
  await click(first);
  const polygon = await until(() => added('自由路径'), 'write the closed native custom path');
  await clear();
  await painted(paper);
  assert.equal((await status()).cursor, original.cursor + 1);
  const edges = polygon.geometry.source.paths[0].commands;
  assert.deepEqual(edges.map(part => part.kind), ['moveTo','lnTo','lnTo','close']);
  const [p0,p1] = edges.map(part => part.points[0]);
  const angle = Math.atan2(Number(p1.y)-Number(p0.y), Number(p1.x)-Number(p0.x)) * 180 / Math.PI;
  assert.ok(Math.abs(angle - 15) < .06, JSON.stringify({ angle, edges }));

  await chooseTool('curve');
  const a = await position(.26,.71), b = await position(.47,.62), c = await position(.63,.74), d = await position(.8,.56);
  await click(a);
  await click(b);
  await click(c);
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...d });
  assert.match(await evaluate(`${ui(overlay + ' path')}.getAttribute('d')`), /C/u);
  await shot('pptx-066-curve-rubber-band-preview');
  await click(d);
  await click(d, 2);
  const curve = await until(() => added('曲线'), 'write the real open Bézier curve on double-click');
  await clear();
  await painted(paper);
  assert.equal((await status()).cursor, original.cursor + 2);
  const nativeCurve = curve.geometry.source.paths[0].commands;
  assert.deepEqual(nativeCurve.map(part => part.kind), ['moveTo','cubicBezTo','cubicBezTo','cubicBezTo']);
  assert.equal(curve.fill.kind, 'none');
  for (const shape of [curve,polygon]) {
    await history('撤销');
    await until(async () => !(await native()).elements.some(item => item.id === shape.id), 'undo this native path once');
    await painted(paper);
  }
  for (const shape of [polygon,curve]) {
    await history('重做');
    await until(async () => (await native()).elements.some(item => item.id === shape.id), 'redo this same native path once');
    await painted(paper);
  }
  await chooseTool('freeform');
  const corners = await Promise.all([[.55,.25], [.82,.25], [.78,.52], [.60,.49]].map(([x,y]) => position(x,y)));
  for (const vertex of [...corners, corners[0]]) await click(vertex);
  const crossShape = await until(async () => (await native()).elements.find(item => !ids.has(item.id)
    && item.id !== polygon.id && item.name === '自由路径'), 'place a closed freeform for the self-intersection check');
  await clear();
  await painted(paper);
  await tab('绘图工具');
  await openSlidePathPointTool(context);
  const target = paper + ' [data-slide-shape="' + crossShape.id + '"]';
  const control = target + ' [data-path-point="0:1:0"]';
  const drawingPath = target + ' > .office-slide-geometry > path';
  await wait(control, 'reach the independent second vertex of the test contour');
  const start = await mousePoint(control);
  const drop = await position(.71,.58);
  const cursor = await status();
  const originalOutline = await evaluate(`${ui(drawingPath)}.getAttribute('d')`);
  await mouse('mousePressed',start);
  await mouse('mouseMoved',drop);
  await until(() => evaluate(`${ui(drawingPath)}.getAttribute('d') !== ${JSON.stringify(originalOutline)}`), 'preview the crossed edges');
  const crossing = await evaluate(`${ui(drawingPath)}.getAttribute('d')`);
  assert.equal((await status()).revision, cursor.revision);
  await shot('pptx-068-freeform-allows-crossing-before-commit');
  await mouse('mouseReleased',drop);
  const findContour = async () => (await native()).elements.find(item => item.id === crossShape.id).geometry.source.paths[0].commands;
  const crossed = await until(async () => (await status()).cursor === cursor.cursor + 1 && await findContour(), 'commit the allowed crossing once');
  const [pA,pB,pC,pD] = crossed.slice(0,4).map(part => part.points[0]);
  const turn = (a,b,c) => (Number(b.x)-Number(a.x))*(Number(c.y)-Number(a.y))-(Number(b.y)-Number(a.y))*(Number(c.x)-Number(a.x));
  assert.ok(turn(pA,pB,pC)*turn(pA,pB,pD) < 0 && turn(pC,pD,pA)*turn(pC,pD,pB) < 0, 'the retained native edges intersect');
  assert.equal(await evaluate(`${ui(drawingPath)}.getAttribute('d')`), crossing);
  await history('撤销');
  await until(async () => JSON.stringify(await findContour()) === JSON.stringify(crossShape.geometry.source.paths[0].commands), 'undo the native crossing');
  await painted(paper);
  await history('重做');
  await until(async () => JSON.stringify(await findContour()) === JSON.stringify(crossed), 'redo the native crossing');
  await painted(paper);
  await saveDocument();
  const file = join(project, fixture);
  const [oldZip, saved] = [source,readFileSync(file)].map(bytes=>unzipSync(bytes));
  assert.deepEqual(Object.keys(saved).sort(), Object.keys(oldZip).sort());
  assert.deepEqual(Object.keys(oldZip).filter(part=>!Buffer.from(saved[part]).equals(Buffer.from(oldZip[part]))), ['ppt/slides/slide2.xml']);
  await reopenSavedOffice(fixture, '.document-body .slide-surface');
  assert.equal((await native()).layout.partPath, layout);
  assert.deepEqual((await added('自由路径')).geometry.source.paths[0].commands,edges);
  assert.deepEqual((await added('曲线')).geometry.source.paths[0].commands,nativeCurve);
  assert.deepEqual(await findContour(), crossed);
  await edit();
  await navigate();
  await tab('放映');
  await tool('从当前页放映');
  const stage = '.office-slideshow[open]';
  const stageCurve = stage + ' [data-presentation-shape="' + curve.id + '"] svg path';
  const stagePolygon = stage + ' [data-presentation-shape="' + polygon.id + '"] svg path';
  const stageCrossing = stage + ' [data-presentation-shape="' + crossShape.id + '"] svg path';
  await wait(stageCurve, 'paint the authored Bézier path in the audience view');
  assert.match(await evaluate(`${ui(stageCurve)}.getAttribute('d')`), /C/u);
  assert.match(await evaluate(`${ui(stagePolygon)}.getAttribute('d')`), /Z/u);
  assert.equal(await evaluate(`${ui(stageCrossing)}.getAttribute('d')`), crossing);
  await shot('pptx-066-reopened-closed-and-open-paths-in-show');
  await hit('close the actual presentation', stage + ' button[aria-label="关闭"]');
  if (savedChecklistSamples) {
    copyFileSync(file,join(savedChecklistSamples,'pptx-066-freeform-native-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples,'pptx-066-freeform-proof.json'), JSON.stringify({
      unchangedDraftRevision: original.revision, angle, edges, nativeCurve, layout, crossed, crossing,
    },null,2)+'\n');
  }
  passed('PPTX-066 native freeform and curve, Shift lock, last-node and full cancellation, path history and audience output');
  passed('PPTX-068 DrawingML custom freeform permits a native self-intersection in preview, disk, and live playback');
}
