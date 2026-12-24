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
import { strFromU8, unzipSync } from 'fflate';
import { pptxGuideDesktopDriver } from './check-pptx-slide-guides-desktop.mjs';
import { pptxInkFixtures } from './check-pptx-ink-desktop.mjs';
export { pptxInkFixtures };

const [fixture] = pptxInkFixtures;
const paper = '.office-center .document-body .slide-surface[data-document-page="1"]:not([hidden])';
const body = '.document-body[data-slide-draw-tool]';
const live = paper + ' .office-slide-ink-layer [data-live-ink]';
const stage = '.office-slideshow[open]';
const button = label => 'button[aria-label=' + JSON.stringify(label) + ']';
const command = label => '.document-ribbon:not([hidden]) ' + button(label);
const settings = '.office-slide-ink-settings';
const colorField = settings + ' input[type=color]';
const widthField = settings + ' input[type=number]';
const sample = settings + ' .office-slide-ink-sample polyline';

export async function checkPptxInkToolsDesktop(context) {
  const { call, evaluate, hit, mouseClick, passed, project, reopenSavedOffice, resize, saveDocument, savedChecklistSamples,
    shot, ui, until } = context;
  const { box, deck, history, hitShape, mouse, nextFrame, open, painted, status, tab, wait } = pptxGuideDesktopDriver(context);
  const file = join(project, fixture);
  const input = unzipSync(readFileSync(file));
  await resize(1680, 970);
  await open(fixture);
  const native = async () => (await deck()).slides[0].elements.filter(shape => shape.type === 'ink');
  const layout = (await deck()).slides[0].layout.partPath;
  const priorIds = (await native()).map(shape => shape.id);
  const authored = (id, root = paper) => root + ' :is([data-slide-text-object="slide:' + id
    + '"], [data-presentation-shape="' + id + '"]) .office-slide-ink';
  const root = () => evaluate(`${ui(body)}?.dataset.slideDrawTool`);
  const selected = () => evaluate(`${ui(paper + ' [data-slide-shape].office-active-object')}?.dataset.slideShape`);
  const real = async (x, y) => {
    const rect = await box(paper);
    return { x: rect.left + rect.width * x, y: rect.top + rect.height * y };
  };
  const point = (type, position, force, pointerType = 'pen') => call('Input.dispatchMouseEvent', {
    type, ...position, force, pointerType, button: 'left', buttons: type === 'mouseReleased' ? 0 : 1, clickCount: 1,
  });
  const keyboard = async (key, code) => {
    for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',
      { type, key, code: key === ' ' ? 'Space' : key, windowsVirtualKeyCode: code });
  };
  const style = selector => evaluate(`(() => {
    const node = ${ui(selector)};
    return { color: node.getAttribute('stroke') ?? node.getAttribute('fill'),
      opacity: +getComputedStyle(node).opacity, width: parseFloat(getComputedStyle(node).strokeWidth) };
  })()`);
  const changeBrush = async (color, width) => {
    await mouseClick(command('墨迹颜色和宽度'));
    await wait(sample, 'show the actual settings and brush preview');
    const before = await style(sample);
    await evaluate(`for (const [input, value] of [[${ui(colorField)},${JSON.stringify(color)}],[${ui(widthField)},${JSON.stringify(String(width))}]]) {
      input.value = value;
      input.dispatchEvent(new Event('input',{ bubbles:true }));
    }`);
    const changed = await style(sample);
    assert.equal(changed.color.toLowerCase(), color);
    assert.ok(Math.abs(changed.width - width * 1.333) < .01);
    assert.notDeepEqual(changed, before);
    await shot('pptx-106-brush-sample-' + width);
    await mouseClick(settings + ' button[type=submit]');
    return changed;
  };
  const drag = async (coords, pressure, observe, pointerType) => {
    const screen = await Promise.all(coords.map(([x,y]) => real(x,y)));
    await point('mousePressed', screen[0], pressure[0], pointerType);
    for (const [index, position] of screen.slice(1).entries()) {
      await point('mouseMoved', position, pressure[index + 1], pointerType);
      await nextFrame();
    }
    await observe(screen);
    await point('mouseReleased', screen.at(-1), 0, pointerType);
  };
  async function added(selected = priorIds) {
    return until(async () => (await native()).find(shape => !selected.includes(shape.id)), 'find the authored native stroke');
  }

  const selectedId = '4';
  const beforeSelection = await hitShape(selectedId);
  await mouse('mousePressed', beforeSelection);
  await mouse('mouseReleased', beforeSelection);
  assert.equal(await selected(), selectedId);
  await tab('审阅');
  await mouseClick(command('画笔'));
  await until(async () => await root() === 'ink', 'engage the pen without selecting another object');
  const baseline = await status();
  const penBrush = await changeBrush('#2869a8', 6);
  assert.equal((await status()).revision, baseline.revision);
  assert.match(await evaluate(`getComputedStyle(${ui(paper)}).cursor`), /2 20, crosshair/u);
  const curve = [[.16,.63],[.25,.56],[.35,.66],[.43,.56]];
  await drag(curve, [.18,.32,.8,.93], async () => {
    const pressure = live + '[data-slide-pressure-ink]';
    await wait(pressure, 'draw a variable-width live trail with the delivered pen events');
    assert.equal((await status()).revision, baseline.revision);
    assert.equal(await selected(), selectedId);
    const d = await evaluate(`${ui(pressure)}.getAttribute('d')`);
    assert.ok((d.match(/A/g) ?? []).length >= 8);
    await shot('pptx-106-pressure-before-commit');
  });
  const pen = await added();
  await painted();
  assert.equal((await status()).cursor, baseline.cursor + 1);
  const penStroke = pen.ink.traces[0].points.map(point => point.pressure);
  assert.deepEqual(penStroke,[18,32,80,93]);
  assert.deepEqual(pen.ink.traceFormats[0].channels.at(-1), { name:'F', type:'integer', min:0, max:100, units:'%' });
  const savedPen = authored(pen.id) + ' path[data-slide-pressure-ink]';
  assert.equal((await style(savedPen)).color, '#2869A8');
  const penContour = await evaluate(`${ui(savedPen)}.getAttribute('d')`);
  await history('撤销');
  await painted();
  assert.deepEqual((await native()).map(shape => shape.id), priorIds);
  await history('重做');
  await painted();
  assert.equal(await evaluate(`${ui(savedPen)}.getAttribute('d')`), penContour);

  const beforeCancel = await status();
  await drag([[.18,.40],[.34,.43],[.39,.48]],[.2,.5,.8],async () => {
    await wait(live, 'show the live pressure stroke before Escape');
    await keyboard('Escape',27);
    await until(() => evaluate(`!${ui(live)}`), 'cancel all uncommitted stroke paint');
  });
  assert.equal((await status()).revision, beforeCancel.revision);
  await drag([[.47,.23],[.56,.31],[.65,.24]],[.2,.45,.8],async () => {
    await wait(live, 'show the live pressure stroke before switching tools');
    await evaluate(`${ui(command('荧光笔'))}.focus()`);
    assert.equal(await evaluate(`document.activeElement === ${ui(command('荧光笔'))}`), true);
    await keyboard(' ',32);
    await until(async () => await root() === 'inkHighlighter' && !await evaluate(`Boolean(${ui(live)})`),
      'cancel the pending pen stroke when choosing the highlighter');
  });
  assert.equal((await status()).revision, beforeCancel.revision);
  const highlighterBrush = await changeBrush('#d59511', 15);
  assert.equal(highlighterBrush.opacity, .38);
  assert.equal((await status()).revision, beforeCancel.revision);
  await drag([[.48,.68],[.58,.76],[.67,.67],[.78,.62]], [.19,.38,.74,.96], async () => {
    await wait(live + '[data-slide-highlighter]', 'preview the constant-width translucent highlighter');
    assert.deepEqual(await style(live), { color:'#D59511', opacity:.38, width:15 });
    assert.equal((await status()).revision, beforeCancel.revision);
    await shot('pptx-106-highlighter-on-document-before-commit');
  });
  const highlighter = await added([...priorIds,pen.id]);
  await painted();
  const highlighterMark = authored(highlighter.id) + ' polyline[data-slide-highlighter]';
  const nativeHighlighter = highlighter.ink.brushes[0].properties;
  assert.deepEqual(nativeHighlighter.filter(item => ['color','rasterOp','transparency','ignorePressure'].includes(item.name)), [
    { name:'color',value:'#D59511' }, { name:'rasterOp',value:'maskPen' }, { name:'transparency',value:'62',units:'%' }, { name:'ignorePressure',value:'true' },
  ]);
  assert.ok(highlighter.ink.traces[0].points.every(point => point.pressure === undefined));
  assert.equal((await status()).cursor, beforeCancel.cursor + 1);
  await history('撤销');
  await painted();
  assert.equal((await native()).some(item => item.id === highlighter.id), false);
  await history('重做');
  await painted();
  assert.equal((await style(highlighterMark)).opacity, .38);
  await mouseClick(command('墨迹橡皮擦'));
  const beforeErase = await status();
  const bounds = await box(authored(highlighter.id));
  const miss = {x:bounds.left + bounds.width * .08,y:bounds.top + bounds.height * .08};
  await point('mousePressed',miss,1);
  await point('mouseReleased',miss,0);
  assert.equal((await status()).revision, beforeErase.revision);
  const eraser = await evaluate(`(() => {
    const stroke = ${ui(highlighterMark)};
    const point = stroke.getPointAtLength(stroke.getTotalLength() * .4).matrixTransform(stroke.getScreenCTM());
    return { x: point.x, y: point.y };
  })()`);
  await point('mousePressed',eraser,1);
  await point('mouseReleased',eraser,0);
  await until(async () => !(await native()).some(item => item.id === highlighter.id), 'erase only the hit highlighter stroke');
  await painted();
  assert.equal((await status()).cursor, beforeErase.cursor + 1);
  for (const [label, exists] of [['撤销',true],['重做',false],['撤销',true]]) {
    await history(label);
    await painted();
    assert.equal((await native()).some(item => item.id === highlighter.id), exists);
  }
  assert.deepEqual((await native()).map(shape => shape.id), [...priorIds,pen.id,highlighter.id]);
  await saveDocument();
  const output = unzipSync(readFileSync(file));
  for (const part of ['ppt/ink/oldInk.xml','ppt/media/oldInk.png']) assert.deepEqual(output[part],input[part]);
  assert.match(strFromU8(output[pen.partPath]), /name="F" type="integer" units="%" min="0" max="100"/u);
  assert.match(strFromU8(output[highlighter.partPath]), /name="rasterOp" value="maskPen"/u);
  for (const part of [pen,highlighter]) assert.ok(Object.keys(output).some(name => name.endsWith(part.partPath.split('/').at(-1).replace('.xml','.png'))));
  await reopenSavedOffice(fixture,paper);
  assert.equal((await deck()).slides[0].layout.partPath,layout);
  assert.deepEqual((await native()).find(item => item.id === pen.id).ink.traces[0].points.map(point => point.pressure), penStroke);
  assert.deepEqual((await native()).find(item => item.id === highlighter.id).ink.brushes[0].properties, nativeHighlighter);
  await wait(savedPen, 'render the saved pressure outline');
  const actual = await style(highlighterMark);
  assert.ok(Math.abs(actual.width - 15) < .001);
  assert.equal(actual.opacity, .38);
  await mouseClick('.document-reading-controls:not([hidden]) ' + button('从当前页放映'));
  const audiencePen = authored(pen.id,stage) + ' path';
  const audienceHighlight = authored(highlighter.id,stage) + ' polyline';
  await wait(audiencePen, 'paint both saved stroke types on the real audience canvas');
  assert.equal(await evaluate(`${ui(audiencePen)}.getAttribute('d')`),penContour);
  assert.deepEqual(await style(audienceHighlight),actual);
  await shot('pptx-106-pressure-and-highlighter-in-saved-slideshow');
  await hit('close the live presentation',stage + ' ' + button('关闭'));
  if (savedChecklistSamples) {
    copyFileSync(file,join(savedChecklistSamples,'pptx-106-pen-and-highlighter-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples,'pptx-106-native-ink-proof.json'),JSON.stringify({
      layout, pen: { id:pen.id, part:pen.partPath, pressure:penStroke, penBrush, outline:penContour },
      highlighter: { id:highlighter.id, part:highlighter.partPath, highlighterBrush, actual, nativeHighlighter },
      baselineRevision: baseline.revision, cancellationRevision: beforeCancel.revision, eraserMissRevision: beforeErase.revision,
    },null,2)+'\n');
  }
  passed('PPTX-106 desktop pen hit-testing and pressure, highlighter, settings, cancellation, stroke history, native persistence and playback');
}
