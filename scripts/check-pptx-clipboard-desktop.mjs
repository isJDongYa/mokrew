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

const source = 'pptx-19-object-clipboard-and-trigger.pptx';
const target = 'pptx-18-canvas-geometry-and-groups.pptx';
const chartSource = 'pptx-07-tables-and-charts.pptx';
const painter = 'pptx-20-object-painters-and-drawing.pptx';
const nested = 'pptx-85-nested-connected-drawing-groups.pptx';
const palette = 'pptx-40-master-colors-and-backgrounds.pptx';
export const pptxClipboardFixtures = [source, target, chartSource, painter, nested, palette];
const names = ['Transfer trigger', 'Transfer destination', 'Transfer path', 'Transfer diagram'];
const surface = '.document-body .slide-surface:not([hidden])';
const paper = page => surface + '[data-document-page=' + JSON.stringify(String(page)) + ']';
const drawing = (page, id) => paper(page) + ' [data-slide-text-object=' + JSON.stringify('slide:' + id) + ']';
const button = label => 'button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)';
const ribbon = '.document-ribbon:not([hidden]) ';
const cue = id => '.office-slideshow[open] [data-presentation-shape=' + JSON.stringify(id) + ']';

export async function checkPptxClipboardDesktop(context) {
  const { activeDocument, call, evaluate, host, mouseClick, mousePoint, openOffice, passed, project, reopenSavedOffice, resize,
    saveDocument, savedChecklistSamples, shot, toggleMax, ui, until } = context;
  const deck = async () => (await host.runtime.dispatch('document.preview',
    { id: await activeDocument(), view: 'workbench' })).content.presentation;
  const read = name => readFileSync(join(project, name));
  const visible = selector => evaluate(`(() => {
    const node = ${ui(selector)};
    if (!node?.getClientRects().length) return false;
    const box = node.getBoundingClientRect();
    return Boolean(node.contains(document.elementFromPoint(box.x + box.width / 2, box.y + box.height / 2)));
  })()`);
  const pointer = async (selector, label) => {
    await until(() => visible(selector), label);
    await mouseClick(selector);
  };
  const control = label => pointer(ribbon + button(label), 'click ' + label);
  const tab = label => pointer(ribbon + '[role=tab][aria-label=' + JSON.stringify(label) + ']', 'show ' + label);
  const edit = async () => {
    const reader = '.document-mode[aria-label="编辑"]';
    const editor = '.document-mode[aria-label="只读"]:not([aria-busy])';
    const mode = await until(async () => await visible(editor) ? 'edit' : await visible(reader) ? 'read' : false,
      'show a ready document mode control');
    if (mode === 'read') await pointer(reader, 'enter editable presentation');
    await until(() => visible(editor), 'restore the document in edit mode');
  };
  const nav = async page => {
    const selector = '.office-nav .office-nav-item[data-slide-number=' + JSON.stringify(String(page)) + ']';
    await pointer(selector, 'navigate to visible slide ' + page);
    // Navigation updates the selected thumbnail before the page surface is
    // repainted. Wait for both before focusing the canvas or starting a show.
    await until(() => evaluate(`(async () => {
      for (let frame = 0; frame < 3; frame++) {
        await new Promise(resolve => requestAnimationFrame(resolve));
        if (!${ui(selector + '[aria-current=page]')} || !${ui(paper(page))}?.getClientRects().length) return false;
      }
      return true;
    })()`), 'make slide current ' + page);
  };
  const select = async (page, items) => {
    await tab('视图');
    await control('选择窗格');
    for (const [index, item] of items.entries()) {
      const row = '.office-properties:not([hidden]) [data-slide-object=' + JSON.stringify(item.id) + '] ' + button(item.name);
      await until(() => visible(row), 'select source drawing ' + item.id);
      const position = await mousePoint(row);
      const modifiers = index > 0 ? 8 : 0;
      await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...position, button: 'left', buttons: 1, clickCount: 1, modifiers });
      await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...position, button: 'left', clickCount: 1, modifiers });
    }
    await pointer('.office-properties:not([hidden]) ' + button('关闭窗格'), 'close the drawing selector');
    await tab('开始');
    const selected = items.map(item => drawing(page, item.id));
    await until(() => evaluate(`${JSON.stringify(selected)}.every(selector =>
      document.querySelector(selector)?.classList.contains('office-active-object'))`), 'select every source identity on the actual page');
  };
  const copy = async () => {
    const marker = () => evaluate(`(async () => {
      const type = 'web application/x-mokrew-presentation-selection';
      const item = (await navigator.clipboard.read()).find(item => item.types.includes(type));
      return item ? (await item.getType(type)).text() : '';
    })()`);
    const previous = await marker();
    await control('复制');
    await until(async () => {
      const next = await marker();
      return !!next && next !== previous;
    },
      'publish the native drawing clipboard before leaving the source slide');
  };
  const paste = async () => {
    await evaluate(`${ui(surface)}.focus({ preventScroll: true })`);
    await control('粘贴');
  };
  const pageModel = index => deck().then(deck => deck.slides[index - 1]);
  const idsOn = async index => (await pageModel(index)).elements.map(item => item.id);
  const historyPaste = async (page, original, pasted) => {
    for (const [label, ids] of [['撤销', original], ['重做', pasted]]) {
      await pointer('.office-quick-actions ' + button(label), label + ' the entire paste');
      await until(async () => JSON.stringify(await idsOn(page)) === JSON.stringify(ids), label + ' every pasted native identity together');
    }
  };
  const pictureReady = id => until(() => evaluate(`${ui(drawing(2, id) + ' img')}?.naturalWidth === 288`),
    'paint the copied original bitmap from its staged or reopened resource');
  const items = slide => names.map(name => slide.elements.find(item => item.name === name));
  const copiedItems = async () => {
    try {
      return await until(async () => {
        const page = (await deck()).slides[1];
        const copied = items(page);
        if (copied.some(item => !item)) return;
        return await evaluate(`${JSON.stringify(copied.map(item => drawing(2, item.id)))}.every(selector => document.querySelector(selector)?.getClientRects().length)`)
          ? { page, copied } : undefined;
      }, 'paint all copied native shapes on the destination slide');
    } catch (error) {
      const page = (await deck()).slides[1];
      const state = await evaluate(`({ message: document.querySelector('#status')?.innerText,
        notices: [...document.querySelectorAll('[role=alert]')].map(node => node.innerText) })`);
      await shot('checklist-pptx-clipboard-diagnostic');
      throw new Error(JSON.stringify({ shapes: page.elements.map(item => [item.id, item.name]), ...state }), { cause: error });
    }
  };
  const showEffect = async ({ copied }, route) => {
    const [trigger, imageTarget] = copied;
    await tab('放映');
    await control('从当前页放映');
    await until(() => evaluate(`${ui(cue(trigger.id))}?.getAttribute('role') === 'button'
        && ${ui(cue(imageTarget.id))}?.style.opacity === '0'`), 'wait for the newly pasted trigger and hidden destination');
    await pointer(cue(trigger.id), 'trigger the pasted target by clicking the remapped drawing');
    await until(() => evaluate(`${ui(cue(imageTarget.id))}?.getAnimations().some(animation =>
      animation.effect.getTiming().duration === 725 && animation.effect.getTiming().delay === 150)`),
      'start the pasted animation with the recorded duration and delay');
    await until(() => evaluate(`Number(getComputedStyle(${ui(cue(imageTarget.id))}).opacity) > .99`),
      'finish the pasted trigger animation visibly');
    await shot('checklist-pptx-clipboard-' + route + '-trigger-cold');
    await pointer('.office-slideshow[open] ' + button('关闭'), 'close the slideshow');
  };
  const check = ({ page, copied }) => {
    const [trigger, receiver, connector, bitmap] = copied;
    assert.deepEqual(connector.startConnection, { shapeId: trigger.id, index: 1 });
    assert.deepEqual(connector.endConnection, { shapeId: receiver.id, index: 3 });
    assert.equal(bitmap.clickAction.target, 'https://example.org/dispatch');
    const timing = page.animations.find(effect => effect.targetShapeId === receiver.id);
    assert.deepEqual([timing.trigger, timing.triggerShapeId, timing.durationMs, timing.delayMs], ['shapeClick', trigger.id, 725, 150]);
    return { copied: copied.map(item => item.id), endpoints: [connector.startConnection, connector.endConnection], timing,
      picture: { resource: bitmap.resourceId, link: bitmap.clickAction.target } };
  };
  const onlyDestination = (origin, revised, sourcePart) => {
    const before = unzipSync(origin), after = unzipSync(revised);
    assert.deepEqual(after[sourcePart], before[sourcePart]);
  };
  const chartPainted = (page, id) => until(() => evaluate(`(() => {
    const canvas = ${ui(drawing(page, id) + ' canvas.office-chart')};
    if (!canvas?.width || !canvas.height) return false;
    const pixels = canvas.getContext('2d').getImageData(0, 0, canvas.width, canvas.height).data;
    const colors = new Set();
    for (let index = 0; index < pixels.length && colors.size < 12; index += 104) {
      if (pixels[index + 3]) colors.add([pixels[index], pixels[index + 1], pixels[index + 2]].join(','));
    }
    return colors.size >= 12;
  })()`), 'paint the pasted native chart with nonempty series pixels');
  const addedShapes = async (page, previous, count) => until(async () => {
    const shapes = (await pageModel(page)).elements.filter(item => !previous.includes(item.id));
    return shapes.length === count && shapes;
  }, 'paint the expected newly allocated objects');
  const shapeGraph = shape => ({ id: shape.id, name: shape.name, bounds: shape.bounds,
    rotation: shape.rotation, flipHorizontal: shape.flipHorizontal, flipVertical: shape.flipVertical,
    childBounds: shape.childBounds, start: shape.startConnection, end: shape.endConnection, children: shape.children?.map(shapeGraph) });
  const compareLayoutParts = (beforeBytes, afterBytes) => {
    const before = unzipSync(beforeBytes), after = unzipSync(afterBytes);
    for (const part of Object.keys(before).filter(part => /^ppt\/(?:theme|slideLayouts|slideMasters)\//u.test(part))) {
      assert.deepEqual(after[part], before[part], part);
    }
  };
  const startShow = async () => {
    await tab('放映');
    await control('从当前页放映');
  };
  const drawingOnStage = id => evaluate(`(() => {
    const drawing = ${ui(cue(id))};
    const bounds = drawing?.getBoundingClientRect();
    return Boolean(bounds?.width && bounds.height && getComputedStyle(drawing).visibility === 'visible'
      && Number(getComputedStyle(drawing).opacity) > .99);
  })()`);
  const closeShow = () => pointer('.office-slideshow[open] ' + button('关闭'), 'return from actual playback');

  await resize(1560, 950);
  await openOffice(source, paper(1));
  await edit();
  const sourceBytes = read(source);
  const sourcePage = (await deck()).slides[0];
  await select(1, items(sourcePage));
  await copy();
  await nav(2);
  const beforeSame = await idsOn(2);
  await paste();
  const within = await copiedItems();
  const sameLive = check(within);
  assert.deepEqual(within.copied.map(item => item.bounds), items(sourcePage).map(item => item.bounds));
  await historyPaste(2, beforeSame, await idsOn(2));
  await pictureReady(within.copied[3].id);
  assert.deepEqual(read(source), sourceBytes);
  await shot('checklist-pptx-clipboard-same-live');
  await saveDocument();
  const withinSaved = read(source);
  onlyDestination(sourceBytes, withinSaved, sourcePage.partPath);
  await reopenSavedOffice(source, surface);
  await edit();
  await nav(2);
  const withinCold = await copiedItems();
  assert.deepEqual(check(withinCold), sameLive);
  await pictureReady(withinCold.copied[3].id);
  await shot('checklist-pptx-clipboard-same-cold');
  await showEffect(withinCold, 'same');
  await toggleMax(false);

  await openOffice(target, surface);
  await edit();
  await nav(2);
  const foreignBytes = read(target);
  const foreignOrigin = (await deck()).slides[0].partPath;
  await tab('开始');
  const beforeAcross = await idsOn(2);
  await paste();
  const across = await copiedItems();
  const crossLive = check(across);
  assert.deepEqual(across.copied.map(item => item.bounds), items(sourcePage).map(item => item.bounds));
  await historyPaste(2, beforeAcross, await idsOn(2));
  await pictureReady(across.copied[3].id);
  assert.deepEqual(read(target), foreignBytes);
  await shot('checklist-pptx-clipboard-cross-live');
  await saveDocument();
  const acrossSaved = read(target);
  onlyDestination(foreignBytes, acrossSaved, foreignOrigin);
  await reopenSavedOffice(target, surface);
  await edit();
  await nav(2);
  const acrossCold = await copiedItems();
  assert.deepEqual(check(acrossCold), crossLive);
  await pictureReady(acrossCold.copied[3].id);
  await shot('checklist-pptx-clipboard-cross-cold');
  await showEffect(acrossCold, 'cross');
  await toggleMax(false);

  await openOffice(chartSource, surface);
  await edit();
  const initialChartBytes = unzipSync(read(chartSource));
  const chartModel = await deck();
  const initialChartIndex = chartModel.slides.findIndex(page => page.elements.some(item => item.type === 'chart'));
  const initialChart = chartModel.slides[initialChartIndex].elements.find(item => item.type === 'chart');
  await nav(initialChartIndex + 1);
  await chartPainted(initialChartIndex + 1, initialChart.id);
  await select(initialChartIndex + 1, [initialChart]);
  await copy();
  await toggleMax(false);
  await openOffice(target, surface);
  await nav(2);
  await tab('开始');
  const beforeChart = await idsOn(2);
  await paste();
  const latestChart = () => (deck().then(model => model.slides[1].elements.find(item => item.type === 'chart' && item.partPath !== initialChart.partPath)));
  const chart = await until(latestChart, 'commit a transferred native chart without flattening to an image');
  assert.deepEqual(chart.series, initialChart.series);
  assert.equal(chart.editableData, true);
  await historyPaste(2, beforeChart, await idsOn(2));
  await chartPainted(2, chart.id);
  await shot('checklist-pptx-clipboard-chart-live');
  await saveDocument();
  const chartSaved = read(target);
  await reopenSavedOffice(target, surface);
  await edit();
  await nav(2);
  const chartCold = await until(latestChart, 'recover the transferred native chart after opening persisted bytes');
  assert.deepEqual(chartCold.series, chart.series);
  assert.deepEqual(unzipSync(chartSaved)[chartCold.sourceWorkbook.partPath], initialChartBytes[initialChart.sourceWorkbook.partPath]);
  await chartPainted(2, chartCold.id);
  await shot('checklist-pptx-clipboard-chart-cold');
  const chartImage = await evaluate(ui(drawing(2, chartCold.id) + ' canvas.office-chart') + '.toDataURL()');
  await startShow();
  await until(() => evaluate(ui(cue(chartCold.id) + ' canvas.office-chart') + '?.toDataURL() === ' + JSON.stringify(chartImage)),
    'reproduce the saved editable chart in the actual show');
  await shot('pptx-115-pasted-chart-live-show');
  await closeShow();
  await toggleMax(false);

  await openOffice(nested, surface);
  await edit();
  await nav(3);
  const nestedSource = (await pageModel(3)).elements;
  await select(3, nestedSource);
  await copy();
  await toggleMax(false);
  await openOffice(target, surface);
  await edit();
  await nav(1);
  await tab('开始');
  const initialNested = await idsOn(1);
  const preGroupBytes = read(target);
  await paste();
  const nestedPaste = await addedShapes(1, initialNested, 2);
  const sourceGroup = nestedSource.find(item => item.type === 'group');
  const newGroup = nestedPaste.find(item => item.type === 'group');
  const newDispatch = nestedPaste.find(item => item.type !== 'group');
  const inner = newGroup.children[0];
  const [intake, review, internal] = inner.children;
  const crossConnector = newGroup.children[2];
  const nestedIds = [...initialNested, ...nestedPaste.map(item => item.id)];
  const withoutIds = shape => ({ name: shape.name, bounds: shape.bounds, type: shape.type, childBounds: shape.childBounds,
    children: shape.children?.map(withoutIds) });
  assert.deepEqual(nestedPaste.map(withoutIds), nestedSource.map(withoutIds));
  assert.deepEqual(newGroup.childBounds, sourceGroup.childBounds);
  assert.deepEqual([internal.startConnection.shapeId, internal.endConnection.shapeId], [intake.id, review.id]);
  assert.deepEqual([crossConnector.startConnection.shapeId, crossConnector.endConnection.shapeId], [review.id, newDispatch.id]);
  const flatten = list => list.flatMap(item => [item.id,...flatten(item.children ?? [])]);
  const entirePastePage = flatten((await pageModel(1)).elements);
  assert.equal(new Set(entirePastePage).size, entirePastePage.length);
  await historyPaste(1, initialNested, nestedIds);
  await saveDocument();
  const nestedBytes = read(target);
  compareLayoutParts(preGroupBytes, nestedBytes);
  await reopenSavedOffice(target, surface);
  await edit();
  await nav(1);
  const nestedCold = await addedShapes(1, initialNested, 2);
  assert.deepEqual(nestedCold.map(shapeGraph), nestedPaste.map(shapeGraph));
  await startShow();
  await until(() => drawingOnStage(intake.id), 'paint the editable group member inside the nested group on the live stage');
  await until(() => evaluate('Boolean(' + ui(cue(crossConnector.id) + ' > svg.office-slide-geometry > path') + ')'),
    'paint the saved connector between the copied group and the copied peer');
  await shot('pptx-115-nested-group-live-show');
  await closeShow();
  await select(1, [newGroup]);
  await evaluate(ui(drawing(1, newGroup.id)) + '.focus({preventScroll:true})');
  for (const type of ['rawKeyDown','keyUp']) await call('Input.dispatchKeyEvent', {
    type, key: 'ArrowRight', code: 'ArrowRight', windowsVirtualKeyCode: 39,
  });
  await until(async () => (await pageModel(1)).elements.find(item => item.id===newGroup.id)?.bounds.x===newGroup.bounds.x+12_700,
    'edit the freshly reopened native group without flattening its children');
  await pointer('.office-quick-actions ' + button('撤销'), 'undo the proof edit to the pasted group');
  await until(async () => (await pageModel(1)).elements.find(item => item.id===newGroup.id)?.bounds.x===newGroup.bounds.x,
    'restore the pasted group position');
  await toggleMax(false);

  await openOffice(palette, surface);
  await edit();
  await nav(1);
  const swatch = (await pageModel(1)).elements.find(item => item.name === 'Palette swatch');
  assert.equal(swatch.fill.scheme, 'accent1');
  await select(1, [swatch]);
  await copy();
  await toggleMax(false);
  await openOffice(target, surface);
  await edit();
  await nav(2);
  await tab('开始');
  const themeBefore = await idsOn(2);
  const colorBefore = read(target);
  const { accent1: destinationAccent } = (await pageModel(2)).theme.colors;
  assert.notEqual(destinationAccent, swatch.fill.color);
  await paste();
  const [swatchPaste] = await addedShapes(2, themeBefore, 1);
  assert.deepEqual(swatchPaste.bounds, swatch.bounds);
  assert.deepEqual(swatchPaste.fill, { ...swatch.fill, color: destinationAccent });
  await historyPaste(2,themeBefore,await idsOn(2));
  await saveDocument();
  const themeBytes = read(target);
  compareLayoutParts(colorBefore, themeBytes);
  await reopenSavedOffice(target, surface);
  await edit();
  await nav(2);
  const [swatchCold] = await addedShapes(2, themeBefore, 1);
  assert.deepEqual(swatchCold.fill,swatchPaste.fill);
  await startShow();
  const rgb = 'rgb(' + destinationAccent.slice(1).match(/../gu).map(pair => Number.parseInt(pair,16)).join(', ') + ')';
  await until(() => evaluate(`(() => {
    const path = ${ui(cue(swatchCold.id) + ' > svg.office-slide-geometry > path')};
    return path && getComputedStyle(path).fill === ${JSON.stringify(rgb)};
  })()`), 'use the recipient theme slot in actual playback');
  await shot('pptx-115-destination-theme-slot');
  await closeShow();
  await toggleMax(false);

  await openOffice(source, surface);
  await edit();
  await nav(1);
  const missingTrigger = (await pageModel(1)).elements.filter(item => names.slice(1,3).includes(item.name));
  await select(1, missingTrigger);
  await copy();
  await toggleMax(false);
  await openOffice(target, surface);
  await edit();
  await nav(1);
  await tab('开始');
  const beforePartial = await idsOn(1);
  const prePartialBytes = read(target);
  await paste();
  const partial = await addedShapes(1, beforePartial, 2);
  const [partialTarget, partialConnector] = partial;
  const loss = await until(() => evaluate(`(() => {
    const note = document.querySelector('#notice')?.textContent;
    return note?.includes('1 个连接线端点') && note.includes('1 个动画') && note;
  })()`), 'describe both dependency losses after completing the paste');
  await shot('pptx-115-missing-references-notice');
  assert.equal(partialConnector.startConnection, undefined);
  assert.deepEqual(partialConnector.endConnection, { shapeId: partialTarget.id, index: 3 });
  assert.ok(!(await pageModel(1)).animations.some(effect => effect.targetShapeId===partialTarget.id));
  await historyPaste(1, beforePartial, await idsOn(1));
  await saveDocument();
  const partialBytes = read(target);
  compareLayoutParts(prePartialBytes, partialBytes);
  await reopenSavedOffice(target, surface);
  await edit();
  await nav(1);
  assert.deepEqual((await addedShapes(1,beforePartial,2)).map(shapeGraph),partial.map(shapeGraph));
  await startShow();
  await until(() => drawingOnStage(partialTarget.id), 'keep the copied target visible when its trigger was omitted');
  await until(() => evaluate('Boolean(' + ui(cue(partialConnector.id) + ' > svg.office-slide-geometry > path') + ')'),
    'render the line with the surviving attachment in the saved show');
  await shot('pptx-115-missing-references-live-show');
  await closeShow();
  await toggleMax(false);

  await openOffice(painter, paper(1));
  await edit();
  const originalPainter = read(painter);
  const [paintingSource, paintingTarget] = (await deck()).slides;
  const authored = paintingSource.elements.find(item => item.name === 'Release design');
  const receiving = paintingTarget.elements.find(item => item.name === 'Receiving target');
  await nav(1);
  await select(1, [authored]);
  await tab('动画');
  if (await visible(ribbon + button('动画刷'))) await control('动画刷');
  else {
    await pointer('button.office-group-trigger[aria-label="对象动画"]', 'open the compact object animation controls');
    await pointer('.office-group-popup ' + button('动画刷'), 'activate the native animation brush');
  }
  await until(() => evaluate('Boolean(' + ui('.document-body[data-slide-brush="animation"]') + ')'), 'arm the animation brush');
  await nav(2);
  await pointer(drawing(2, receiving.id), 'paint the original native timing onto the receiving shape');
  const brush = await until(async () => {
    const latest = (await deck()).slides[1].animations;
    const copied = latest.find(item => item.targetShapeId === receiving.id && item.durationMs === 860 && item.delayMs === 120);
    return copied && latest;
  }, 'observe the source effect and duration in the current AST before save');
  assert.deepEqual(brush[1], paintingTarget.animations[1]);
  assert.deepEqual(read(painter), originalPainter);
  await shot('checklist-pptx-animation-painter-live');
  await saveDocument();
  const painterSaved = read(painter);
  onlyDestination(originalPainter, painterSaved, paintingSource.partPath);
  await reopenSavedOffice(painter, surface);
  await edit();
  await nav(2);
  const brushCold = (await deck()).slides[1].animations;
  assert.deepEqual(brushCold, brush);
  await tab('放映');
  await control('从当前页放映');
  await until(() => evaluate(`${ui(cue(receiving.id))}?.style.opacity === '0'`), 'wait for the painted entrance after cold opening');
  await pointer('.office-slideshow[open] ' + button('下一页'), 'perform the first cue of the saved painted animation');
  await until(() => evaluate(`${ui(cue(receiving.id))}?.getAnimations().some(item => item.effect.getTiming().duration === 860
    && item.effect.getTiming().delay === 120)`), 'see the cold animation run with 860ms duration and 120ms delay');
  await until(() => evaluate(`Number(getComputedStyle(${ui(cue(receiving.id))}).opacity) > .99`), 'see the cold animation finish');
  await shot('checklist-pptx-animation-painter-cold');
  await pointer('.office-slideshow[open] ' + button('关闭'), 'close the painted slideshow');
  await toggleMax(false);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    writeFileSync(join(savedChecklistSamples, 'pptx-19-paste-next-page-desktop-cold.pptx'), withinSaved);
    writeFileSync(join(savedChecklistSamples, 'pptx-19-cross-file-paste-desktop-cold.pptx'), acrossSaved);
    writeFileSync(join(savedChecklistSamples, 'pptx-07-chart-paste-desktop-cold.pptx'), chartSaved);
    writeFileSync(join(savedChecklistSamples, 'pptx-115-nested-group-reopened.pptx'), nestedBytes);
    writeFileSync(join(savedChecklistSamples, 'pptx-115-theme-slot-reopened.pptx'), themeBytes);
    writeFileSync(join(savedChecklistSamples, 'pptx-115-missing-references-reopened.pptx'), partialBytes);
    writeFileSync(join(savedChecklistSamples, 'pptx-20-animation-painter-desktop-cold.pptx'), painterSaved);
    writeFileSync(join(savedChecklistSamples, 'clipboard-proof.json'), JSON.stringify({
      sameLive, sameCold: check(withinCold), crossLive, crossCold: check(acrossCold),
      chart: { id: chart.id, series: chart.series.length, workbook: chart.sourceWorkbook.partPath, coldId: chartCold.id },
      nested: nestedCold.map(shapeGraph),
      theme: { source: swatch.fill, destination: swatchCold.fill },
      partial: { drawings: partial.map(shapeGraph), notification: loss },
      brush, brushCold,
    }, null, 2) + '\n');
  }
  passed('PPTX-E119', 'PPTX-E120', 'PPTX-E122', 'PPTX-E123', 'PPTX-E124');
  passed('PPTX-115 PPTX-UI-036');
}
