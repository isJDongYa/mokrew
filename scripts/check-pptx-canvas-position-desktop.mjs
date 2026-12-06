import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';
import { checkPptxGradientDesktop, pptxGradientFixtures } from './check-pptx-gradient-desktop.mjs';
import { checkPptxFormatBrushDesktop, pptxFormatBrushFixtures } from './check-pptx-format-brush-desktop.mjs';
import { checkPptxClipboardDesktop, pptxClipboardFixtures } from './check-pptx-clipboard-desktop.mjs';
import { checkPptxGroupingDesktop, pptxGroupingFixtures } from './check-pptx-grouping-desktop.mjs';

const arrangement = 'pptx-18-canvas-geometry-and-groups.pptx';
const guidance = 'pptx-10-saved-view-and-guides.pptx';
const measuring = 'pptx-19-object-clipboard-and-trigger.pptx';
const viewport = '.office-workspace .office-center > .document-body';
const slide = viewport + ' .slide-surface[data-document-page="1"]:not([hidden])';
const ribbon = '.document-ribbon:not([hidden])';
const zoomField = '.slide-zoom-controls input[data-zoom]';
const guide = orientation => slide + ' .office-slide-guide[data-orientation=' + JSON.stringify(orientation) + ']';
const drawing = id => slide + ' [data-slide-shape=' + JSON.stringify(id) + ']';
const command = label => ' button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)';
const menu = label => '[role=menuitem][aria-label=' + JSON.stringify(label) + ']';
const emuPerInch = 914400;
const groupingOnly = process.env.MOKREW_PPTX_CANVAS_CASE === 'groups';
const clipboardOnly = process.env.MOKREW_PPTX_CANVAS_CASE === 'clipboard';
const formatBrushOnly = process.env.MOKREW_PPTX_CANVAS_CASE === 'formatBrush';
const gradientOnly = process.env.MOKREW_PPTX_CANVAS_CASE === 'gradients';
export const pptxCanvasPositionFixtures = groupingOnly ? pptxGroupingFixtures
  : clipboardOnly ? pptxClipboardFixtures : formatBrushOnly ? pptxFormatBrushFixtures
  : gradientOnly ? pptxGradientFixtures : [arrangement, guidance, measuring];

function visualBounds({ bounds: box, rotation = 0 }) {
  const angle = rotation * Math.PI / 180;
  const width = Math.abs(Math.cos(angle)) * box.width + Math.abs(Math.sin(angle)) * box.height;
  const height = Math.abs(Math.sin(angle)) * box.width + Math.abs(Math.cos(angle)) * box.height;
  return { x: box.x + (box.width - width) / 2, y: box.y + (box.height - height) / 2, width, height };
}

export async function checkPptxCanvasPositionDesktop(context) {
  if (groupingOnly) return checkPptxGroupingDesktop(context);
  if (clipboardOnly) return checkPptxClipboardDesktop(context);
  if (formatBrushOnly) return checkPptxFormatBrushDesktop(context);
  if (gradientOnly) return checkPptxGradientDesktop(context);
  const { activeDocument, call, evaluate, host, mousePoint, openOffice, passed, project, reopenSavedOffice,
    resize, saveDocument, savedChecklistSamples, shot, toggleMax, tree, ui, until, waitForForm } = context;
  const artifactFiles = new Map();
  const presentation = async () =>
    (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation;
  const documentStatus = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
  const edit = () => click('.document-mode[aria-label="编辑"]', 'open the active presentation editor');
  const tab = label => click(ribbon + ' [role=tab][aria-label=' + JSON.stringify(label) + ']', 'show the ' + label + ' ribbon');
  const read = fixture => readFileSync(join(project, fixture));
  const visible = selector => evaluate(ui(selector) + '?.getClientRects().length');
  async function click(selector, label, modifiers = 0) {
    const point = await until(() => evaluate(`(() => {
      const node = ${ui(selector)};
      if (!node?.getClientRects().length) return;
      node.scrollIntoView({block:"nearest",inline:"nearest"});
      const box = node.getBoundingClientRect();
      const x = box.left + box.width / 2, y = box.top + box.height / 2;
      return node.contains(document.elementFromPoint(x, y)) ? { x, y } : undefined;
    })()`), label);
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...point, button: 'left', buttons: 1, clickCount: 1, modifiers });
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...point, button: 'left', clickCount: 1, modifiers });
  }
  const settleLayout = () => evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
  async function clickTool(label) {
    await settleLayout();
    const selector = command(label);
    const group = await until(() => evaluate(`(() => {
      const node = ${ui(ribbon + selector)} || ${ui('.office-group-popup' + selector)};
      const frame = node?.closest('.office-tool-group');
      const mode = frame?.closest('.office-group-slot')?.dataset.officeGroup || (node?.closest('.office-group-popup') ? 'popup' : '');
      return mode && { mode, name: frame.getAttribute('aria-label') };
    })()`), 'locate the ribbon group for ' + label);
    if (group.mode === 'compact') {
      await click(ribbon + ' .office-group-trigger[aria-label=' + JSON.stringify(group.name) + ']', 'open the compact ' + group.name + ' group');
    } else if (group.mode === 'hidden') {
      await click(ribbon + ' button[aria-label="更多功能组"]:not([hidden])', 'open the ribbon overflow');
      await click(menu(group.name), 'open the relocated ' + group.name + ' group');
    }
    await click((group.mode === 'inline' ? ribbon : '.office-group-popup') + selector, label);
  }
  const setZoom = async value => {
    await until(() => visible(zoomField), 'show the slide zoom field');
    const field = ui(zoomField);
    await evaluate(field + '.focus();' + field + '.select()');
    await call('Input.insertText', { text: value + '%' });
    const key = { key: 'Enter', code: 'Enter', windowsVirtualKeyCode: 13 };
    await call('Input.dispatchKeyEvent', { type: 'keyDown', ...key });
    await call('Input.dispatchKeyEvent', { type: 'keyUp', ...key });
    await until(() => evaluate(field + '.value === ' + JSON.stringify(value + '%')), 'apply numeric zoom ' + value);
  };
  const fitPage = () => click('.slide-zoom-controls button[aria-label="适应整页"]', 'fit the selected slide within both viewport limits');
  const selectForArrange = async targets => {
    await tab('视图');
    await clickTool('选择窗格');
    for (const [index, target] of targets.entries()) {
      const row = '.office-properties:not([hidden]) [data-slide-object=' + JSON.stringify(target.id) + ']';
      await click(row + ' button[aria-label=' + JSON.stringify(target.name) + ']', 'select ' + target.name, index ? 8 : 0);
    }
    await until(() => evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(slide + ' [data-slide-shape].office-active-object')}))
      .map(node => node.dataset.slideShape).sort().join(',') === ${JSON.stringify(targets.map(target => target.id).sort().join(','))}`),
    'select exactly the required native objects on the actual slide');
    await click('.office-properties:not([hidden]) button[aria-label="关闭窗格"]', 'restore the full slide canvas');
    await tab('开始');
  };
  const arrange = async label => {
    const { revision } = await documentStatus();
    await until(() => evaluate(ui(slide) + '?.dataset.documentRevision === ' + JSON.stringify(String(revision))),
      'load the current revision before opening the alignment tool');
    await clickTool('对齐对象');
    await click(menu(label), 'apply ' + label);
  };
  const shape = async id => (await presentation()).slides[0].elements.find(item => item.id === id);
  const screenGeometry = id => evaluate(`(() => {
    const page = ${ui(slide)}?.getBoundingClientRect();
    const object = ${ui(slide + ' [data-slide-text-object=' + JSON.stringify('slide:' + id) + ']')}?.getBoundingClientRect();
    if (!page?.width || !object?.width) return;
    return { x: object.left - page.left, y: object.top - page.top, width: object.width, height: object.height,
      slideWidth: page.width, slideHeight: page.height };
  })()`);
  const sameVisualGeometry = async (id, dimensions) => {
    const item = await shape(id);
    const bounds = visualBounds(item);
    return until(async () => {
      const screen = await screenGeometry(id);
      if (!screen) return;
      const horizontal = screen.slideWidth / dimensions.width;
      const vertical = screen.slideHeight / dimensions.height;
      return Math.abs(screen.x - bounds.x * horizontal) <= 1.2
        && Math.abs(screen.y - bounds.y * vertical) <= 1.2
        && Math.abs(screen.width - bounds.width * horizontal) <= 1.2
        && Math.abs(screen.height - bounds.height * vertical) <= 1.2 ? screen : undefined;
    }, 'render the persisted native bounds of object ' + id);
  };
  const onlyParts = (earlier, later, expected) => {
    const before = unzipSync(earlier), after = unzipSync(later);
    assert.deepEqual(Object.keys(before).sort(), Object.keys(after).sort());
    const parts = Object.keys(before).filter(name => !Buffer.from(before[name]).equals(after[name])).sort();
    assert.deepEqual(parts, [...expected].sort());
    return after;
  };
  const saveCold = async (fixture, before, changedParts, artifact) => {
    await saveDocument();
    const bytes = read(fixture);
    const parts = onlyParts(before, bytes, changedParts);
    await reopenSavedOffice(fixture, slide);
    if (artifact) artifactFiles.set(artifact, { fixture, bytes });
    return { bytes, parts };
  };

  await resize(1560, 950);
  const authoredArrangement = read(arrangement);
  await openOffice(arrangement, slide);
  const arrangementSource = await presentation();
  const nativePart = arrangementSource.slides[0].partPath;
  const dimensions = arrangementSource.slideSize;
  const targets = ['Intake gate', 'Process check', 'Release bay'].map(name =>
    arrangementSource.slides[0].elements.find(item => item.name === name));
  const centerTarget = arrangementSource.slides[0].elements.find(item => item.name === 'Archive marker');
  assert.ok(centerTarget && targets.every(Boolean));

  await edit();
  await selectForArrange([centerTarget]);
  await arrange('相对页面水平居中');
  await until(async () => {
    const bounds = (await shape(centerTarget.id)).bounds;
    return Math.abs(bounds.x + bounds.width / 2 - dimensions.width / 2) <= 1;
  }, 'center one native shape against the authored page width');
  await arrange('相对页面垂直居中');
  const centered = await until(async () => {
    const item = await shape(centerTarget.id);
    return Math.abs(item.bounds.y + item.bounds.height / 2 - dimensions.height / 2) <= 1 ? item.bounds : undefined;
  }, 'center one native shape against the authored page height');
  await sameVisualGeometry(centerTarget.id, dimensions);
  await shot('checklist-pptx-centered-live-slide');
  const centeredFile = await saveCold(arrangement, authoredArrangement, [nativePart], 'pptx-18-centered-cold.pptx');
  assert.deepEqual((await shape(centerTarget.id)).bounds, centered);
  await sameVisualGeometry(centerTarget.id, dimensions);
  for (const target of targets) assert.deepEqual((await shape(target.id)).bounds, target.bounds);

  const distributions = [];
  let prior = centeredFile.bytes;
  for (const [label, axis, extent, perpendicular] of [
    ['水平分布', 'x', 'width', 'y'], ['垂直分布', 'y', 'height', 'x'],
  ]) {
    await edit();
    await selectForArrange(targets);
    const before = await Promise.all(targets.map(target => shape(target.id)));
    const ordered = [...before].sort((a, b) => visualBounds(a)[axis] - visualBounds(b)[axis]);
    const originalGeometry = ordered.map(visualBounds);
    const first = originalGeometry[0][axis];
    const last = originalGeometry[2][axis] + originalGeometry[2][extent];
    await arrange(label);
    const result = await until(async () => {
      const shapes = await Promise.all(ordered.map(target => shape(target.id)));
      const boxes = shapes.map(visualBounds);
      const gaps = boxes.slice(1).map((box, at) => box[axis] - boxes[at][axis] - boxes[at][extent]);
      if (gaps.some(gap => gap <= 0) || Math.abs(gaps[0] - gaps[1]) > 2) return;
      assert.ok(Math.abs(boxes[0][axis] - first) <= 1);
      assert.ok(Math.abs(boxes[2][axis] + boxes[2][extent] - last) <= 1);
      assert.deepEqual(shapes.map(item => item.bounds[perpendicular]), ordered.map(item => item.bounds[perpendicular]));
      return { bounds: shapes.map(shape => shape.bounds), gaps, ids: shapes.map(shape => shape.id) };
    }, 'equalize the actual intervals along ' + axis);
    for (const target of targets) await sameVisualGeometry(target.id, dimensions);
    await shot('checklist-pptx-distributed-' + axis);
    const saved = await saveCold(arrangement, prior, [nativePart], 'pptx-18-distributed-' + axis + '-cold.pptx');
    assert.deepEqual(await Promise.all(result.ids.map(async id => (await shape(id)).bounds)), result.bounds);
    for (const target of targets) await sameVisualGeometry(target.id, dimensions);
    prior = saved.bytes;
    distributions.push({ axis, ...result });
  }
  const alignments = [];
  for (const { label, kind, axis, extent, otherAxis, center } of [
    { label: '左对齐', kind: 'align-left', axis: 'x', extent: 'width', otherAxis: 'y', center: false },
    { label: '水平居中', kind: 'align-horizontal-center', axis: 'x', extent: 'width', otherAxis: 'y', center: true },
    { label: '垂直居中', kind: 'align-vertical-center', axis: 'y', extent: 'height', otherAxis: 'x', center: true },
  ]) {
    await edit();
    await selectForArrange(targets);
    const before = await Promise.all(targets.map(target => shape(target.id)));
    const original = before.map(visualBounds);
    const start = Math.min(...original.map(box => box[axis]));
    const end = Math.max(...original.map(box => box[axis] + box[extent]));
    const expected = center ? (start + end) / 2 : start;
    const coordinate = box => box[axis] + (center ? box[extent] / 2 : 0);
    assert.ok(original.some(box => Math.abs(coordinate(box) - expected) > 2));
    await arrange(label);
    const aligned = await until(async () => {
      const items = await Promise.all(targets.map(target => shape(target.id)));
      if (items.some(item => Math.abs(coordinate(visualBounds(item)) - expected) > 1)) return;
      for (const [index, item] of items.entries()) {
        assert.equal(item.bounds[otherAxis], before[index].bounds[otherAxis]);
        assert.equal(item.bounds.width, before[index].bounds.width);
        assert.equal(item.bounds.height, before[index].bounds.height);
        assert.equal(item.rotation, before[index].rotation);
      }
      return items.map(item => item.bounds);
    }, 'align the actual selected objects against their selection ' + kind);
    const live = await Promise.all(targets.map(target => sameVisualGeometry(target.id, dimensions)));
    assert.ok(live.every(box => Math.abs(coordinate(box) - coordinate(live[0])) <= 2));
    await shot('checklist-pptx-' + kind + '-live');
    const saved = await saveCold(arrangement, prior, [nativePart], 'pptx-18-' + kind + '-cold.pptx');
    assert.deepEqual(await Promise.all(targets.map(async target => (await shape(target.id)).bounds)), aligned);
    const cold = await Promise.all(targets.map(target => sameVisualGeometry(target.id, dimensions)));
    assert.ok(cold.every(box => Math.abs(coordinate(box) - coordinate(cold[0])) <= 2));
    assert.deepEqual((await shape(centerTarget.id)).bounds, centered);
    await shot('checklist-pptx-' + kind + '-cold');
    prior = saved.bytes;
    alignments.push({ kind, axis, expected, targets: targets.map(target => target.id), native: aligned,
      live: live.map(coordinate), cold: cold.map(coordinate) });
  }
  await toggleMax(false);

  const authoredGuides = read(guidance);
  await openOffice(guidance, slide);
  const originalView = (await presentation()).viewProperties;
  assert.deepEqual(originalView.gridSpacing, { width: 914400, height: 457200 });
  await edit();
  await tab('视图');
  const grid = slide + ' .office-slide-grid';
  await until(() => evaluate(ui(grid) + ' && getComputedStyle(' + ui(grid) + ').display === "none"'), 'begin with a hidden temporary grid');
  await clickTool('网格');
  const gridSize = await until(() => evaluate(`(() => {
    const grid = ${ui(grid)};
    if (getComputedStyle(grid).display !== 'block') return;
    return grid.style.backgroundSize.split(' ').map(parseFloat);
  })()`), 'measure independent native grid spacings on the rendered canvas');
  assert.ok(Math.abs(gridSize[0] - 7.5) < .001 && Math.abs(gridSize[1] - 20 / 3) < .001);
  assert.equal((await documentStatus()).dirty, false);
  assert.deepEqual(read(guidance), authoredGuides);
  await shot('checklist-pptx-grid-authored-spacing');
  await clickTool('网格');
  await until(() => evaluate('getComputedStyle(' + ui(grid) + ').display === "none"'), 'remove the slide grid again');
  assert.equal((await documentStatus()).dirty, false);

  await clickTool('设置参考线位置');
  await click(menu('垂直 · 144 pt'), 'edit the exact authored vertical guide');
  const form = '.form-popover form';
  const guideInput = form + ' input[aria-label="位置（pt）"]';
  await until(() => visible(guideInput), 'show the native guide position field');
  assert.equal(await evaluate(ui(guideInput) + '.value'), '144');
  await evaluate(ui(guideInput) + '.value = "168"; ' + ui(form) + '.requestSubmit()');
  await waitForForm();
  await until(() => evaluate(ui(guide('vertical')) + '?.style.left === "17.5%"'), 'display the updated vertical guide on the paper');
  assert.deepEqual(read(guidance), authoredGuides);
  const guideSaved = await saveCold(guidance, authoredGuides, ['ppt/viewProps.xml'], 'pptx-10-guide-position-cold.pptx');
  const viewXml = Buffer.from(guideSaved.parts['ppt/viewProps.xml']).toString();
  assert.match(viewXml, /<p:guide orient="vert" pos="1344"\s*\/>/u);
  assert.match(viewXml, /<p:guide orient="horz" pos="769"\s*\/>/u);
  assert.deepEqual((await presentation()).viewProperties, { ...originalView,
    guides: [{ orientation: 'vertical', position: 2133600 }, originalView.guides[1]] });
  await edit();
  await fitPage();
  await until(() => evaluate(ui(guide('vertical')) + '?.style.left === "17.5%"'), 'paint the same native guide in the cold editor');
  const guideBeforeDrag = (await shape('5')).bounds;
  const guideCoordinate = 2133600;
  const guideWidth = (await presentation()).slideSize.width;
  async function dragToGuide(bias) {
    const point = await mousePoint(drawing('5'));
    const calibration = await evaluate(`(() => {
      const page = ${ui(slide)}.getBoundingClientRect();
      const box = ${ui(drawing('5'))}.getBoundingClientRect();
      return { left: box.left - page.left, width: page.width };
    })()`);
    const end = { x: point.x + guideCoordinate / guideWidth * calibration.width - calibration.left + bias, y: point.y };
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...point, button: 'left', buttons: 1, clickCount: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseMoved', x: (point.x + end.x) / 2, y: point.y, buttons: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...end, buttons: 1 });
    const translated = await evaluate(ui(drawing('5')) + '?.style.translate');
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...end, button: 'left', clickCount: 1 });
    return { point, end, translated, ...calibration };
  }
  await sameVisualGeometry('5', (await presentation()).slideSize);
  await dragToGuide(11);
  const unsnapped = await until(async () => {
    const box = (await shape('5')).bounds;
    return box.x !== guideBeforeDrag.x ? box : undefined;
  }, 'drag outside the snap tolerance without pinning the object');
  assert.ok(unsnapped.x > guideCoordinate + 60000);
  await sameVisualGeometry('5', (await presentation()).slideSize);
  const drag = await dragToGuide(3);
  try {
    await until(async () => (await shape('5')).bounds.x === guideCoordinate, 'snap a nearby unrotated left edge to the line');
  } catch (cause) {
    throw new Error(JSON.stringify({ drag, unsnapped, current: (await shape('5')).bounds }), { cause });
  }
  const snapped = (await shape('5')).bounds;
  assert.deepEqual(snapped, { ...guideBeforeDrag, x: guideCoordinate });
  await shot('checklist-pptx-guide-native-snapped-edge');
  const guideDragged = await saveCold(guidance, guideSaved.bytes, ['ppt/slides/slide1.xml'], 'pptx-10-guide-snapped-cold.pptx');
  assert.deepEqual((await shape('5')).bounds, snapped);
  assert.match(Buffer.from(guideDragged.parts['ppt/slides/slide1.xml']).toString(), /<a:off x="2133600" y="1965960"\s*\/>/u);

  await edit();
  await fitPage();
  await click(drawing('5'), 'select the same shape before rotating it');
  await tab('对象格式');
  await clickTool('旋转');
  const angle = form + ' input[aria-label="角度"]';
  await until(() => visible(angle), 'show the actual native rotation input');
  await evaluate(ui(angle) + '.value = "28"; ' + ui(form) + '.requestSubmit()');
  await waitForForm();
  const rotatedBefore = await until(async () => {
    const item = await shape('5');
    return item.rotation === 28 ? item : undefined;
  }, 'commit native rotation before moving');
  await sameVisualGeometry('5', (await presentation()).slideSize);
  const rotatedDrag = await dragToGuide(5);
  let rotated;
  try {
    rotated = await until(async () => {
      const item = await shape('5');
      return item.bounds.x !== rotatedBefore.bounds.x ? item : undefined;
    }, 'commit native movement of the rotated shape');
    assert.ok(Math.abs(visualBounds(rotated).x - guideCoordinate) <= 1);
  } catch (cause) {
    const current = await shape('5');
    throw new Error(JSON.stringify({ drag: rotatedDrag, expectedEdge: guideCoordinate, actualEdge: visualBounds(current).x,
      before: rotatedBefore.bounds, after: current.bounds }), { cause });
  }
  assert.equal(rotated.rotation, rotatedBefore.rotation);
  assert.deepEqual({ ...rotated.bounds, x: rotatedBefore.bounds.x }, rotatedBefore.bounds);
  const rotatedScreen = await sameVisualGeometry('5', (await presentation()).slideSize);
  const visibleGuide = await evaluate(`(() => {
    const paper = ${ui(slide)}.getBoundingClientRect();
    const line = ${ui(guide('vertical'))}.getBoundingClientRect();
    return line.left - paper.left;
  })()`);
  assert.ok(Math.abs(rotatedScreen.x - visibleGuide) < 1.2);
  await shot('checklist-pptx-guide-rotated-snapped-edge');
  await saveCold(guidance, guideDragged.bytes, ['ppt/slides/slide1.xml'], 'pptx-10-guide-rotated-cold.pptx');
  assert.deepEqual((await shape('5')).bounds, rotated.bounds);
  assert.equal((await shape('5')).rotation, 28);
  await sameVisualGeometry('5', (await presentation()).slideSize);
  await toggleMax(false);

  const authoredRuler = read(measuring);
  await openOffice(measuring, slide);
  const rulerDeck = await presentation();
  const target = name => rulerDeck.slides[0].elements.find(item => item.name === name);
  const trigger = target('Transfer trigger');
  const destination = target('Transfer destination');
  await edit();
  await fitPage();
  await click(drawing(trigger.id), 'select the native trigger object for measurement');
  await tab('视图');
  await clickTool('标尺');
  async function verifyRulers(item) {
    const expected = visualBounds(item);
    return until(async () => {
      const measurement = await evaluate(`(() => {
        const page = ${ui(slide)}?.getBoundingClientRect();
        const object = ${ui(drawing(item.id))}?.getBoundingClientRect();
        const xTrack = ${ui('.office-slide-ruler-x:not([hidden])')};
        const yTrack = ${ui('.office-slide-ruler-y:not([hidden])')};
        if (!page || !object || !xTrack?.clientWidth || !yTrack?.clientHeight) return;
        return [
          [xTrack, 'left', 'right', 'width'], [yTrack, 'top', 'bottom', 'height'],
        ].map(([track, lead, trail, size]) => {
          const frame = track.getBoundingClientRect();
          const numbered = Array.from(track.querySelectorAll('[data-ruler-inches]'), tick =>
            ({ inches: Number(tick.dataset.rulerInches), pixel: frame[lead] + parseFloat(tick.style[lead]) }));
          const markers = Array.from(track.querySelectorAll('[data-ruler-object-inches]'), mark =>
            ({ inches: Number(mark.dataset.rulerObjectInches), pixel: frame[lead] + parseFloat(mark.style[lead]) }));
          return { origin: page[lead], length: page[size], window: [frame[lead], frame[trail]],
            edges: [object[lead], object[trail]], numbered, markers };
        });
      })()`);
      if (!measurement) return;
      for (const [index, data] of measurement.entries()) {
        const length = index ? rulerDeck.slideSize.height : rulerDeck.slideSize.width;
        const first = (index ? expected.y : expected.x) / emuPerInch;
        const last = first + (index ? expected.height : expected.width) / emuPerInch;
        const pixelsPerInch = data.length * emuPerInch / length;
        if (data.numbered.length < 2 || data.numbered.some(mark => Math.abs(mark.pixel - data.origin - mark.inches * pixelsPerInch) > .1)) return;
        const visibleEdges = data.edges.map((pixel, index) => ({ pixel, inches: index === 0 ? first : last }))
          .filter(edge => edge.pixel > data.window[0] + 1 && edge.pixel < data.window[1] - 1);
        if (!visibleEdges.length || data.markers.length !== visibleEdges.length) return;
        if (visibleEdges.some((edge, at) => Math.abs(edge.pixel - data.markers[at].pixel) > .1
          || Math.abs(edge.inches - data.markers[at].inches) > .0007)) return;
      }
      return measurement;
    }, 'align numeric inch ticks and visible object edges with the actual slide geometry');
  }
  const initialRulers = await verifyRulers(trigger);
  await setZoom(77);
  const fractionalRulers = await verifyRulers(trigger);
  await setZoom(185);
  await evaluate(ui(drawing(trigger.id)) + '.scrollIntoView({block:"center",inline:"center"})');
  const scrollPosition = () => evaluate('[' + ui(viewport) + '.scrollLeft, ' + ui(viewport) + '.scrollTop]');
  const beforeScroll = await scrollPosition();
  const pointer = await evaluate(`(() => {
    const box = ${ui(viewport)}.getBoundingClientRect();
    return { x: box.left + box.width / 2, y: box.top + box.height / 2 };
  })()`);
  await call('Input.dispatchMouseEvent', { type: 'mouseWheel', ...pointer, deltaX: 45, deltaY: -45 });
  const afterScroll = await until(async () => {
    const actual = await scrollPosition();
    return actual.every((value, axis) => Math.abs(value - beforeScroll[axis]) > 12) ? actual : undefined;
  }, 'actually scroll the zoomed slide within its viewport');
  const scrolledRulers = await verifyRulers(trigger);
  await shot('checklist-pptx-ruler-subpixel-scrolled');
  await fitPage();
  await click(drawing(destination.id), 'select a distinct object and move both ruler markers');
  const changedSelectionRulers = await verifyRulers(destination);
  await clickTool('标尺');
  await until(() => evaluate('!document.querySelector(".office-slide-ruler-x:not([hidden]),.office-slide-ruler-y:not([hidden])")'), 'hide both rulers');
  assert.equal((await documentStatus()).dirty, false);
  assert.deepEqual(read(measuring), authoredRuler);
  await toggleMax(false);

  const { createPptxDocumentSession } = await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')).href);
  const unchanged = [
    { fixture: arrangement, bytes: authoredArrangement },
    { fixture: guidance, bytes: authoredGuides },
    { fixture: measuring, bytes: authoredRuler },
  ];
  for (const { fixture, bytes } of [...unchanged, ...artifactFiles.values()]) {
    const standalone = createPptxDocumentSession(join(project, fixture), bytes);
    try { assert.equal((await standalone.validateSchema({})).invalidParts, 0); }
    finally { standalone.close(); }
  }
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    for (const [name, { bytes }] of artifactFiles) writeFileSync(join(savedChecklistSamples, name), bytes);
    writeFileSync(join(savedChecklistSamples, 'canvas-position-proof.json'), JSON.stringify({
      centered, distributions, alignments, gridSize, guideBeforeDrag, unsnapped, snapped, rotated: { bounds: rotated.bounds, rotation: rotated.rotation },
      ruler: { initialRulers, fractionalRulers, beforeScroll, afterScroll, scrolledRulers, changedSelectionRulers },
    }, null, 2) + '\n');
  }
  passed('PPTX-E110', 'PPTX-E111', 'PPTX-E112', 'PPTX-E113', 'PPTX-E114', 'PPTX-E115', 'PPTX-E116', 'PPTX-E117', 'PPTX-E118');
}
