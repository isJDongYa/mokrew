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
import { basename, join } from 'node:path';
import { unzipSync } from 'fflate';
import { pptxGuideDesktopDriver } from './check-pptx-slide-guides-desktop.mjs';
import { applyLiveWorkbenchTheme } from './check-pptx-visual-theme-desktop.mjs';

const mixed = 'pptx-19-object-clipboard-and-trigger.pptx';
const lines = 'pptx-mokrew-20261211-connector-site-eligibility.pptx';
const nested = 'pptx-85-nested-connected-drawing-groups.pptx';
const shear = 'regressions/group-transforms/pptx-18-non-uniform-group-shear.pptx';
export const pptxSelectionTransformFixtures = [mixed, lines, nested, shear];

const page = index => '.document-body .slide-surface[data-document-page="' + index + '"]:not([hidden])';
const shape = (index, id) => page(index) + ' [data-slide-shape="' + id + '"]';
const frame = index => page(index) + ' > .office-slide-selection-frame';
const handle = (index, direction) => frame(index) + (direction ? ' [data-direction="' + direction + '"]' : ' .office-slide-rotate-handle');
const readout = '.office-slide-gesture-readout';
const stage = '.office-slideshow[open] .office-slideshow-viewport .slide-surface';
const button = label => 'button[aria-label=' + JSON.stringify(label) + ']';
const native = model => ({
  id: model.id, bounds: model.bounds, rotation: model.rotation ?? 0, flipX: Boolean(model.flipHorizontal), flipY: Boolean(model.flipVertical),
  childBounds: model.childBounds, children: model.children?.map(native), start: model.startConnection, end: model.endConnection,
});
const center = bounds => ({ x: bounds.x + bounds.width / 2, y: bounds.y + bounds.height / 2 });
function findDrawing(elements, id) {
  for (const item of elements) {
    if (item.id === id) return item;
    const child = item.children && findDrawing(item.children, id);
    if (child) return child;
  }
}

function expectedPoint(point, pivot, angle) {
  const cos = Math.cos(angle), sin = Math.sin(angle);
  return { x: pivot.x + (point.x - pivot.x) * cos - (point.y - pivot.y) * sin,
    y: pivot.y + (point.x - pivot.x) * sin + (point.y - pivot.y) * cos };
}
function near(actual, expected, error = 3) {
  assert.ok(Math.abs(actual - expected) <= error, JSON.stringify({ actual, expected, error }));
}
function sameWithin(before, after, tolerance) {
  assert.equal(before.length, after.length);
  before.forEach((value, index) => near(after[index], value, tolerance));
}

export async function checkPptxSelectionTransformDesktop(context) {
  const { evaluate, hit, mousePoint, openOffice, passed, project, reopenSavedOffice, resize, saveDocument, savedChecklistSamples,
    shot, toggleMax, ui, until } = context;
  const { box, cancel, deck, history, mouse, nextFrame, present, status, wait } = pptxGuideDesktopDriver(context);
  const archive = name => unzipSync(readFileSync(join(project, name)));
  const slides = () => deck().then(deck => deck.slides);
  const model = (index, id) => slides().then(slides => findDrawing(slides[index - 1].elements, id));
  const state = (index, ids) => slides().then(slides => ids.map(id => native(findDrawing(slides[index - 1].elements, id))));
  const revision = async () => {
    const { revision, cursor } = await status();
    return { revision, cursor };
  };
  const painted = async index => {
    const { revision } = await status();
    await until(() => evaluate(ui(page(index)) + '?.dataset.documentRevision === ' + JSON.stringify(String(revision))),
      'paint current native revision on slide ' + index);
    await nextFrame();
  };
  const show = async index => {
    await hit('select slide ' + index, '.office-nav [data-slide-number="' + index + '"]');
    await painted(index);
  };
  const edit = async index => {
    if (await evaluate('Boolean(' + ui(button('编辑') + '.document-mode') + ')')) {
      await hit('enter the presentation editor', button('编辑') + '.document-mode');
    }
    await wait(button('只读') + '.document-mode:not([aria-busy])', 'finish opening the editable native projection');
    await show(index);
    await hit('fit the whole paper', '.slide-status-tools ' + button('适应整页'));
    await nextFrame();
  };
  const open = async (name, index) => {
    await openOffice(name, '.slide-surface:not([hidden])');
    await edit(index);
  };
  const selected = index => evaluate(`[...${ui(page(index))}.querySelectorAll('.office-active-object[data-slide-shape]')].map(
    node => node.dataset.slideShape).sort()`);
  async function pick(index, id, modifiers = 0) {
    const point = await until(() => evaluate(`(() => {
      const node = ${ui(shape(index, id))};
      if (!node) return;
      const accepts = ({ x, y }) => {
        const at = document.elementFromPoint(x,y);
        return at?.closest('[data-slide-shape]') === node && !at.closest('button,input,a,textarea,[data-slide-text-offset]');
      };
      const art = node.querySelector(':scope > svg.office-slide-geometry > path');
      if (node.classList.contains('office-slide-vector-shape') && art?.getScreenCTM()) {
        const length = art.getTotalLength();
        for (const at of [.45, .27, .64, .81]) {
          const { x, y } = art.getPointAtLength(length * at).matrixTransform(art.getScreenCTM());
          if (accepts({ x, y })) return { x, y };
        }
      }
      const { left, top, width, height } = node.getBoundingClientRect();
      for (const yFraction of [.27,.53,.8,.13]) for (const xFraction of [.24,.41,.69,.15,.83]) {
        const x = left + width * xFraction, y = top + height * yFraction;
        if (accepts({ x, y })) return { x, y };
      }
    })()`), 'hit the painted drawing ' + id);
    await mouse('mousePressed', point, modifiers);
    await mouse('mouseReleased', point, modifiers);
  }
  const select = async (index, ids) => {
    for (const [i,id] of ids.entries()) await pick(index, id, i ? 8 : 0);
    await until(async () => JSON.stringify(await selected(index)) === JSON.stringify([...ids].sort()), 'show the selection from canvas clicks');
    await wait(frame(index), 'show the shared drawing frame');
  };
  const geometry = (index, ids) => evaluate(`(() => {
    return ${JSON.stringify(ids)}.flatMap(id => {
      const bounds = ${ui(page(index))}.querySelector('[data-slide-shape="' + id + '"]').getBoundingClientRect();
      return [bounds.left,bounds.top,bounds.width,bounds.height];
    });
  })()`);
  const lineEnds = selector => evaluate(`(() => {
    const path = ${ui(selector)};
    const matrix = path.getScreenCTM();
    return [0,path.getTotalLength()].flatMap(length => {
      const point = path.getPointAtLength(length).matrixTransform(matrix);
      return [point.x,point.y];
    });
  })()`);
  const visual = async (surface, prefix, ids) => {
    const canvas = await box(surface);
    return evaluate(`(() => {
      const canvas = ${JSON.stringify(canvas)};
      const surface = ${ui(surface)};
      return ${JSON.stringify(ids)}.map(id => {
        const node = surface.querySelector('[' + ${JSON.stringify(prefix)} + '="' + id + '"]');
        const { left, top, width, height } = node.getBoundingClientRect();
        return [ (left + width / 2 - canvas.left) / canvas.width, (top + height / 2 - canvas.top) / canvas.height,
          width / canvas.width, height / canvas.height ];
      });
    })()`);
  };
  async function moveHandle(index, direction, target, onPreview, options = {}) {
    const grip = handle(index, direction);
    const anchor = await mousePoint(grip);
    const destination = target(anchor);
    const modifiers = options.modifiers ?? 0;
    await mouse('mousePressed', anchor, modifiers);
    for (const step of [.28,.61,1]) {
      await mouse('mouseMoved', { x:anchor.x+(destination.x-anchor.x)*step, y:anchor.y+(destination.y-anchor.y)*step }, modifiers);
    }
    await wait(readout, 'show the live selection transform');
    await nextFrame();
    await onPreview();
    if (options.cancel) await cancel();
    await mouse('mouseReleased', destination, modifiers);
    await until(() => evaluate('!' + ui(readout)), 'remove the transform readout on release');
  }
  const roundTrip = async (name, index, beforeArchive, ids, expected, artifact, stageIds = ids) => {
    const slideBefore = (await slides())[index - 1];
    const editVisual = (await visual(page(index), 'data-slide-shape', stageIds)).flat();
    const source = join(project, name);
    await saveDocument();
    const saved = archive(name);
    assert.deepEqual(Object.keys(saved).sort(), Object.keys(beforeArchive).sort());
    assert.deepEqual(Object.keys(saved).filter(part => Buffer.compare(saved[part], beforeArchive[part]) !== 0), [slideBefore.partPath]);
    if (savedChecklistSamples) copyFileSync(source, join(savedChecklistSamples, artifact));
    await reopenSavedOffice(name, '.slide-surface:not([hidden])');
    await edit(index);
    assert.deepEqual(await state(index, ids), expected);
    const slideAfter = (await slides())[index - 1];
    assert.equal(slideAfter.layout.partPath, slideBefore.layout.partPath);
    assert.deepEqual(slideAfter.elements.map(item => item.id), slideBefore.elements.map(item => item.id));
    await present();
    await wait(stage + ' [data-presentation-shape="' + stageIds[0] + '"]', 'paint the saved drawings in the real show');
    assert.equal(await evaluate(`Boolean(${ui(stage)}.querySelector('.office-slide-selection-frame'))`), false);
    const showVisual = (await visual(stage, 'data-presentation-shape', stageIds)).flat();
    sameWithin(editVisual, showVisual, .0015);
    await shot(artifact.replace('.pptx','-show'));
    await cancel();
    await until(() => evaluate('!' + ui(stage)), 'finish closing the actual show');
    await toggleMax(false);
    return { editVisual, showVisual };
  };

  await resize(1710,1050);
  await applyLiveWorkbenchTheme(context, 'dark');
  await open(mixed, 1);
  const input = archive(mixed);
  const ids = ['4','5','9','8'];
  const boxIds = ids.slice(0,3);
  const before = await state(1, ids);
  const originalText = (await model(1,'4')).textBody;
  const originalImage = await model(1,'9');
  await select(1, ['4','8']);
  assert.match(await evaluate(ui(handle(1,'se')) + '.disabled && ' + ui(handle(1,'se')) + '.title'), /连接线所连接的对象/u);
  await select(1, ids);
  const scaleBox = await box(frame(1));
  assert.equal(await evaluate(ui(handle(1,'e')) + '.disabled'), true);
  assert.match(await evaluate(ui(handle(1,'e')) + '.title'), /保持比例/u);
  assert.equal(await evaluate(ui(handle(1,'se')) + '.disabled'), false);
  const statusBefore = await revision();
  const baseline = await geometry(1, boxIds);
  const following = page(1) + ' .office-slide-connector-preview > g > path';
  const renderedLine = shape(1,'8') + ' > svg.office-slide-geometry > path';
  let review;
  let connectorDraft;
  await moveHandle(1, 'se', at => ({ x:at.x-scaleBox.width*.23, y:at.y-scaleBox.height*.23 }), async () => {
    const live = await box(frame(1));
    near(live.left, scaleBox.left, .75);
    near(live.top, scaleBox.top, .75);
    assert.ok(live.width < scaleBox.width * .81 && live.height < scaleBox.height * .81);
    assert.deepEqual(await revision(), statusBefore);
    assert.deepEqual(await state(1, ids), before);
    await wait(following, 'repaint both attachments on the selected connector');
    connectorDraft = await lineEnds(following);
    await shot('pptx-045-proportional-picture-and-text-preview');
    review = await geometry(1, boxIds);
  }, { cancel: true });
  sameWithin(baseline, await geometry(1, boxIds), .65);
  assert.deepEqual(await revision(), statusBefore);
  await moveHandle(1, 'se', at => ({ x:at.x-scaleBox.width*.23, y:at.y-scaleBox.height*.23 }), async () => {
    assert.deepEqual(await revision(), statusBefore);
    sameWithin(review, await geometry(1, boxIds), .65);
  });
  await until(async () => (await revision()).cursor === statusBefore.cursor+1, 'resize both drawings in one native transaction');
  await painted(1);
  const scaled = await state(1, ids);
  const ratio = scaled[0].bounds.width / before[0].bounds.width;
  const pivot = { x: Math.min(...before.map(item => item.bounds.x)), y: Math.min(...before.map(item => item.bounds.y)) };
  near(ratio, .77, .004);
  for (const [i,{ bounds }] of scaled.slice(0,3).entries()) {
    near(bounds.width, before[i].bounds.width * ratio);
    near(bounds.height, before[i].bounds.height * ratio);
    near(bounds.x, pivot.x + (before[i].bounds.x-pivot.x) * ratio);
    near(bounds.y, pivot.y + (before[i].bounds.y-pivot.y) * ratio);
  }
  sameWithin(review, await geometry(1, boxIds), .75);
  sameWithin(connectorDraft, await lineEnds(renderedLine), .75);
  assert.deepEqual([scaled[3].start,scaled[3].end],[before[3].start,before[3].end]);
  assert.deepEqual((await model(1,'4')).textBody, originalText);
  const resizedImage = await model(1,'9');
  for (const key of ['resourceId','crop','picture']) assert.deepEqual(resizedImage[key], originalImage[key]);
  await history('撤销');
  await painted(1);
  assert.deepEqual(await state(1, ids), before);
  await history('重做');
  await painted(1);
  assert.deepEqual(await state(1, ids), scaled);
  const mixedShow = await roundTrip(mixed, 1, input, ids, scaled, 'pptx-045-mixed-size-reopened.pptx');

  await open(lines, 1);
  const lineInput = archive(lines);
  const lineIds = ['4','6'];
  await select(1,lineIds);
  const startLine = await state(1,lineIds);
  const lineCursor = await revision();
  const lineFrame = await box(frame(1));
  assert.equal(await evaluate(ui(handle(1,'e')) + '.disabled'), false);
  let linePreview;
  await moveHandle(1,'e', at => ({ x:at.x-lineFrame.width*.19, y:at.y+22 }),async () => {
    const live = await box(frame(1));
    near(live.left,lineFrame.left,.75);
    near(live.top,lineFrame.top,.75);
    near(live.height,lineFrame.height,.75);
    assert.deepEqual(await revision(),lineCursor);
    linePreview = await geometry(1,lineIds);
    await shot('pptx-045-line-and-shape-one-axis-preview');
  });
  await until(async () => (await revision()).cursor===lineCursor.cursor+1,'commit one-axis sizing for the drawing and free connector');
  await painted(1);
  const sizedLine = await state(1,lineIds);
  const xScale = sizedLine[0].bounds.width / startLine[0].bounds.width;
  near(xScale,.81,.004);
  near(sizedLine[1].bounds.width,startLine[1].bounds.width*xScale);
  for (const [i,{bounds}] of sizedLine.entries()) {
    assert.equal(bounds.y,startLine[i].bounds.y);
    assert.equal(bounds.height,startLine[i].bounds.height);
    near(bounds.x,startLine[1].bounds.x+(startLine[i].bounds.x-startLine[1].bounds.x)*xScale);
  }
  sameWithin(linePreview, await geometry(1,lineIds), .75);
  await history('撤销');
  await painted(1);
  assert.deepEqual(await state(1,lineIds),startLine);
  await history('重做');
  await painted(1);
  assert.deepEqual(await state(1,lineIds),sizedLine);
  const lineShow = await roundTrip(lines,1,lineInput,lineIds,sizedLine,'pptx-045-free-line-resized-reopened.pptx');

  await applyLiveWorkbenchTheme(context, 'light');
  await open(nested,3);
  const nestedInput = archive(nested);
  const roots = ['79','75'];
  await pick(3,'71');
  await pick(3,'75',8);
  await pick(3,'71',9);
  await until(async () => JSON.stringify(await selected(3))==='["71","75","79"]','select a group, its child and a peer with physical modifiers');
  const original = await state(3,roots);
  const rotationCursor = await revision();
  const env = await box(frame(3)), paper = await box(page(3));
  const { slideSize } = await deck();
  const toScreen = point => ({ x:paper.left+point.x/slideSize.width*paper.width, y:paper.top+point.y/slideSize.height*paper.height });
  const toNative = point => ({ x:(point.x-paper.left)/paper.width*slideSize.width, y:(point.y-paper.top)/paper.height*slideSize.height });
  const pivotModel = {
    x:(Math.min(...original.map(item=>item.bounds.x))+Math.max(...original.map(item=>item.bounds.x+item.bounds.width)))/2,
    y:(Math.min(...original.map(item=>item.bounds.y))+Math.max(...original.map(item=>item.bounds.y+item.bounds.height)))/2,
  };
  const target = at => toScreen(expectedPoint(toNative(at), pivotModel, Math.PI/4));
  near(env.left+env.width/2,toScreen(pivotModel).x,.65);
  near(env.top+env.height/2,toScreen(pivotModel).y,.65);
  let rotationPreview;
  await moveHandle(3,undefined,target,async () => {
    assert.equal(await evaluate(ui(readout) + '.textContent'),'45°');
    assert.notEqual(await evaluate('getComputedStyle(' + ui(frame(3)) + ').transform'), 'none');
    assert.deepEqual(await revision(),rotationCursor);
    assert.deepEqual(await state(3,roots),original);
    rotationPreview = await geometry(3,[...roots,'71','73','77']);
    await shot('pptx-046-rotated-frame-and-nested-drawings');
  },{modifiers:8});
  await until(async () => (await revision()).cursor===rotationCursor.cursor+1,'rotate only the selected roots once');
  await painted(3);
  const rotated = await state(3,roots);
  for (const [i,{bounds,rotation}] of rotated.entries()) {
    const expected = expectedPoint(center(original[i].bounds),pivotModel,Math.PI/4);
    near(center(bounds).x,expected.x,1);
    near(center(bounds).y,expected.y,1);
    assert.equal(rotation,45);
    assert.equal(bounds.width,original[i].bounds.width);
    assert.equal(bounds.height,original[i].bounds.height);
  }
  assert.deepEqual(rotated[0].children.slice(0,2),original[0].children.slice(0,2));
  assert.deepEqual(rotated[0].children[2].start,original[0].children[2].start);
  assert.deepEqual(rotated[0].children[2].end,original[0].children[2].end);
  sameWithin(rotationPreview.slice(0,16),await geometry(3,[...roots,'71','73']),.75);
  near((await box(frame(3))).x,Math.min(...await evaluate(`[${ui(shape(3,'79'))}.getBoundingClientRect().left,${ui(shape(3,'75'))}.getBoundingClientRect().left]`)),.75);
  await history('撤销');
  await painted(3);
  assert.deepEqual(await state(3,roots),original);
  await history('重做');
  await painted(3);
  assert.deepEqual(await state(3,roots),rotated);
  const nestedShow = await roundTrip(nested,3,nestedInput,roots,rotated,
    'pptx-046-nested-selection-rotation-reopened.pptx',[...roots,'71','73','77']);

  await open(basename(shear),2);
  const shearInput = archive(basename(shear));
  await pick(2,'4',1);
  await pick(2,'5',9);
  await until(async () => JSON.stringify(await selected(2))==='["4","5"]','select two actual members inside the non-uniform group');
  const shearStatus = await revision();
  const disabledRotation = await evaluate(ui(handle(2)) + '.disabled && ' + ui(handle(2)) + '.title');
  const disabledSide = await evaluate(ui(handle(2,'e')) + '.disabled && ' + ui(handle(2,'e')) + '.title');
  assert.match(disabledRotation,/非等比.*斜切/u);
  assert.match(disabledSide,/旋转对象.*角柄/u);
  assert.equal(await evaluate(ui(handle(2,'se')) + '.disabled'),false);
  const shearFrame = await box(frame(2));
  const shearIds = ['4','5'];
  const shearBase = await state(2,shearIds);
  const parentBefore = await model(2,'7');
  let nestedSizeDraft;
  const sizeTarget = at => ({x:at.x-shearFrame.width*.18,y:at.y-shearFrame.height*.18});
  await moveHandle(2,'se',sizeTarget,async () => {
    const current = await box(frame(2));
    near(current.left,shearFrame.left,.75);
    near(current.top,shearFrame.top,.75);
    assert.ok(current.width < shearFrame.width*.85);
    assert.deepEqual(await revision(),shearStatus);
    nestedSizeDraft = await geometry(2,shearIds);
    await shot('pptx-045-046-nested-scale-policy');
  },{cancel:true});
  assert.deepEqual(await revision(),shearStatus);
  await moveHandle(2,'se',sizeTarget,async () => {
    sameWithin(nestedSizeDraft,await geometry(2,shearIds),.65);
    assert.deepEqual(await revision(),shearStatus);
  });
  await until(async () => (await revision()).cursor===shearStatus.cursor+1, 'commit proportional sizing in native group coordinates');
  await painted(2);
  const nestedSize = await state(2,shearIds);
  for (const [i,{bounds,rotation}] of nestedSize.entries()) {
    near(bounds.width / shearBase[i].bounds.width,.82,.005);
    near(bounds.height / shearBase[i].bounds.height,.82,.005);
    assert.equal(rotation,shearBase[i].rotation);
  }
  const parentAfter = await model(2,'7');
  assert.deepEqual([parentAfter.bounds,parentAfter.childBounds,parentAfter.rotation,parentAfter.flipHorizontal],
    [parentBefore.bounds,parentBefore.childBounds,parentBefore.rotation,parentBefore.flipHorizontal]);
  sameWithin(nestedSizeDraft,await geometry(2,shearIds),.75);
  await history('撤销');
  await painted(2);
  assert.deepEqual(await state(2,shearIds),shearBase);
  await history('重做');
  await painted(2);
  assert.deepEqual(await state(2,shearIds),nestedSize);
  const shearShow = await roundTrip(basename(shear),2,shearInput,shearIds,nestedSize,
    'pptx-045-sheared-parent-proportional-size-reopened.pptx');
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples,'pptx-selection-transform-proof.json'),JSON.stringify({
    mixed:{before,scaled,ratio,pivot,mixedShow,connectorDraft}, line:{startLine,sizedLine,xScale,lineShow},
    rotation:{original,rotated,pivotModel,nestedShow},
    constrainedSize:{disabledSide,disabledRotation,shearBase,nestedSize,shearShow},
  },null,2));
  passed('PPTX-045 PPTX-046 PPTX-UI-036');
}
