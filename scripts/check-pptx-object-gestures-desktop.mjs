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
import { selectSlideText, slideTextEditor } from './check-pptx-text-input.mjs';
import { applyLiveWorkbenchTheme } from './check-pptx-visual-theme-desktop.mjs';

const connected = 'pptx-19-object-clipboard-and-trigger.pptx';
const shear = 'regressions/group-transforms/pptx-18-non-uniform-group-shear.pptx';
const geometry = 'pptx-18-canvas-geometry-and-groups.pptx';
export const pptxDragCopyFixtures = [connected, shear];
export const pptxKeyboardNudgeFixtures = [geometry];

const page = index => '.document-body .slide-surface[data-document-page="' + index + '"]:not([hidden])';
const shape = (index, id) => page(index) + ' [data-slide-shape=' + JSON.stringify(id) + ']';
const stage = '.office-slideshow[open] .office-slideshow-viewport .slide-surface';
const staged = id => stage + ' [data-presentation-shape=' + JSON.stringify(id) + ']';
const button = name => 'button[aria-label=' + JSON.stringify(name) + ']';
const readout = '.office-slide-gesture-readout';
const zoom = '.slide-status-tools .slide-zoom-controls input[data-zoom]';
const unit = 12_700;

function near(actual, expected, error = .8) {
  assert.ok(Math.abs(actual - expected) <= error, JSON.stringify({ actual, expected, error }));
}
const selectedShapes = items => items.map(item => item.id);
const positionKey = ({ left, top, width, height }) => [left, top, width, height];

export function gestures(context) {
  const { call, evaluate, hit, openOffice, project, reopenSavedOffice, saveDocument, savedChecklistSamples, shot, ui, until } = context;
  const driver = pptxGuideDesktopDriver(context);
  const { box, deck, status, wait, mouse, nextFrame, tab, tool, cancel } = driver;
  const revision = async () => {
    const { revision, cursor } = await status();
    return { revision, cursor };
  };
  const settled = async index => {
    const current = await revision();
    await until(() => evaluate(`${ui(page(index))}?.dataset.documentRevision === ${JSON.stringify(String(current.revision))}`),
      'paint the current document revision');
    return current;
  };
  async function edit(index) {
    if (await evaluate('Boolean(' + ui(button('编辑') + '.document-mode') + ')')) {
      await hit('enter the native PPTX edit mode', button('编辑') + '.document-mode');
    }
    await wait(button('只读') + '.document-mode:not([aria-busy])', 'finish resolving document edit permissions');
    await hit('show the intended page from navigation', '.office-nav [data-slide-number="' + index + '"]');
    await settled(index);
    await hit('fit the page after opening the file tree entry', '.slide-status-tools ' + button('适应整页'));
    await nextFrame();
  }
  const open = async (name, index = 1) => {
    await openOffice(name, '.slide-surface:not([hidden])');
    await edit(index);
  };
  const saved = name => readFileSync(join(project, name));
  const pageModel = async index => (await deck()).slides[index - 1];
  const selected = index => evaluate(`[...${ui(page(index))}.querySelectorAll('.office-active-object[data-slide-shape]')].map(item => item.dataset.slideShape).sort()`);
  const selection = (index, ids) => until(async () => JSON.stringify(await selected(index)) === JSON.stringify([...ids].sort()), 'select native IDs ' + ids.join(','));
  const key = (type, key, keyCode, modifiers = 0, autoRepeat = false) =>
    call('Input.dispatchKeyEvent', { type, key, code: key === 'Control' ? 'ControlLeft' : key, windowsVirtualKeyCode: keyCode, modifiers, autoRepeat });
  const tap = async (keyName, code, modifiers = 0) => {
    await key('rawKeyDown', keyName, code, modifiers);
    await key('keyUp', keyName, code, modifiers);
  };
  const point = (index, id) => until(() => evaluate(`(() => {
    const node = ${ui(shape(index, id))};
    if (!node) return;
    const accepts = ({ x, y }) => {
      const at = document.elementFromPoint(x,y);
      return at?.closest('[data-slide-shape]') === node && !at.closest('button,input,a,textarea,[data-slide-text-offset]');
    };
    const path = node.querySelector(':scope > svg.office-slide-geometry > path');
    if (path?.getScreenCTM()) {
      for (const fraction of [.45,.67,.31]) {
        const { x, y } = path.getPointAtLength(path.getTotalLength() * fraction).matrixTransform(path.getScreenCTM());
        if (accepts({ x, y })) return { x, y };
      }
    }
    const { left, top, width, height } = node.getBoundingClientRect();
    for (const yFraction of [.27,.53,.8,.13]) for (const xFraction of [.24,.41,.69,.15,.83]) {
      const x = left + width * xFraction, y = top + height * yFraction;
      if (accepts({ x, y })) return { x, y };
    }
  })()`), 'find a physical hit on the authored object ' + id);
  async function pick(index, id, modifiers = 0) {
    const at = await point(index, id);
    await mouse('mousePressed', at, modifiers);
    await mouse('mouseReleased', at, modifiers);
  }
  const focus = (index, id) => evaluate(ui(shape(index, id)) + '.focus({preventScroll:true})');
  const ghostRects = index => evaluate(`Array.from(${ui(page(index))}.querySelectorAll('.office-slide-copy-ghost'),
    node=>node.getBoundingClientRect().toJSON())`);
  const ghostsGone = index => until(() => evaluate(`!${ui(page(index) + ' .office-slide-copy-ghost')} && !${ui(readout + '[data-slide-copy]')}`),
    'remove the visual duplicate and its plus indicator');
  async function saveCopy(name, index, artifact, allowed) {
    const source = unzipSync(saved(name));
    await saveDocument();
    const edited = unzipSync(saved(name));
    const changed = Object.keys(source).filter(part => !edited[part] || !Buffer.from(source[part]).equals(edited[part]));
    assert.ok(changed.length > 0 && changed.every(allowed), JSON.stringify(changed));
    if (savedChecklistSamples) copyFileSync(join(project,name), join(savedChecklistSamples,artifact));
    await reopenSavedOffice(name, '.slide-surface:not([hidden])');
    await edit(index);
    return changed;
  }
  async function playback(index, ids, screenshot) {
    const oldPaper = await box(page(index));
    const before = await Promise.all(ids.map(id => box(shape(index,id))));
    await tab('放映');
    await tool('从当前页放映');
    await wait(stage, 'actually open the slideshow at the saved page');
    for (const [i,id] of ids.entries()) {
      await wait(staged(id), 'show the saved native object in playback ' + id);
      const paper = await box(stage), presented = await box(staged(id));
      near((presented.left-paper.left)/paper.width,(before[i].left-oldPaper.left)/oldPaper.width,.002);
      near((presented.top-paper.top)/paper.height,(before[i].top-oldPaper.top)/oldPaper.height,.002);
    }
    assert.equal(await evaluate(`Boolean(${ui(stage + ' .office-slide-copy-ghost')})`), false);
    if (screenshot) await shot(screenshot);
  }
  const closeShow = async () => {
    await cancel();
    await until(() => evaluate('!' + ui(stage)), 'close playback and return to the same page');
  };
  return { ...driver, revision, settled, open, saved, pageModel, selected, selection, key, tap, point, pick, focus,
    ghostRects, ghostsGone, saveCopy, playback, closeShow };
}

export async function checkPptxDragCopyDesktop(context) {
  const { evaluate, passed, resize, savedChecklistSamples, shot, toggleMax, ui, until } = context;
  const g = gestures(context);
  await resize(1660,970);
  await g.open(connected);
  await applyLiveWorkbenchTheme(context, 'dark');
  const before = await g.pageModel(1);
  const names = ['Transfer trigger','Transfer destination','Transfer path','Transfer diagram'];
  const members = names.map(name => before.elements.find(item=>item.name===name));
  const ids = selectedShapes(members);
  for (const [index,id] of ids.entries()) await g.pick(1,id,index ? 8 : 0);
  await g.selection(1,ids);
  const anchor = await g.point(1,ids[0]);
  const destination = { x:anchor.x+52, y:anchor.y-143 };
  const initialRects = await Promise.all(ids.map(id=>g.box(shape(1,id))));
  const initial = await g.revision();

  await g.mouse('mousePressed', anchor);
  await g.mouse('mouseMoved', destination, 1);
  await until(async () => Math.abs((await g.box(shape(1,ids[0]))).left-initialRects[0].left-52)<1, 'preview an ordinary move before Control');
  await g.key('rawKeyDown','Control',17,3);
  await until(async () => (await g.ghostRects(1)).length===ids.length, 'show one visual copy for each selected root');
  assert.equal(await evaluate(`getComputedStyle(${ui(readout + '[data-slide-copy]')},'::before').content`), '"+"');
  assert.equal(await evaluate(`${ui(page(1))}.querySelectorAll('.office-slide-copy-ghost :is([id],[data-slide-shape]), .office-slide-copy-ghost[data-slide-shape]').length`),0);
  assert.equal(await evaluate(`(() => {
    const connector = ${ui(page(1))}.querySelectorAll('.office-slide-copy-ghost')[2];
    const path = connector?.querySelector(':scope > .office-slide-geometry > path');
    return Boolean(path && getComputedStyle(path).visibility === 'visible' && path.getTotalLength() > 0);
  })()`),true);
  const previews = await g.ghostRects(1);
  for (const [i,id] of ids.entries()) {
    const restored = await g.box(shape(1,id));
    near(restored.left,initialRects[i].left);
    near(restored.top,initialRects[i].top);
    near(previews[i].left-restored.left,52);
    near(previews[i].top-restored.top,-143);
  }
  assert.deepEqual(await g.revision(),initial);
  assert.deepEqual((await g.pageModel(1)).elements.map(item => item.id),before.elements.map(item=>item.id));
  await shot('pptx-043-copy-ghost-and-plus-dark');
  await g.key('keyUp','Control',17,1);
  await g.ghostsGone(1);
  near((await g.box(shape(1,ids[0]))).left-initialRects[0].left,52);
  await g.key('rawKeyDown','Control',17,3);
  await until(async () => (await g.ghostRects(1)).length===ids.length,'return to copying without another pointer motion');
  await g.tap('Escape',27,3);
  await g.ghostsGone(1);
  await g.mouse('mouseReleased',destination,3);
  await g.key('keyUp','Control',17,1);
  await g.nextFrame();
  assert.deepEqual(await g.revision(),initial);
  near((await g.box(shape(1,ids[0]))).left,initialRects[0].left);
  await g.selection(1,ids);

  await applyLiveWorkbenchTheme(context,'light');
  await g.mouse('mousePressed',anchor,2);
  await g.mouse('mouseMoved',destination,3);
  await until(async () => (await g.ghostRects(1)).length===ids.length,'show Ctrl-first ghost in the other interface theme');
  await shot('pptx-043-copy-ghost-and-plus-light');
  await g.mouse('mouseReleased',destination,3);
  await g.ghostsGone(1);
  const duplicated = await until(async () => {
    const live = await g.pageModel(1);
    const added = live.elements.slice(before.elements.length);
    return added.length===members.length && added;
  },'land one copy of the root selection');
  await g.settled(1);
  await g.selection(1,selectedShapes(duplicated));
  assert.equal((await g.revision()).cursor,initial.cursor+1);
  const paper = await g.box(page(1));
  const { slideSize } = await g.deck();
  for (const [i,id] of ids.entries()) {
    const copy = duplicated[i];
    assert.equal(copy.name,members[i].name);
    assert.equal(copy.bounds.x-members[i].bounds.x,Math.round(52*slideSize.width/paper.width));
    assert.equal(copy.bounds.y-members[i].bounds.y,Math.round(-143*slideSize.height/paper.height));
    assert.deepEqual(positionKey(await g.box(shape(1,id))),positionKey(initialRects[i]));
    const native = await g.box(shape(1,copy.id));
    near(native.left,previews[i].left);
    near(native.top,previews[i].top);
  }
  const [trigger, destinationCopy, connector, picture] = duplicated;
  assert.deepEqual([connector.startConnection.shapeId,connector.endConnection.shapeId],[trigger.id,destinationCopy.id]);
  assert.notEqual(picture.resourceId,members[3].resourceId);
  function copiesHaveTiming(slide) {
    const timing = slide.animations.find(item=>item.triggerShapeId===trigger.id && item.targetShapeId===destinationCopy.id);
    return timing && [timing.trigger,timing.durationMs,timing.delayMs];
  }
  assert.deepEqual(copiesHaveTiming(await g.pageModel(1)),['shapeClick',725,150]);
  await g.history('撤销');
  await g.settled(1);
  await g.selection(1,ids);
  assert.deepEqual(selectedShapes((await g.pageModel(1)).elements),selectedShapes(before.elements));
  await g.history('重做');
  await g.settled(1);
  await g.selection(1,selectedShapes(duplicated));
  const changed = await g.saveCopy(connected,1,'pptx-043-connected-copy-reopened.pptx',part=>
    part===before.partPath || part==='[Content_Types].xml' || part==='ppt/slides/_rels/slide1.xml.rels');
  assert.deepEqual(copiesHaveTiming(await g.pageModel(1)),['shapeClick',725,150]);
  await g.playback(1,selectedShapes(duplicated),'pptx-043-copied-objects-in-actual-show');
  const copiedTrigger = await g.box(staged(trigger.id));
  const activate = {x:copiedTrigger.left+copiedTrigger.width/2,y:copiedTrigger.top+copiedTrigger.height/2};
  await g.mouse('mousePressed',activate);
  await g.mouse('mouseReleased',activate);
  await until(() => evaluate(`${ui(staged(destinationCopy.id))}?.getAnimations().some(animation =>
    animation.effect.getTiming().duration === 725 && animation.effect.getTiming().delay === 150)`),
    'click the copied trigger in the real slideshow and start only its copied effect');
  assert.equal(await evaluate(`${ui(staged(ids[1]))}.getAnimations().some(animation =>
    animation.effect.getTiming().duration === 725 && animation.effect.getTiming().delay === 150)`),false);
  await shot('pptx-043-remapped-click-cue');
  await g.closeShow();
  await toggleMax(false);

  const groupName = basename(shear);
  await g.open(groupName,2);
  const initialPage = await g.pageModel(2);
  const parent = initialPage.elements.find(item=>item.type==='group');
  const child = parent.children[0];
  await g.pick(2,child.id);
  await g.pick(2,child.id);
  await g.selection(2,[child.id]);
  const grab = await g.point(2,child.id);
  const nestedTarget = {x:grab.x-131,y:grab.y+95};
  const originalBox = await g.box(shape(2,child.id));
  const nestedBase = await g.revision();
  await g.mouse('mousePressed',grab,2);
  await g.mouse('mouseMoved',nestedTarget,3);
  const ghost = await until(async () => (await g.ghostRects(2))[0],'paint the copy in its transformed parent');
  near(ghost.left-originalBox.left,-131);
  near(ghost.top-originalBox.top,95);
  assert.deepEqual(await g.revision(),nestedBase);
  await shot('pptx-043-copy-in-sheared-mirrored-parent');
  await g.mouse('mouseReleased',nestedTarget,3);
  await g.ghostsGone(2);
  const findParent = async () => (await g.pageModel(2)).elements.find(item=>item.id===parent.id);
  const nestedCopy = await until(async () => (await findParent()).children[parent.children.length], 'insert into the same native drawing parent');
  await g.settled(2);
  await g.selection(2,[nestedCopy.id]);
  assert.equal((await g.revision()).cursor,nestedBase.cursor+1);
  assert.deepEqual(selectedShapes((await g.pageModel(2)).elements),selectedShapes(initialPage.elements));
  assert.deepEqual((await findParent()).bounds,parent.bounds);
  assert.deepEqual((await findParent()).children[0].bounds,child.bounds);
  assert.equal(nestedCopy.rotation,child.rotation);
  const nativeBox = await g.box(shape(2,nestedCopy.id));
  for (const key of ['left', 'top', 'width', 'height']) near(nativeBox[key],ghost[key]);
  await g.history('撤销');
  await g.settled(2);
  await g.selection(2,[child.id]);
  assert.equal((await findParent()).children.length,parent.children.length);
  await g.history('重做');
  await g.settled(2);
  await g.selection(2,[nestedCopy.id]);
  await g.saveCopy(groupName,2,'pptx-043-in-group-reopened.pptx',part=>part===initialPage.partPath);
  assert.deepEqual((await findParent()).children.find(item=>item.id===nestedCopy.id).bounds,nestedCopy.bounds);
  await g.playback(2,[child.id,nestedCopy.id],'pptx-043-copied-child-in-actual-show');
  await g.closeShow();

  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples,'pptx-043-drag-copy-proof.json'),JSON.stringify({
    ids, initialRects, previews, originalBounds:members.map(item=>item.bounds),
    duplicated:duplicated.map(({id,name,bounds,startConnection,endConnection,resourceId})=>({id,name,bounds,startConnection,endConnection,resourceId})),
    changed, nested:{parent:parent.id,original:child.id,copied:nestedCopy.id,originalBox,ghost,bounds:nestedCopy.bounds},
  },null,2)+'\n');
  passed('PPTX-043 native drag copy with reference remapping, cancellation, pointer and keyboard modifier changes');
}

export async function checkPptxKeyboardNudgeDesktop(context) {
  const { evaluate, passed, resize, savedChecklistSamples, shot, ui, until, valueOf } = context;
  const g = gestures(context);
  await resize(1660,970);
  await g.open(geometry);
  await g.pick(1,'4');
  await g.selection(1,['4']);
  const slide = await g.pageModel(1);
  const { slideSize } = await g.deck();
  const item = async () => (await g.pageModel(1)).elements.find(item=>item.id==='4');
  const original = (await item()).bounds;
  const results = [];
  for (const percent of [60,120]) {
    await valueOf(zoom,percent+'%');
    await until(() => evaluate(`${ui(zoom)}.value === "${percent}%"`),'reach exact zoom '+percent);
    await g.nextFrame();
    await g.focus(1,'4');
    const box = await g.box(page(1));
    const start = await g.box(shape(1,'4'));
    const initial = await g.revision();
    const source = (await item()).bounds;
    const points = percent===60 ? 1 : 10;
    const modifiers = points===1 ? 0 : 8;
    const shift = 4*points*unit;
    await g.key('rawKeyDown','ArrowRight',39,modifiers);
    for (let i=0;i<3;i++) await g.key('rawKeyDown','ArrowRight',39,modifiers,true);
    const preview = await until(async () => {
      const p = await g.box(shape(1,'4'));
      return Math.abs(p.left-start.left-shift*box.width/slideSize.width)<.75 && p;
    },'move each repeated key in the live canvas before the native edit');
    assert.deepEqual(await g.revision(),initial);
    assert.deepEqual((await item()).bounds,source);
    await shot('pptx-047-held-arrow-at-'+percent+'-percent');
    await g.key('keyUp','ArrowRight',39,modifiers);
    await until(async () => (await item()).bounds.x===source.x+shift,'apply four real keyboard steps in one native edit');
    await g.settled(1);
    assert.equal((await g.revision()).cursor,initial.cursor+1);
    assert.equal((await item()).bounds.y,source.y);
    await g.history('撤销');
    await g.settled(1);
    assert.deepEqual((await item()).bounds,source);
    await g.history('重做');
    await g.settled(1);
    assert.deepEqual((await item()).bounds,{...source,x:source.x+shift});
    results.push({percent,points,start,preview,native:(await item()).bounds});
  }

  await g.focus(1,'4');
  const beforeEscape = await g.revision();
  const firstPosition = await g.box(shape(1,'4'));
  await g.key('rawKeyDown','ArrowDown',40);
  await g.key('rawKeyDown','ArrowDown',40,0,true);
  await until(async () => (await g.box(shape(1,'4'))).top>firstPosition.top+1,'preview the vertical direction while holding the key');
  await g.tap('Escape',27);
  await g.key('keyUp','ArrowDown',40);
  await g.nextFrame();
  assert.deepEqual(await g.revision(),beforeEscape);
  near((await g.box(shape(1,'4'))).top,firstPosition.top);
  await g.selection(1,['4']);

  // One release separates a regular tap from a subsequent hold in history.
  await g.tap('ArrowLeft',37);
  await until(async () => (await item()).bounds.x===original.x+43*unit,'move one independent tap');
  await g.settled(1);
  assert.equal((await g.revision()).cursor,beforeEscape.cursor+1);
  await g.focus(1,'4');
  await g.tap('ArrowUp',38);
  await until(async () => (await item()).bounds.y===original.y-unit,'move one independent vertical tap');
  await g.settled(1);
  assert.equal((await g.revision()).cursor,beforeEscape.cursor+2);

  await g.focus(1,'4');
  await g.tap('F2',113);
  const editor = shape(1,'4') + ' ' + slideTextEditor;
  await g.wait(editor,'edit the shape text from the keyboard');
  await evaluate(selectSlideText(ui(editor),2));
  const caret = () => evaluate(`(() => {
    const focus = window.getSelection();
    const element = focus.focusNode?.parentElement?.closest('[data-slide-text-offset]');
    return focus.isCollapsed && element ? Number(element.dataset.slideTextOffset) + focus.focusOffset : undefined;
  })()`);
  assert.equal(await caret(),2);
  const current = (await item()).bounds;
  const startCaret = await g.revision();
  await g.tap('ArrowRight',39);
  await until(async () => await caret()===3,'route the same arrow to the caret in text mode');
  assert.deepEqual(await g.revision(),startCaret);
  assert.deepEqual((await item()).bounds,current);
  await shot('pptx-047-text-caret-owns-arrow');
  await g.tap('Escape',27);

  const changed = await g.saveCopy(geometry,1,'pptx-047-nudged-position-reopened.pptx',part=>part===slide.partPath);
  assert.deepEqual((await item()).bounds,current);
  await g.playback(1,['4'],'pptx-047-native-points-in-actual-show');
  await g.closeShow();
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples,'pptx-047-keyboard-nudge-proof.json'),
    JSON.stringify({original,results,current,canceled:beforeEscape,changed},null,2)+'\n');
  passed('PPTX-047 repeat history, native point steps at multiple zooms, caret routing and cold playback');
}
