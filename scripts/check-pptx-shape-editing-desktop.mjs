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
import { replaceSlideTextInput, slideTextEditor } from './check-pptx-text-input.mjs';
import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

const name = 'pptx-18-canvas-geometry-and-groups.pptx';
const eq = JSON.stringify;
const canvas = page => '.document-body .slide-surface[data-document-page=' + eq(String(page)) + ']:not([hidden])';
const shapeNode = (id, page = 1) => canvas(page) + ' [data-slide-shape=' + eq(id) + ']';
const ribbon = '.document-ribbon:not([hidden])';
const control = label => 'button[aria-label=' + eq(label) + ']:not(:disabled)';
const geometry = label => '.office-slide-geometry-fields input[aria-label=' + eq(label) + ']';
const objectRow = id => '.office-slide-object-row[data-slide-object=' + eq(id) + ']';
const unit = 12700;
const ids = Array.from({ length: 15 }, (_, index) => 'PPTX-E' + String(89 + index).padStart(3, '0'));

export const pptxShapeEditingFixtures = [name];

export async function checkPptxShapeEditingDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, mouseClick, mousePoint, openOffice, passed, project,
    reopenSavedOffice, resize, saveDocument, savedChecklistSamples, shot, toggleMax, tree, ui, until, waitForForm } = context;
  const file = join(project, name);
  const original = readFileSync(file);
  const api = (action, args) => host.runtime.dispatch(action, args);
  const state = async () => api('document.status', { id: await activeDocument() });
  const deck = async () => (await api('document.preview', { id: await activeDocument(), view: 'workbench' })).content.presentation;
  const wait = (selector, label) => until(() => evaluate('Boolean(' + ui(selector) + ')'), label);
  const settle = () => evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');

  const pointer = (type, point, clickCount = 1, modifiers = 0) => call('Input.dispatchMouseEvent', {
    type, ...point, button: type === 'mouseMoved' ? 'none' : 'left',
    buttons: type === 'mouseReleased' ? 0 : 1, clickCount, modifiers,
  });
  const drag = async (first, last) => {
    await pointer('mousePressed', first);
    await pointer('mouseMoved', last);
    await pointer('mouseReleased', last);
  };
  const keyData = (key, code, modifiers) => ({ key, code: key, windowsVirtualKeyCode: code, modifiers });
  const focus = selector => evaluate(ui(selector) + '.focus({preventScroll:true})');
  async function key(key, code, modifiers = 0, count = 1) {
    const fields = keyData(key, code, modifiers);
    for (let index = 0; index < count; index++) await call('Input.dispatchKeyEvent', { type: 'keyDown', ...fields, autoRepeat: index > 0 });
    await call('Input.dispatchKeyEvent', { type: 'keyUp', ...fields });
  }
  async function writeControl(selector, value) {
    await wait(selector, 'find active input for ' + value);
    await evaluate(ui(selector) + '.focus();' + ui(selector) + '.select()');
    await call('Input.insertText', { text: String(value) });
    if (selector.startsWith('.form-popover')) await mouseClick('.form-popover button[type=submit]');
    else await key('Enter', 13);
  }
  const tab = async label => {
    const selector = ribbon + ' [role=tab][aria-label=' + eq(label) + ']';
    await wait(selector, 'find ribbon tab ' + label);
    await mouseClick(selector);
  };
  async function tool(label) {
    const button = control(label);
    await settle();
    const group = await until(() => evaluate(`(() => {
      const node = ${ui(ribbon + ' ' + button)} || ${ui('.office-group-popup ' + button)};
      const owner = node?.closest('.office-tool-group');
      const mode = owner?.closest('.office-group-slot')?.dataset.officeGroup || (node?.closest('.office-group-popup') ? 'popup' : '');
      return mode && { mode, caption: owner?.getAttribute('aria-label') };
    })()`), 'find the active ribbon group for ' + label);
    if (group.mode === 'compact') await mouseClick(ribbon + ' .office-group-trigger[aria-label=' + eq(group.caption) + ']');
    if (group.mode === 'hidden') {
      await mouseClick(ribbon + ' button[aria-label="更多功能组"]:not([hidden])');
      await mouseClick('[role=menuitem][aria-label=' + eq(group.caption) + ']');
    }
    await mouseClick((group.mode === 'inline' ? ribbon : '.office-group-popup') + ' ' + button);
  }
  const pageSelection = page => evaluate(`Array.from(${ui(canvas(page))}?.querySelectorAll('[data-slide-shape].office-active-object') ?? [],
    node => node.dataset.slideShape).sort()`);
  const selected = (expected, page = 1) => until(async () => (await pageSelection(page)).join() === [...expected].sort().join(),
    'choose the intended IDs ' + expected.join(','));
  async function screen(id, page = 1) {
    return evaluate(`(() => {
      const node = ${ui(shapeNode(id,page))}, paper = ${ui(canvas(page))};
      if (!node || !paper) return;
      const rect = node.getBoundingClientRect(), surface = paper.getBoundingClientRect();
      const transform = getComputedStyle(node).transform;
      const matrix = transform === 'none' ? [1,0,0,1] : (() => { const m = new DOMMatrix(transform); return [m.a,m.b,m.c,m.d] })();
      return { x:rect.left - surface.left, y:rect.top - surface.top, width:rect.width, height:rect.height,
        pageWidth:surface.width, pageHeight:surface.height, matrix };
    })()`);
  }

  await resize(1580, 970);
  await openOffice(name, canvas(1));
  await hit('enter native slide editing', '.document-mode[aria-label="编辑"]');
  await wait(ribbon, 'show the current PPTX editor ribbon');
  const initial = await deck();
  const slide = initial.slides[0];
  const intake = slide.elements.find(shape => shape.name === 'Intake gate');
  const chosen = ['Intake gate', 'Process check', 'Release bay'].map(name => slide.elements.find(shape => shape.name === name).id);
  const id = intake.id;
  const current = async () => (await deck()).slides[0].elements.find(shape => shape.id === id);
  const onShape = (predicate, detail) => until(async () => {
    const model = await current();
    return predicate(model) ? model : undefined;
  }, detail);
  await mouseClick(shapeNode(id));
  await selected([id]);
  await shot('checklist-pptx-18-shape-pointer-selection');
  const marquee = await evaluate(`(() => {
    const points = ${eq(chosen.map(id => shapeNode(id)))}.map(selector => document.querySelector(selector).getBoundingClientRect());
    const left = Math.min(...points.map(box => box.left))-7, top = Math.min(...points.map(box => box.top))-7;
    const right = Math.max(...points.map(box => box.right))+7, bottom = Math.max(...points.map(box => box.bottom))+7;
    const corners = [{x:left,y:top},{x:right,y:top},{x:right,y:bottom},{x:left,y:bottom}];
    const start = corners.findIndex(({x,y}) => document.elementFromPoint(x,y) === ${ui(canvas(1))});
    if (start < 0) throw new Error("A marquee needs a bare starting point");
    return [corners[start], corners[(start+2)%4]];
  })()`);
  await drag(...marquee);
  await selected(chosen);
  await shot('checklist-pptx-18-shape-marquee-selection');
  await mouseClick(shapeNode(id));
  await selected([id]);

  const at = await mousePoint(shapeNode(id));
  for (const count of [1, 2]) {
    await pointer('mousePressed', at, count);
    await pointer('mouseReleased', at, count);
  }
  const editor = shapeNode(id) + ' ' + slideTextEditor;
  await wait(editor, 'open the native text box');
  await replaceSlideTextInput(context, editor, 'Intake north');
  const textEdited = await onShape(shape => shape.text === 'Intake north', 'update the existing native text body from the double-click editor');
  assert.equal(textEdited.textBody.paragraphs[0].runs[0].bold, intake.textBody.paragraphs[0].runs[0].bold);
  await until(() => evaluate(ui(shapeNode(id)) + '?.textContent === "Intake north"'), 'paint the newly edited text');
  await selected([id]);

  await focus(shapeNode(id));
  await key('ArrowRight', 39, 0, 3);
  const nudged = await onShape(shape => shape.bounds.x === intake.bounds.x + 3 * unit, 'three repeat steps apply one native offset');
  assert.deepEqual(nudged.bounds, { ...intake.bounds, x: intake.bounds.x + 3 * unit });

  const group = initial.slides[1].elements.find(shape => shape.name === 'Interlock assembly');
  const child = group.children[0];
  await hit('open the existing mirrored and rotated group slide', '.office-nav [data-slide-number="2"]');
  await wait(shapeNode(child.id,2), 'paint the selected group and its native child');
  await mouseClick(shapeNode(child.id,2));
  await selected([group.id], 2);
  await mouseClick(shapeNode(child.id,2));
  await selected([child.id], 2);
  const groupBefore = await screen(child.id,2);
  const pagePoint = value => value.x + value.width/2;
  const pageHeight = value => value.y + value.height/2;
  const expectedDistance = 10 * unit * groupBefore.pageWidth / initial.slideSize.width;
  await focus(shapeNode(child.id,2));
  await key('ArrowRight', 39, 8);
  const groupedAfter = await until(async () => {
    const rendered = await screen(child.id,2);
    if (rendered && Math.abs(pagePoint(rendered)-pagePoint(groupBefore)-expectedDistance)<1
        && Math.abs(pageHeight(rendered)-pageHeight(groupBefore))<1) return rendered;
  }, 'move a flipped and rotated child in the visual page direction');
  const liveGroup = (await deck()).slides[1].elements.find(shape => shape.id === group.id);
  const liveChild = liveGroup.children.find(shape => shape.id === child.id);
  assert.deepEqual(liveGroup.bounds, group.bounds);
  assert.ok(liveChild.bounds.x < child.bounds.x && liveChild.bounds.y !== child.bounds.y);
  await selected([child.id],2);
  await shot('checklist-pptx-18-shape-group-child-nudge');

  const childNode = shapeNode(child.id, 2);
  const grabs = await evaluate(`(() => {
    const child = ${ui(childNode)};
    const box = child.getBoundingClientRect(), points = [];
    for (const u of [.15, .25, .35, .65, .75, .85]) for (const v of [.24, .35, .65, .76]) {
      const x = box.left + box.width * u, y = box.top + box.height * v;
      const hit = document.elementFromPoint(x, y);
      if (child.contains(hit) && !hit.closest('button, [data-slide-text-offset], .office-slide-move-border')) points.push({ x, y });
    }
    return [points[0], points.at(-1)];
  })()`);
  assert.ok(grabs.every(Boolean) && grabs[1].x - grabs[0].x > 25, JSON.stringify(grabs));
  const dragBase = await state();
  const moves = [];
  const sameGeometry = (left, right) => JSON.stringify(left) === JSON.stringify(right);
  const childModel = async () => (await deck()).slides[1].elements.find(shape => shape.id === group.id)
    .children.find(shape => shape.id === child.id);
  const movedBy = (rendered, baseline, dx, dy) => rendered && Math.abs(rendered.x - baseline.x - dx) <= 1
    && Math.abs(rendered.y - baseline.y - dy) <= 1;
  for (const [index, from] of grabs.entries()) {
    const dx = index ? 45 : -38, dy = index ? -23 : 28;
    const to = { x: from.x + dx, y: from.y + dy };
    const initial = await screen(child.id, 2);
    await pointer('mousePressed', from);
    await pointer('mouseMoved', to, 1, 1);
    const preview = await until(async () => {
      const rendered = await screen(child.id, 2);
      return movedBy(rendered, initial, dx, dy) && rendered;
    }, 'retain the physical grab point on the mirrored child during preview');
    assert.deepEqual((await childModel()).bounds, liveChild.bounds);
    assert.equal((await state()).cursor, dragBase.cursor);
    moves.push({ from, to, initial, preview, grabError: [preview.x - initial.x - dx, preview.y - initial.y - dy] });
    if (!index) {
      await key('Escape', 27);
      await until(async () => movedBy(await screen(child.id, 2), initial, 0, 0), 'restore the unmodified child after canceling the first grab');
      await shot('pptx-041-group-child-first-grab-canceled');
    } else await shot('pptx-041-group-child-second-grab-preview');
    await pointer('mouseReleased', to, 1, 1);
    await settle();
    await selected([child.id], 2);
  }
  const dragChild = await until(async () => {
    const native = await childModel();
    return !sameGeometry(native.bounds, liveChild.bounds) && native;
  }, 'commit a single group-child move from the second grab point').catch(async cause => {
    throw new Error(JSON.stringify({ before: dragBase.cursor, after: (await state()).cursor,
      selection: await pageSelection(2), notice: await evaluate(`${ui('#notice')}?.textContent`) }), { cause });
  });
  assert.equal((await state()).cursor, dragBase.cursor + 1);
  const target = moves.at(-1);
  const groupDrop = await until(async () => {
    const rendered = await screen(child.id, 2);
    return movedBy(rendered, target.preview, 0, 0) && rendered;
  }, 'match the committed geometry to the second grab preview');
  for (const [label, expected] of [['撤销', liveChild.bounds], ['重做', dragChild.bounds]]) {
    await hit(label, '.office-quick-actions ' + control(label));
    await until(async () => sameGeometry((await childModel()).bounds, expected), 'replay the exact group-local native position');
    await selected([child.id], 2);
  }

  await hit('return to the native shape on page one', '.office-nav [data-slide-number="1"]');
  await wait(shapeNode(id), 'return to the edited object before opening properties');
  await mouseClick(shapeNode(id));
  await selected([id]);
  await tab('视图');
  await tool('属性窗格');
  const exact = [['左（pt）','x',85.5], ['上（pt）','y',156.25], ['宽（pt）','width',157.5], ['高（pt）','height',61.125]];
  const position = {};
  for (const [label, prop, points] of exact) {
    await writeControl(geometry(label), points);
    position[prop] = Math.round(points * unit);
    const model = await onShape(shape => shape.bounds[prop] === position[prop], 'write the precise native ' + prop);
    assert.deepEqual(model.bounds, { ...nudged.bounds, ...position });
    await until(async () => Math.abs(await evaluate(ui(geometry(label)) + '?.valueAsNumber') - points)<.001,
      'refresh the exact property control');
    await settle();
  }
  const screenFields = [['x','width','pageWidth'],['y','height','pageHeight'],
    ['width','width','pageWidth'],['height','height','pageHeight']];
  const positioned = await until(async () => {
    const rendered = await screen(id);
    if (rendered && screenFields.every(([field, dim, display]) =>
        Math.abs(rendered[field]-position[field]*rendered[display]/initial.slideSize[dim])<1.2)) return rendered;
  }, 'paint the same fractional position and size as the native AST');

  const handle = shapeNode(id) + ' button[data-direction=se]';
  const takeHandle = () => until(() => mousePoint(handle), 'a selected resize control is hittable');
  const grip = await takeHandle();
  await drag(grip, { x:grip.x+22, y:grip.y+16 });
  const resized = await onShape(shape => shape.bounds.width>position.width && shape.bounds.height>position.height, 'resize from the native corner');
  const { revision: afterCorner } = await state();
  await until(() => evaluate(`${ui(canvas(1))}?.dataset.documentRevision === ${eq(String(afterCorner))}`),
    'paint the committed corner resize before applying a new lock');
  assert.deepEqual([resized.bounds.x,resized.bounds.y], [position.x,position.y]);
  const afterResize = await until(async () => {
    const rendered = await screen(id);
    if (rendered && Math.abs(rendered.width-positioned.width-22)<1.5
        && Math.abs(rendered.height-positioned.height-16)<1.5) return rendered;
  }, 'paint the dragged handle’s horizontal and vertical distances');
  await mouseClick('.office-slide-geometry-fields ' + control('锁定宽高比'));
  await wait('.office-slide-geometry-fields ' + control('锁定宽高比') + '[aria-pressed=true]', 'present the native aspect lock');
  const proportional = await takeHandle();
  await drag(proportional, { x:proportional.x+24, y:proportional.y+4 });
  const ratio = await onShape(shape => shape.locks.noChangeAspect && shape.bounds.width>resized.bounds.width
    && Math.abs(shape.bounds.height-resized.bounds.height*shape.bounds.width/resized.bounds.width)<=1,
  'hold the authored aspect ratio during the real handle drag');
  const { revision: afterProportional } = await state();
  await until(() => evaluate(`${ui(canvas(1))}?.dataset.documentRevision === ${eq(String(afterProportional))}`),
    'paint the committed proportional resize');
  await shot('checklist-pptx-18-shape-precision-and-lock');

  await mouseClick('.office-properties:not([hidden]) ' + control('关闭窗格'));
  await tab('绘图工具');
  await tool('旋转');
  await writeControl('.form-popover input[aria-label="角度"]', '18.375');
  await waitForForm();
  const rotated = await onShape(shape => shape.rotation === 18.375, 'preserve the fractional native angle');
  const theta = Math.PI * rotated.rotation / 180;
  const cos = Math.cos(theta), sin = Math.sin(theta);
  const matrices = [];
  async function matrix(expected, label) {
    return until(async () => {
      const screenValue = await screen(id);
      if (screenValue?.matrix.every((value,index)=>Math.abs(value-expected[index])<.001)) return screenValue.matrix;
    }, label);
  }
  matrices.push(await matrix([cos,sin,-sin,cos], 'paint the exact rotated CSS matrix'));
  await tool('水平翻转');
  await onShape(shape => shape.flipHorizontal === true, 'stage the native horizontal flip');
  matrices.push(await matrix([-cos,-sin,-sin,cos], 'paint the horizontal flip on the canvas'));
  await tool('垂直翻转');
  await onShape(shape => shape.flipHorizontal === true && shape.flipVertical === true, 'stage the native vertical flip independently');
  matrices.push(await matrix([-cos,-sin,sin,-cos], 'paint both independent flips'));
  await shot('checklist-pptx-18-shape-rotated-and-flipped');

  await tool('选择窗格');
  const row = objectRow(id);
  await mouseClick(row + ' ' + control('重命名对象'));
  await writeControl(row + ' input[aria-label="对象名称"]', 'Intake north marker');
  await wait(row + ' button[aria-label="Intake north marker"]', 'show the new name at the original native selection ID');
  await mouseClick(row + ' ' + control('锁定对象位置'));
  await wait(row + ' ' + control('锁定对象位置') + '[aria-pressed=true]', 'lock the authored object position');
  const lockedState = await state();
  await focus(shapeNode(id));
  await key('ArrowLeft', 37);
  await settle();
  assert.equal((await state()).cursor, lockedState.cursor);
  assert.deepEqual((await current()).bounds, ratio.bounds);
  await mouseClick(row + ' ' + control('隐藏对象'));
  const final = await onShape(shape => shape.hidden === true && shape.locks.noMove === true, 'hide only the object with the selected native ID');
  await wait(row + ' ' + control('显示对象'), 'preserve the hidden object in the selection pane');
  await until(() => evaluate('!' + ui(shapeNode(id))), 'remove the hidden shape from the actual editor canvas');
  assert.equal((await state()).cursor, lockedState.cursor + 1);
  assert.deepEqual([final.name, final.text, final.rotation, final.flipHorizontal, final.flipVertical],
    ['Intake north marker', 'Intake north', 18.375, true, true]);
  await shot('checklist-pptx-18-shape-hidden-in-selection-pane');
  assert.deepEqual(readFileSync(file), original);

  await saveDocument();
  const saved = readFileSync(file);
  const beforeParts = unzipSync(original), afterParts = unzipSync(saved);
  assert.deepEqual(Object.keys(beforeParts).sort(), Object.keys(afterParts).sort());
  const changed = Object.keys(beforeParts).filter(part => !Buffer.from(beforeParts[part]).equals(afterParts[part])).sort();
  assert.deepEqual(changed, [initial.slides[0].partPath,initial.slides[1].partPath].sort());
  const { createPptxDocumentSession } = await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')).href);
  const native = createPptxDocumentSession(file, saved);
  try {
    const savedShape = native.ast().presentation.slides[0].elements.find(shape => shape.id === id);
    assert.deepEqual(savedShape.bounds, final.bounds);
    assert.deepEqual([savedShape.name,savedShape.text,savedShape.rotation,savedShape.flipHorizontal,
      savedShape.flipVertical,savedShape.hidden,savedShape.locks.noMove,savedShape.locks.noChangeAspect],
    ['Intake north marker','Intake north',18.375,true,true,true,true,true]);
    const savedGroup = native.ast().presentation.slides[1].elements.find(shape => shape.id === group.id);
    assert.deepEqual(savedGroup.bounds, group.bounds);
    assert.deepEqual(savedGroup.children.find(shape => shape.id === child.id).bounds, dragChild.bounds);
    assert.deepEqual(savedGroup.children.filter(shape => shape.id !== child.id).map(shape => shape.bounds),
      group.children.filter(shape => shape.id !== child.id).map(shape => shape.bounds));
    assert.equal((await native.validateSchema({})).invalidParts, 0);
  } finally { native.close() }
  await reopenSavedOffice(name, canvas(1));
  await until(() => evaluate('Boolean(' + ui(canvas(1) + ' .slide-text-box') + ')'), 'repaint the cold reader slide');
  assert.equal(await evaluate('Boolean(' + ui(canvas(1) + ' [data-slide-text-object=' + eq('slide:' + id) + ']') + ')'), false);
  await hit('open the cold saved editor', '.document-mode[aria-label="编辑"]');
  await tab('视图');
  await tool('选择窗格');
  await wait(row + '[data-hidden-object=true] button[aria-label="Intake north marker"]', 'retain the exact renamed and hidden ID on cold reopen');
  await wait(row + ' ' + control('锁定对象位置') + '[aria-pressed=true]', 'retain the saved position lock in the cold editor');
  await shot('checklist-pptx-18-shape-cold-native-selection');
  await mouseClick(row + ' ' + control('显示对象'));
  const visuallyRestored = await onShape(shape => shape.hidden !== true && shape.locks.noMove === true,
    'reveal the saved drawing without changing the saved file');
  const coldMatrix = await matrix([-cos,-sin,sin,-cos], 'repaint the saved rotation and both flips after cold reopen');
  await until(() => evaluate(ui(shapeNode(id)) + '?.textContent === "Intake north"'), 'render the saved native text on the revealed object');
  assert.deepEqual(visuallyRestored.bounds, final.bounds);
  assert.deepEqual(readFileSync(file), saved);
  await shot('checklist-pptx-18-shape-cold-native-repaint');
  await hit('open the changed group in the reopened presentation', '.office-nav [data-slide-number="2"]');
  await wait(childNode, 'render the saved group child');
  assert.deepEqual((await childModel()).bounds, dragChild.bounds);
  await tab('放映');
  await tool('从当前页放映');
  const shown = await until(() => evaluate(`(() => {
    const stage = ${ui('.office-slideshow[open] .office-slideshow-viewport .slide-surface')};
    const child = stage?.querySelector('[data-presentation-shape=' + ${eq(eq(child.id))} + ']');
    if (!child) return;
    const page = stage.getBoundingClientRect(), rect = child.getBoundingClientRect();
    return { x: (rect.left - page.left) / page.width, y: (rect.top - page.top) / page.height };
  })()`), 'measure the native group child in playback');
  assert.ok(Math.abs(shown.x - groupDrop.x / groupDrop.pageWidth) < .001 && Math.abs(shown.y - groupDrop.y / groupDrop.pageHeight) < .001,
    JSON.stringify({ shown, groupDrop }));
  await shot('pptx-041-group-child-saved-on-stage');
  await hit('close the group playback', '.office-slideshow[open] button[aria-label="关闭"]');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive:true });
    copyFileSync(file, join(savedChecklistSamples, 'pptx-18-shape-editing-cold.pptx'));
    writeFileSync(join(savedChecklistSamples, 'pptx-18-shape-editing-proof.json'), JSON.stringify({
      chosen, id, rawNudge: [intake.bounds,nudged.bounds], group: { id:group.id, childId:child.id, expectedDistance,
        before:groupBefore, after:groupedAfter, original:child.bounds, nudged:liveChild.bounds, saved:dragChild.bounds,
        moves, groupDrop, shown },
      position, positioned, resized:resized.bounds, afterResize, ratio:ratio.bounds, matrices, coldMatrix,
      final: { bounds:final.bounds, rotation:final.rotation, flipHorizontal:final.flipHorizontal, flipVertical:final.flipVertical,
        text:final.text, name:final.name, hidden:final.hidden, locks:final.locks }, changed,
    }, null, 2) + '\n');
  }
  passed(...ids);
  passed('PPTX-041 two real grab points inside a mirrored and rotated group, undo, redo, cold reopen and playback');
  await toggleMax(false);
}
