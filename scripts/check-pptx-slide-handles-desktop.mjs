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
import { copyFileSync, writeFileSync } from 'node:fs';
import { basename, join } from 'node:path';

const drawings = 'pptx-18-canvas-geometry-and-groups.pptx';
const group = 'regressions/group-transforms/pptx-18-non-uniform-group-shear.pptx';
const flow = 'pptx-45-native-text-flow-and-fit.pptx';
const policies = 'pptx-19-object-clipboard-and-trigger.pptx';
const paper = index => `.document-body .slide-surface[data-document-page="${index}"]:not([hidden])`;
const object = (id, index = 1) => paper(index) + ` [data-slide-shape="${id}"]`;
const handle = (selector, direction) => selector + ` > .office-slide-resize-handles [data-direction="${direction}"]`;
const rotation = selector => selector + ' > .office-slide-rotate-handle';
const zoom = '.slide-status-tools input[data-zoom]';
const readout = '.office-slide-gesture-readout';
const stage = '.office-slideshow[open] .office-slideshow-viewport .slide-surface';
const button = (where, label) => where + ` button[aria-label=${JSON.stringify(label)}]:not(:disabled)`;
const offset = (a, x, y) => ({ x: a.x + x, y: a.y + y });
const vector = (a, b) => ({ x: b.x - a.x, y: b.y - a.y });
const length = ({ x, y }) => Math.hypot(x, y);
const moved = (a, east, south, x, y) => offset(a, x * east.x + y * south.x, x * east.y + y * south.y);
function unit(a, b) {
  const delta = vector(a, b);
  return { x: delta.x / length(delta), y: delta.y / length(delta) };
}
function close(a, b, tolerance = .65) {
  assert.ok(length(vector(a, b)) <= tolerance, JSON.stringify({ expected: a, actual: b, tolerance }));
}
const transform = item => ({ bounds: item.bounds, rotation: item.rotation, flipHorizontal: item.flipHorizontal, flipVertical: item.flipVertical });

export const pptxSlideHandlesFixtures = [drawings, group, flow];
export const pptxResizePolicyFixtures = [policies];

async function shownGeometry({ evaluate, hit, shot, ui, until }, id, label) {
  await hit('show the native slideshow controls', '.document-ribbon [role=tab][aria-label="放映"]');
  await hit('play the saved native slide', button('.document-ribbon', '从头放映'));
  const shape = stage + ` [data-presentation-shape="${id}"]`;
  const rendered = await until(() => evaluate(`(() => {
    const shape = ${ui(shape)}, stage = ${ui(stage)};
    if (!shape || !stage.getBoundingClientRect().width) return;
    const style = getComputedStyle(shape);
    const matrix = new DOMMatrix(style.transform === 'none' ? undefined : style.transform);
    return { angle: (Math.atan2(matrix.b, matrix.a) * 180 / Math.PI + 360) % 360,
      reflected: matrix.a * matrix.d - matrix.b * matrix.c < 0,
      width: parseFloat(style.width), height: parseFloat(style.height),
      paper: { width: stage.clientWidth, height: stage.clientHeight }, text: shape.innerText };
  })()`), 'read the shape rendered by the actual slideshow');
  await shot(label);
  await hit('close the running slideshow', button('.office-slideshow[open]', '关闭'));
  return rendered;
}

export async function checkPptxSlideHandlesDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, mousePoint, openOffice, passed, project, reopenSavedOffice,
    resize, saveDocument, savedChecklistSamples, shot, toggleMax, ui, until, valueOf } = context;
  const state = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
  const deck = async () => (await host.runtime.dispatch('document.preview',
    { id: await activeDocument(), view: 'workbench' })).content.presentation;
  const settle = () => evaluate('new Promise(done => requestAnimationFrame(() => requestAnimationFrame(done)))');
  const visible = selector => evaluate(`Boolean(${ui(selector)}?.getClientRects().length)`);
  const paint = async (index = 1) => {
    const { revision } = await state();
    await until(() => evaluate(`${ui(paper(index))}?.dataset.documentRevision === ${JSON.stringify(String(revision))}`),
      'paint the current native revision');
    await settle();
  };
  const edit = async () => {
    const enter = '.document-mode[aria-label="编辑"]';
    await until(async () => await visible(enter) || await visible(zoom), 'show the active document mode');
    if (await visible(enter)) await hit('enter the native slide editor', enter);
    await paint();
    await hit('fit the actual slide page to the editor', button('.slide-status-tools', '适应整页'));
    await settle();
  };
  const pointer = (type, where, modifiers = 0) => call('Input.dispatchMouseEvent', {
    type, ...where, button: 'left', buttons: type === 'mouseReleased' ? 0 : 1, clickCount: 1, modifiers,
  });
  const press = (where, modifiers) => pointer('mousePressed', where, modifiers);
  const dragTo = (where, modifiers) => pointer('mouseMoved', where, modifiers);
  const release = (where, modifiers) => pointer('mouseReleased', where, modifiers);
  const escape = async () => {
    for (const type of ['keyDown', 'keyUp']) await call('Input.dispatchKeyEvent', { type, key: 'Escape', code: 'Escape', windowsVirtualKeyCode: 27 });
  };
  const view = selector => evaluate(`(() => {
    const node = ${ui(selector)};
    const host = node.closest('.slide-surface');
    const r = node.getBoundingClientRect();
    const page = host.getBoundingClientRect();
    const pivot = { x: r.left + r.width / 2, y: r.top + r.height / 2 };
    const relative = { x: pivot.x - page.left, y: pivot.y - page.top };
    const shapeStyle = getComputedStyle(node);
    const width = parseFloat(shapeStyle.width), height = parseFloat(shapeStyle.height);
    let basis = new DOMMatrix();
    for (let ancestor = node; ancestor && ancestor !== host; ancestor = ancestor.parentElement) {
      const position = getComputedStyle(ancestor).transform;
      if (position !== 'none') basis = new DOMMatrix(position).multiply(basis);
    }
    const axes = { nw: [-1,-1], ne: [1,-1], se: [1,1], sw: [-1,1], n: [0,-1], e: [1,0], s: [0,1], w: [-1,0] };
    const read = control => {
      const r = control.getBoundingClientRect();
      return { x: r.left + r.width / 2, y: r.top + r.height / 2, width: r.width, height: r.height,
        hidden: getComputedStyle(control).visibility !== 'visible',
        cursor: getComputedStyle(control).cursor, shown: getComputedStyle(control, '::before').width };
    };
    const grips = Object.fromEntries([...node.querySelectorAll(':scope > .office-slide-resize-handles > button')].map(control => {
      const direction = control.dataset.direction;
      const [x, y] = axes[direction];
      const projected = new DOMPoint(width * x / 2, height * y / 2, 0, 0).matrixTransform(basis);
      return [direction, { ...read(control), target: { x: pivot.x + projected.x, y: pivot.y + projected.y } }];
    }));
    const rotator = node.querySelector(':scope > .office-slide-rotate-handle');
    return { pivot, relative, width, height, grips, rotator: rotator && read(rotator), dpr: devicePixelRatio };
  })()`);
  function assertHandles(values) {
    assert.equal(Object.keys(values.grips).length, 8);
    for (const grip of Object.values(values.grips)) {
      assert.equal(grip.hidden, false);
      close(grip.target, grip);
      assert.ok(Math.abs(grip.width - 16) <= .25 && Math.abs(grip.height - 16) <= .25, JSON.stringify(grip));
      assert.equal(grip.shown, '8px');
    }
    const { n, nw, ne, s } = values.grips;
    const normal = vector(n, values.rotator);
    const east = unit(nw, ne);
    const inward = vector(n, s);
    assert.ok(Math.abs(length(normal) - 22) < .6 && Math.abs(normal.x * east.x + normal.y * east.y) < .6);
    assert.ok(normal.x * inward.x + normal.y * inward.y < 0);
  }
  async function history(undo, after, read, index = 1) {
    for (const [name, result] of [['撤销', undo], ['重做', after]]) {
      await hit(name + ' the native transform', button('.office-quick-actions', name));
      await until(async () => JSON.stringify(await read()) === JSON.stringify(result), name + ' updates the native object');
      await paint(index);
    }
  }
  const select = async selector => {
    await hit('select the intended native object', selector);
    await until(() => visible(selector + '.office-active-object'), 'select the requested shape');
    await settle();
  };
  const readValue = async () => evaluate(`${ui(readout)}?.textContent`);

  await resize(1600, 970);
  await openOffice(drawings, paper(1));
  await edit();
  const box = object('4');
  await select(box);
  const read = async () => transform((await deck()).slides[0].elements.find(item => item.id === '4'));
  const source = await read();
  const levels = [];
  for (const level of ['78%', '112%', '10%']) {
    await valueOf(zoom, level);
    await settle();
    const current = await view(box);
    if (level === '10%') {
      assert.ok(Object.values(current.grips).every(grip => grip.hidden));
      assert.ok(await evaluate(`${ui(box)}.contains(document.elementFromPoint(${current.pivot.x}, ${current.pivot.y}))`));
    } else assertHandles(current);
    levels.push({ level, current });
  }
  await hit('return to fit page', button('.slide-status-tools', '适应整页'));
  await settle();
  const startView = await view(box);
  const startState = await state();
  const start = await mousePoint(rotation(box));
  await evaluate(`(() => {
    const trace = [];
    window.pptxHandleTrace = trace;
    for (const type of ['pointerdown','pointermove','gotpointercapture','lostpointercapture','pointercancel','blur']) {
      window.addEventListener(type, event => {
        trace.push([type, event.target.className?.baseVal || event.target.className || event.target.nodeName,
          event.pointerId, event.clientX, event.clientY, event.buttons]);
      }, true);
    }
  })()`);
  const angleAt = degrees => {
    const heading = Math.atan2(start.y - startView.pivot.y, start.x - startView.pivot.x) + degrees * Math.PI / 180;
    return offset(startView.pivot, Math.cos(heading) * 65, Math.sin(heading) * 65);
  };
  await press(start);
  for (const degrees of [60, 120, 175]) await dragTo(angleAt(degrees));
  const belowWrap = parseFloat(await readValue());
  await dragTo(angleAt(185));
  const aboveWrap = parseFloat(await readValue());
  assert.ok(belowWrap >= 174 && belowWrap <= 176 && aboveWrap >= 184 && aboveWrap <= 186,
    JSON.stringify({ belowWrap, aboveWrap, pivot: startView.pivot, start, trace: await evaluate('window.pptxHandleTrace.slice(-24)') }));
  assert.equal((await state()).revision, startState.revision);
  close(startView.pivot, (await view(box)).pivot);
  await dragTo(angleAt(196), 8);
  assert.equal(await readValue(), '195°');
  assertHandles(await view(box));
  await shot('pptx-040-rotate-angle-past-180');
  await release(angleAt(196), 8);
  await until(async () => (await read()).rotation === 195, 'persist the snapped native angle');
  await paint();
  assert.equal(await visible(readout), false);
  const rotated = await read();
  assert.deepEqual(rotated.bounds, source.bounds);
  assert.equal((await state()).cursor, startState.cursor + 1);
  await history(source, rotated, read);
  const rotatedView = await view(box);
  assertHandles(rotatedView);
  const grip = await mousePoint(rotation(box));
  const cancelAt = offset(grip, 27, 31);
  await press(grip);
  await dragTo(cancelAt);
  assert.ok(await visible(readout));
  await escape();
  await release(cancelAt);
  assert.equal(await visible(readout), false);
  assert.deepEqual(await read(), rotated);
  assertHandles(await view(box));
  passed('PPTX-039 PPTX-040 projected rotation handle, signed sweep, live snap and native history');

  const base = await view(box);
  const east = unit(base.grips.nw, base.grips.ne);
  const south = unit(base.grips.nw, base.grips.sw);
  for (const [direction, fixed, dx, dy] of [['nw', 'se', -13, -8], ['ne', 'sw', 13, -8], ['sw', 'ne', -13, 8]]) {
    const start = await mousePoint(handle(box, direction));
    const end = moved(start, east, south, dx, dy);
    await press(start);
    await dragTo(end);
    const draft = await view(box);
    close(base.grips[fixed], draft.grips[fixed]);
    close(end, draft.grips[direction]);
    await escape();
    await release(end);
    assert.deepEqual(await read(), rotated);
  }
  await settle();
  const resizeStart = await mousePoint(handle(box, 'se'));
  const hotZone = await evaluate(`(() => {
    const grip = ${ui(handle(box, 'se'))};
    const hit = document.elementFromPoint(${resizeStart.x + 6}, ${resizeStart.y + 6});
    return { inside: grip.contains(hit), target: hit?.className, bounds: grip.getBoundingClientRect().toJSON() };
  })()`);
  assert.ok(hotZone.inside, JSON.stringify(hotZone));
  const freeAt = moved(resizeStart, east, south, 24, 5);
  const lockedAt = moved(freeAt, east, south, 24, 7);
  const centeredAt = moved(lockedAt, east, south, 12, 4);
  await press(resizeStart);
  await dragTo(freeAt);
  const free = await view(box);
  close(base.grips.nw, free.grips.nw);
  assert.ok(free.width > base.width + 22 && free.height > base.height + 3);
  assert.match(await readValue(), / × .* pt · 不自动适应/u);
  await dragTo(freeAt, 8);
  close(free.grips.se, (await view(box)).grips.se);
  await dragTo(lockedAt, 8);
  const proportional = await view(box);
  close(base.grips.nw, proportional.grips.nw);
  assert.ok(Math.abs(free.width / free.height - proportional.width / proportional.height) < .003);
  await dragTo(lockedAt);
  close(proportional.grips.se, (await view(box)).grips.se);
  await dragTo(lockedAt, 9);
  close(proportional.pivot, (await view(box)).pivot);
  await dragTo(centeredAt, 9);
  const centered = await view(box);
  close(proportional.pivot, centered.pivot);
  assert.ok(Math.abs(proportional.width / proportional.height - centered.width / centered.height) < .003);
  await shot('pptx-034-036-037-resize-preview');
  await release(centeredAt, 9);
  await until(async () => (await read()).bounds.width > rotated.bounds.width, 'persist the real resized shape');
  await paint();
  const resized = await read();
  close(centered.relative, (await view(box)).relative, 1);
  await history(rotated, resized, read);
  passed('PPTX-034 PPTX-036 PPTX-037 fixed corner and continuous modifiers');

  const current = await view(box);
  const capturedHandle = handle(box, 'se');
  await evaluate(`${ui(capturedHandle)}.addEventListener('pointerdown', event => {
    event.currentTarget.dataset.testPointer = String(event.pointerId);
  }, {once:true})`);
  const captureStart = await mousePoint(capturedHandle);
  await press(captureStart);
  await dragTo(moved(captureStart, east, south, 14, 8));
  assert.ok(await evaluate(`${ui(capturedHandle)}.hasPointerCapture(Number(${ui(capturedHandle)}.dataset.testPointer))`));
  await evaluate(`${ui(capturedHandle)}.releasePointerCapture(Number(${ui(capturedHandle)}.dataset.testPointer))`);
  const afterLoss = moved(captureStart, east, south, 30, 18);
  await dragTo(afterLoss);
  await until(async () => !await visible(readout), 'losing pointer capture cancels the resize draft');
  await release(afterLoss);
  assert.deepEqual(await read(), resized);
  close(current.grips.se, (await view(box)).grips.se);

  const altGrip = await mousePoint(handle(box, 'se'));
  const altAt = moved(altGrip, east, south, 16, 7);
  await press(altGrip, 1);
  await dragTo(altAt, 1);
  const fromCenter = await view(box);
  close(current.pivot, fromCenter.pivot);
  await dragTo(altAt);
  close(fromCenter.grips.se, (await view(box)).grips.se);
  const releasedAltAt = moved(altAt, east, south, 12, 1);
  await dragTo(releasedAltAt);
  const withoutAlt = await view(box);
  close(fromCenter.grips.nw, withoutAlt.grips.nw);
  assert.ok(length(vector(withoutAlt.pivot, fromCenter.pivot)) > 4);
  await escape();
  await release(releasedAltAt);
  close(current.relative, (await view(box)).relative);
  assert.deepEqual(await read(), resized);

  const side = await mousePoint(handle(box, 'e'));
  const opposite = moved(side, unit(current.grips.w, current.grips.e), south, -(current.width + 22), 0);
  await press(side);
  await dragTo(opposite);
  assert.ok(await visible(readout + '[data-slide-size-limited]'));
  assert.ok((await view(box)).width < 1);
  await escape();
  await release(opposite);
  assert.deepEqual(await read(), resized);
  assert.equal(await visible(readout), false);
  await saveDocument();
  await reopenSavedOffice(drawings, paper(1));
  assert.deepEqual(await read(), resized);
  if (savedChecklistSamples) copyFileSync(join(project, drawings), join(savedChecklistSamples, 'resized-rotated-reopened.pptx'));
  await edit();
  const shown = await shownGeometry(context, '4', 'pptx-040-rotated-reopened-slideshow');
  const slideSize = (await deck()).slideSize;
  assert.ok(Math.abs(shown.angle - resized.rotation) < .001);
  assert.ok(Math.abs(shown.width - resized.bounds.width / slideSize.width * shown.paper.width) < 1);

  await toggleMax(false);
  await openOffice(basename(group), paper(1));
  await edit();
  await hit('open the slide with the reflected non-uniform group', '.office-nav [data-slide-number="2"]');
  await paint(2);
  const groupModel = (await deck()).slides[1].elements.find(item => item.type === 'group');
  const child = object(groupModel.children[0].id, 2);
  const childPoint = await mousePoint(child);
  await press(childPoint);
  await release(childPoint);
  assert.ok(await visible(object(groupModel.id, 2) + '.office-active-object'));
  await press(childPoint);
  await release(childPoint);
  await until(() => visible(child + '.office-active-object'), 'enter the mirrored group and select the child');
  await settle();
  const transformed = await view(child);
  assertHandles(transformed);
  await shot('pptx-033-non-uniform-group-handles');
  passed('PPTX-002 PPTX-033 fixed hit dimensions at multiple zoom levels and inside a mirrored group');

  await toggleMax(false);
  await openOffice(flow, paper(1));
  await edit();
  const textBox = object('4');
  await select(textBox);
  const textShape = async () => (await deck()).slides[0].elements.find(item => item.id === '4');
  const originalText = await textShape();
  const glyphLines = () => evaluate(`(() => {
    const positions = new Set();
    for (const run of ${ui(textBox)}.querySelectorAll('[data-slide-text-offset]')) {
      const range = document.createRange();
      range.selectNodeContents(run);
      for (const rect of range.getClientRects()) if (rect.width > 0) positions.add(Math.round(rect.y));
    }
    return positions.size;
  })()`);
  const lines = await glyphLines();
  const layout = await view(textBox);
  const right = await mousePoint(handle(textBox, 'e'));
  const narrow = offset(right, -layout.width * .36, -38);
  await press(right);
  await dragTo(narrow);
  const wrapped = await until(async () => { const count = await glyphLines(); return count > lines && count }, 'reflow text during width-only resizing');
  const reflow = await view(textBox);
  close(layout.grips.w, reflow.grips.w);
  assert.equal(reflow.height, layout.height);
  await release(narrow);
  await until(async () => (await textShape()).bounds.width < originalText.bounds.width, 'write the narrower native text box');
  await paint();
  const wrappedText = await textShape();
  assert.equal(wrappedText.bounds.height, originalText.bounds.height);
  assert.equal(wrappedText.text, originalText.text);
  await history(transform(originalText), transform(wrappedText), async () => transform(await textShape()));
  await saveDocument();
  await reopenSavedOffice(flow, paper(1));
  assert.deepEqual(transform(await textShape()), transform(wrappedText));
  await edit();
  const shownText = await shownGeometry(context, '4', 'pptx-035-native-width-reopened-slideshow');
  assert.ok(shownText.text.includes('北岸巡検'));
  const flowSize = (await deck()).slideSize;
  assert.ok(Math.abs(shownText.width - wrappedText.bounds.width / flowSize.width * shownText.paper.width) < 1);
  assert.ok(Math.abs(shownText.height - wrappedText.bounds.height / flowSize.height * shownText.paper.height) < 1);
  if (savedChecklistSamples) {
    copyFileSync(join(project, flow), join(savedChecklistSamples, 'wrap-resized-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'slide-handles-proof.json'), JSON.stringify({
      levels, belowWrap, aboveWrap, rotated, resized, free, proportional, centered, fromCenter, withoutAlt,
      transformed, shown, shownText, linesBefore: lines, linesAfter: wrapped, textBounds: [originalText.bounds, wrappedText.bounds],
    }, null, 2));
  }
  passed('PPTX-035 fixed opposite edge, live native reflow and save/reopen');
}

export async function checkPptxResizePolicyDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, mousePoint, openOffice, passed, project, reopenSavedOffice,
    resize, saveDocument, savedChecklistSamples, shot, ui, until } = context;
  const deck = async () => (await host.runtime.dispatch('document.preview',
    { id: await activeDocument(), view: 'workbench' })).content.presentation;
  const items = async () => (await deck()).slides[0].elements;
  const model = async id => (await items()).find(item => item.id === id);
  const paint = async () => {
    const { revision } = await host.runtime.dispatch('document.status', { id: await activeDocument() });
    await until(() => evaluate(`${ui(paper(1))}?.dataset.documentRevision === ${JSON.stringify(String(revision))}`),
      'display the saved native transform revision');
    await evaluate('new Promise(done => requestAnimationFrame(() => requestAnimationFrame(done)))');
  };
  const pointer = (type, point) => call('Input.dispatchMouseEvent', {
    type, ...point, button: 'left',
    buttons: type === 'mouseReleased' ? 0 : 1, clickCount: 1,
  });
  const replay = async (id, previous, next) => {
    for (const [label, expected] of [['撤销', previous], ['重做', next]]) {
      await hit(label + ' the native resize', button('.office-quick-actions', label));
      await until(async () => JSON.stringify(transform(await model(id))) === JSON.stringify(transform(expected)), 'match native resize history');
      await paint();
    }
  };
  const select = async id => {
    await hit('select the native picture', object(id));
    await paint();
  };
  const dragHandle = async (id, direction, delta) => {
    const start = await mousePoint(handle(object(id), direction));
    const end = offset(start, delta.x, delta.y);
    await pointer('mousePressed', start);
    await pointer('mouseMoved', end);
    return () => pointer('mouseReleased', end);
  };
  await resize(1640, 950);
  await openOffice(policies, paper(1));
  await hit('enter the slide editor', '.document-mode[aria-label="编辑"]');
  await paint();
  await hit('fit the native slide page in the Dock', button('.slide-status-tools', '适应整页'));
  const image = '9';
  const picture = await model(image);
  assert.equal(picture.type, 'image');
  assert.equal(picture.locks?.noChangeAspect, undefined);
  await select(image);
  await (await dragHandle(image, 'se', { x: -34, y: -3 }))();
  const proportional = await until(async () => {
    const item = await model(image);
    return item.bounds.width < picture.bounds.width && item;
  }, 'apply the picture aspect policy to an unlocked native file');
  assert.ok(Math.abs(proportional.bounds.height - picture.bounds.height * proportional.bounds.width / picture.bounds.width) <= 1);
  await paint();
  await replay(image, picture, proportional);
  await hit('view the native property controls', '.document-ribbon [role=tab][aria-label="视图"]');
  await hit('show the picture properties', button('.document-ribbon', '属性窗格'));
  await hit('turn off the default picture aspect', '.office-slide-geometry-fields button[aria-label="锁定宽高比"][aria-pressed="true"]');
  await until(async () => (await model(image)).locks?.noChangeAspect === false, 'write the explicit picture unlock');
  await paint();
  await hit('close the side pane for direct picture editing', button('.office-properties:not([hidden])', '关闭窗格'));
  await paint();
  await (await dragHandle(image, 'e', { x: -21, y: 15 }))();
  const stretched = await until(async () => {
    const item = await model(image);
    return item.bounds.width < proportional.bounds.width && item;
  }, 'resize the explicitly unlocked picture along one axis');
  assert.equal(stretched.bounds.height, proportional.bounds.height);
  assert.equal(stretched.bounds.x, proportional.bounds.x);
  await paint();
  await replay(image, proportional, stretched);
  passed('PPTX-036 default picture aspect and explicit free sizing');

  await hit('show Insert tools', '.document-ribbon [role=tab][aria-label="插入"]');
  await hit('choose a native shape tool', button('.document-ribbon', '形状'));
  await hit('pick the editable ellipse', '[role=menuitem][aria-label="椭圆"]');
  const slide = await evaluate(`${ui(paper(1))}.getBoundingClientRect().toJSON()`);
  const empty = { x: slide.left + slide.width * .25, y: slide.top + slide.height * .28 };
  const end = offset(empty, slide.width * .16, slide.height * .1);
  await pointer('mousePressed', empty);
  await pointer('mouseMoved', end);
  await pointer('mouseReleased', end);
  const ellipse = await until(async () => (await items()).find(item => item.geometry?.preset === 'ellipse' && !item.text),
    'insert the native empty shape through the visual tool');
  await paint();
  const left = await mousePoint(handle(object(ellipse.id), 'nw'));
  const right = await mousePoint(handle(object(ellipse.id), 'se'));
  const crossed = { x: left.x - 36, y: right.y + 13 };
  await pointer('mousePressed', right);
  await pointer('mouseMoved', crossed);
  const preview = await mousePoint(handle(object(ellipse.id), 'se'));
  close(crossed, preview);
  close(left, await mousePoint(handle(object(ellipse.id), 'nw')));
  await shot('pptx-038-shape-flip-crossing-preview');
  await pointer('mouseReleased', crossed);
  const flipped = await until(async () => {
    const item = await model(ellipse.id);
    return item.flipHorizontal === true && item.bounds.width > 0 && item;
  }, 'commit the mirrored native shape with positive extents');
  assert.equal(flipped.bounds.x + flipped.bounds.width, ellipse.bounds.x);
  assert.ok(flipped.bounds.height > ellipse.bounds.height);
  await paint();
  await replay(ellipse.id, ellipse, flipped);
  await saveDocument();
  await reopenSavedOffice(policies, paper(1));
  assert.deepEqual(transform(await model(ellipse.id)), transform(flipped));
  assert.deepEqual(transform(await model(image)), transform(stretched));
  assert.equal((await model(image)).locks.noChangeAspect, false);
  await hit('edit the reopened slide', '.document-mode[aria-label="编辑"]');
  await paint();
  const shown = await shownGeometry(context, ellipse.id, 'pptx-038-reopened-ellipse-slideshow');
  assert.equal(shown.reflected, true);
  if (savedChecklistSamples) {
    copyFileSync(join(project, policies), join(savedChecklistSamples, 'resize-policies-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'resize-policies-proof.json'), JSON.stringify({
      image: [picture.bounds, proportional.bounds, stretched.bounds], ellipse: [transform(ellipse), transform(flipped)], shown,
    }, null, 2));
  }
  passed('PPTX-038 mirrored visual handle, native undo and redo, and saved transform');
}
