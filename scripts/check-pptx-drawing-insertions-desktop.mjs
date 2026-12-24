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
import { commitSlideText, enterSlideFormat, selectSlideText, slideFormatInput, slideTextEditor } from './check-pptx-text-input.mjs';
import assert from 'node:assert/strict';
import { copyFileSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { slidePreviewWritesWhileStill } from './check-pptx-frame-scheduling-desktop.mjs';

const fixtures = 'pptx-20-object-painters-and-drawing.pptx';
export const pptxDrawingInsertionFixtures = [fixtures];
const paper = number => `.document-body .slide-surface[data-document-page="${number}"]:not([hidden])`;
const button = caption => `button[aria-label=${JSON.stringify(caption)}]`;

export async function checkPptxDrawingInsertionsDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, mouseClick, openOffice, passed, project, reopenSavedOffice,
    resize, saveDocument, savedChecklistSamples, shot, toggleMax, ui, until, valueOf } = context;
  const path = join(project, fixtures);
  const original = unzipSync(readFileSync(path));
  const view = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument(), view: 'workbench' })).content.presentation;
  const body = id => `${paper(2)} [data-slide-shape="${id}"]`;
  const coldShape = id => `${paper(2)} [data-slide-text-object="slide:${id}"]`;
  const connectorPath = ' svg.office-slide-connector > path[d]';
  const tab = caption => '[role=tab][aria-label=' + JSON.stringify(caption) + ']';
  const key = async (key, windowsVirtualKeyCode) => {
    for (const type of ['keyDown', 'keyUp']) await call('Input.dispatchKeyEvent', { type, key, code: key, windowsVirtualKeyCode });
  };
  const focus = selector => until(() => evaluate(`document.activeElement === ${ui(selector)}`), 'focus ' + selector);
  const history = name => hit(name, '.office-quick-actions ' + button(name) + ':not(:disabled)');
  const physicalClick = async point => {
    for (const type of ['mousePressed', 'mouseReleased']) {
      await call('Input.dispatchMouseEvent', { type, ...point, button: 'left', clickCount: 1 });
    }
  };
  const drag = async (startX, startY, endX, endY, preview) => {
    const rect = await evaluate(`${ui(paper(2))}.getBoundingClientRect().toJSON()`);
    const start = { x: rect.left + rect.width * startX, y: rect.top + rect.height * startY };
    const end = { x: rect.left + rect.width * endX, y: rect.top + rect.height * endY };
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...start, button: 'left', buttons: 1, clickCount: 1 });
    try {
      if (startX !== endX || startY !== endY) {
        await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...end, button: 'left', buttons: 1 });
      }
      await preview?.(rect);
    } finally {
      await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...end, button: 'left', clickCount: 1 });
    }
  };

  await resize(1740, 1050);
  await openOffice(fixtures, paper(1));
  await hit('enter the editable drawing canvas', button('编辑') + '.document-mode');
  const shadowBody = paper(1) + ' [data-slide-shape="4"]';
  const shadowHit = await until(() => evaluate(`(() => {
    const shape = ${ui(shadowBody)}, vector = shape?.querySelector('svg[data-shape-shadow]');
    if (!vector) return;
    const rect = shape.getBoundingClientRect(), y = rect.top + rect.height * .65;
    const fill = { x: rect.left + rect.width * .8, y }, shadow = { x: rect.right + 5, y };
    const owner = point => document.elementFromPoint(point.x, point.y)?.closest('[data-slide-shape]')?.dataset.slideShape ?? '';
    return { fill, shadow, fillOwner: owner(fill), shadowOwner: owner(shadow), filter: getComputedStyle(vector).filter };
  })()`), 'measure the native outline and the painted shadow beyond it');
  assert.match(shadowHit.filter, /drop-shadow/u);
  assert.equal(shadowHit.fillOwner, '4');
  assert.equal(shadowHit.shadowOwner, '');
  await physicalClick(shadowHit.fill);
  await until(() => evaluate(`Boolean(${ui(shadowBody + '.office-active-object')})`), 'select the shape via its fill');
  const status = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
  const beforeShadow = await status();
  await physicalClick(shadowHit.shadow);
  await until(() => evaluate(`!${ui(shadowBody + '.office-active-object')}`), 'leave the filled shape unselected when clicking its projected shadow');
  assert.equal((await status()).revision, beforeShadow.revision);
  await shot('pptx-016-native-shadow-outside-object-outline');
  await hit('choose the second slide', '.office-nav [data-slide-number="2"]');
  await until(() => evaluate(`Boolean(${ui(paper(2))})`), 'display the second slide');
  const existing = (await view()).slides[1].elements;
  const authored = new Set(existing.map(shape => shape.id));
  const inserted = async predicate => (await view()).slides[1].elements.find(shape => !authored.has(shape.id) && predicate(shape));
  await hit('show the insert ribbon', tab('插入'));
  const textTool = '.document-ribbon ' + button('文本框');
  const drawingMode = '.document-body[data-slide-draw-tool="textBox"]';
  const placement = paper(2) + ' [data-slide-text-placement]';
  const input = placement + ' ' + slideTextEditor;
  const prior = body(existing.find(shape => shape.type === 'shape' && !shape.hidden).id);
  await hit('select an existing native object before drawing', prior);
  const prepare = async () => {
    await hit('show the drawing toolbar', tab('插入'));
    await hit('arm text box placement', textTool);
    await until(() => evaluate('Boolean(' + ui(drawingMode) + ')'), 'enable native text placement');
  };
  const gone = () => until(() => evaluate('!' + ui(placement)), 'remove the unconfirmed text box');
  const beforePlacement = await status();
  const assertPristine = async () => {
    const state = await status();
    assert.equal(await inserted(() => true), undefined);
    assert.deepEqual([state.revision, state.cursor, state.dirty], [beforePlacement.revision, beforePlacement.cursor, beforePlacement.dirty]);
  };
  await prepare();
  await evaluate(ui(textTool) + '.focus()');
  await key('Escape', 27);
  await until(() => evaluate('!' + ui(drawingMode)), 'cancel text placement before creating a drawing');
  await assertPristine();
  await prepare();
  await drag(.13, .67, .13, .67);
  await focus(input);
  await assertPristine();
  const defaultBounds = await evaluate(`${ui(placement)}.getBoundingClientRect().toJSON()`);
  assert.ok(Math.abs(defaultBounds.width - 180) < 1 && Math.abs(defaultBounds.height - 40) < 1, JSON.stringify(defaultBounds));
  await shot('pptx-082-unconfirmed-default-text-box');
  await key('Escape', 27);
  await gone();
  await assertPristine();
  await focus(prior + '.office-active-object');
  await prepare();
  await drag(.15, .70, .15, .70);
  await focus(input);
  await call('Input.insertText', { text: 'temporary' });
  await evaluate(selectSlideText(ui(input), 0, 'temporary'.length));
  await key('Backspace', 8);
  await commitSlideText(context);
  await gone();
  await assertPristine();
  await prepare();
  await drag(.19, .72, .19, .72);
  await focus(input);
  await mouseClick('.office-nav [data-slide-number="1"]');
  await until(() => evaluate('Boolean(' + ui(paper(1)) + ')'), 'leave the slide with an empty placement');
  await hit('return to the slide where the empty drawing was placed', '.office-nav [data-slide-number="2"]');
  await gone();
  await assertPristine();

  await hit('restore the original selected object', prior);
  await prepare();
  await drag(.10, .65, .38, .82);
  await focus(input);
  await mouseClick(tab('开始'));
  const chooseFormat = async (label, value) => {
    await enterSlideFormat(context, slideFormatInput(label), value);
    await focus(input);
  };
  await chooseFormat('字体', 'Georgia');
  await chooseFormat('字号', '28');
  const wording = 'Confirm the dispatch seal';
  await call('Input.insertText', { text: wording });
  const start = wording.indexOf('dispatch');
  await evaluate(selectSlideText(ui(input), start, start + 'dispatch'.length));
  await until(() => evaluate(`Boolean(${ui('.document-ribbon ' + button('加粗') + ':not(:disabled)')})`), 'enable formatting for the placed text range');
  await mouseClick('.document-ribbon ' + button('加粗'));
  await focus(input);
  assert.equal(await evaluate('window.getSelection().toString()'), 'dispatch');
  await mouseClick('.document-ribbon ' + button('居中'));
  const indent = '.form-popover input[aria-label="左缩进（pt）"]';
  await mouseClick('.document-ribbon ' + button('段落缩进'));
  await focus(indent);
  await valueOf(indent, '46');
  await key('Escape', 27);
  await focus(input);
  assert.equal(await evaluate('window.getSelection().toString()'), 'dispatch');
  await mouseClick('.document-ribbon ' + button('段落缩进'));
  await focus(indent);
  await valueOf(indent, '24');
  await evaluate(ui('.form-popover form') + '.requestSubmit()');
  await focus(input);
  assert.equal(await evaluate('window.getSelection().toString()'), 'dispatch');
  assert.deepEqual(await evaluate(`(() => {
    const text = ${ui(input)};
    const paragraph = text.querySelector('.slide-text-paragraph');
    const run = [...text.querySelectorAll('[data-slide-text-offset]')].find(run => run.textContent === 'dispatch');
    return [getComputedStyle(paragraph).textAlign, getComputedStyle(run).fontWeight, run.style.fontFamily.includes('Georgia')];
  })()`), ['center', '700', true]);
  await assertPristine();
  await shot('pptx-082-placed-text-live-format');
  const id = await activeDocument();
  await evaluate(`(() => {
    const fetch = window.fetch;
    const probe = window.pptxPlacementProbe = { writes: [], restore() { window.fetch = fetch } };
    window.fetch = async (url, init) => {
      const action = url === '/api/action' && typeof init?.body === 'string' && JSON.parse(init.body);
      if (action?.action !== 'document.command' || action.args.id !== ${JSON.stringify(id)}
        || action.args.command?.kind !== 'presentation.addTextShape') return fetch(url, init);
      probe.writes.push(action.args.command);
      return new Response(JSON.stringify({ error: 'Controlled text box write failure' }),
        { status: 503, headers: { 'Content-Type': 'application/json' } });
    };
  })()`);
  let rejected;
  const recovery = '.slide-draft-status:not([hidden])';
  try {
    await commitSlideText(context);
    await until(() => evaluate(`Boolean(${ui(recovery)}) && ${ui('#notice')}?.textContent.includes('Controlled text box write failure')`),
      'retain a rejected placement for recovery');
    await assertPristine();
    await until(() => evaluate(`Boolean(${ui(prior + '.office-active-object')})`), 'restore the original selection on a rejected placement');
    rejected = await evaluate('window.pptxPlacementProbe.writes');
    assert.equal(rejected.length, 1);
  } finally {
    await evaluate('window.pptxPlacementProbe?.restore(); delete window.pptxPlacementProbe');
  }
  await hit('open the retained text-box draft', recovery);
  await hit('choose the saved placement', '.menu [role=menuitem][aria-haspopup="menu"]');
  await hit('restore the same box and formatted draft', '.menu ' + button('继续编辑'));
  await focus(input);
  assert.equal(await evaluate(`${ui(input)}.textContent`), wording);
  assert.equal(await evaluate('window.getSelection().toString()'), 'dispatch');
  await assertPristine();
  await commitSlideText(context);
  const text = await until(async () => {
    const shape = await inserted(item => item.textBox && item.text === wording);
    if (!shape) return;
    const { revision } = await host.runtime.dispatch('document.status', { id: await activeDocument() });
    return await evaluate(`${ui(paper(2))}?.dataset.documentRevision === ${JSON.stringify(String(revision))}
      && ${ui(body(shape.id))}?.textContent === ${JSON.stringify(wording)}`) && shape;
  }, 'display the text typed into the new native box');
  assert.equal((await status()).cursor, beforePlacement.cursor + 1);
  const paragraph = text.textBody.paragraphs[0];
  assert.equal(paragraph.alignment, 'center');
  assert.equal(paragraph.marginLeft, 24);
  assert.deepEqual(paragraph.runs.map(run => [run.text, run.fontFamily, run.fontSize, Boolean(run.bold)]),
    [['Confirm the ', 'Georgia', 28, false], ['dispatch', 'Georgia', 28, true], [' seal', 'Georgia', 28, false]]);
  await until(() => evaluate(`!${ui(recovery)}`), 'clear the placement recovery record after the successful retry');
  await history('撤销');
  await until(async () => !(await inserted(() => true)), 'undo the box and its styled text in one transaction');
  assert.equal((await status()).cursor, beforePlacement.cursor);
  await until(() => evaluate(`Boolean(${ui(prior + '.office-active-object')})`), 'restore the selected object before placement');
  await history('重做');
  await until(async () => (await inserted(shape => shape.id === text.id))?.text === wording, 'redo the original styled box');
  await until(() => evaluate(`Boolean(${ui(body(text.id) + '.office-active-object')})`), 'restore the selected text box after redo');
  assert.equal((await status()).cursor, beforePlacement.cursor + 1);
  const presetMode = '.document-body[data-slide-draw-tool="preset"]';
  const outline = paper(2) + ' > .office-slide-marquee';
  const armPreset = async name => {
    await hit('choose the insert ribbon for shapes', tab('插入'));
    await hit('open insertable preset shapes', '.document-ribbon ' + button('形状'));
    await hit('pick the ' + name + ' preset', `[role=menuitem][aria-label="${name}"]`);
    await until(() => evaluate(`Boolean(${ui(presetMode)})`), 'activate the preset drawing tool');
    await focus(paper(2));
    const pointer = await evaluate(`(() => {
      const b = ${ui(body(text.id))}.getBoundingClientRect();
      const target = document.elementFromPoint(b.left + b.width / 2, b.top + b.height / 2);
      return target ? { cursor: getComputedStyle(target).cursor, canvas: target === ${ui(paper(2))} } : undefined;
    })()`);
    assert.deepEqual(pointer, { cursor: 'crosshair', canvas: true });
  };
  const beforePresets = await status();
  const assertPresetUnwritten = async () => {
    assert.equal(await inserted(shape => shape.id !== text.id), undefined);
    const state = await status();
    assert.deepEqual([state.revision, state.cursor, state.dirty], [beforePresets.revision, beforePresets.cursor, beforePresets.dirty]);
    assert.equal(await evaluate(`Boolean(${ui(body(text.id) + '.office-active-object')})`), true);
  };
  const canceled = () => until(() => evaluate(`!${ui(presetMode)} && !${ui(outline)}`), 'dismiss the preset tool and its preview');
  const liveOutline = (rect, width, height) => until(() => evaluate(`(() => {
    const size = ${ui(outline)}?.getBoundingClientRect().toJSON();
    return size && Math.abs(size.width - ${rect.width * width}) < 2 && Math.abs(size.height - ${rect.height * height}) < 2 && size;
  })()`), 'paint a rubber-band box using the pointer endpoints');

  await armPreset('矩形');
  await key('Escape', 27);
  await canceled();
  await assertPresetUnwritten();
  await armPreset('矩形');
  let canceledOutline;
  await drag(.09, .31, .26, .47, async rect => {
    canceledOutline = await liveOutline(rect, .17, .16);
    await assertPresetUnwritten();
    await shot('pptx-058-preset-preview-before-escape');
    await key('Escape', 27);
    await canceled();
  });
  await assertPresetUnwritten();
  const shownPreset = preset => until(async () => {
    const shape = await inserted(item => item.id !== text.id && item.geometry?.preset === preset);
    return shape && await evaluate(`Boolean(${ui(body(shape.id) + '.office-active-object')})`) && shape;
  }, 'select the newly inserted native ' + preset);
  await armPreset('矩形');
  const clickPage = await evaluate(`${ui(paper(2))}.getBoundingClientRect().toJSON()`);
  await drag(.63, .31, .63, .31);
  const rectangle = await shownPreset('rect');
  await canceled();
  const size = (await view()).slideSize;
  assert.ok(Math.abs(rectangle.bounds.width / size.width * clickPage.width - 110) < 1);
  assert.ok(Math.abs(rectangle.bounds.height / size.height * clickPage.height - 65) < 1);
  await shot('pptx-058-default-rectangle-selected');
  await history('撤销');
  await until(async () => !(await inserted(item => item.id === rectangle.id)), 'undo the default-sized preset');
  assert.equal((await status()).cursor, beforePresets.cursor);
  await history('重做');
  assert.equal((await shownPreset('rect')).id, rectangle.id);
  assert.equal((await status()).cursor, beforePresets.cursor + 1);

  await hit('restore the text selection reference', body(text.id));
  await armPreset('椭圆');
  const canvasViewport = () => evaluate(`(() => {
    const page = ${ui(paper(2))}, view = page.closest('.document-body');
    return { page: page.getBoundingClientRect().toJSON(), body: view.getBoundingClientRect().toJSON(),
      scrollTop: view.scrollTop, scrollLeft: view.scrollLeft, scrollHeight: view.scrollHeight,
      clientHeight: view.clientHeight, clientWidth: view.clientWidth,
      anchor: Object.keys(localStorage).filter(key => key.endsWith(':edit-mode:viewport'))
        .map(key => JSON.parse(localStorage.getItem(key))).find(item => item?.slideId === page.dataset.slideId),
      workspaceTop: page.parentElement.getBoundingClientRect().top };
  })()`);
  let ellipseOutline, previewViewport, idleOutlineWrites;
  await drag(.09, .31, .26, .47, async rect => {
    ellipseOutline = await liveOutline(rect, .17, .16);
    previewViewport = await canvasViewport();
    idleOutlineWrites = await slidePreviewWritesWhileStill(context, outline);
    assert.equal(idleOutlineWrites, 0);
    assert.equal(await inserted(item => item.geometry?.preset === 'ellipse'), undefined);
  });
  const ellipse = await shownPreset('ellipse');
  await canceled();
  const ellipsePage = previewViewport.page;
  const finalEllipse = { x: ellipse.bounds.x / size.width * ellipsePage.width,
    y: ellipse.bounds.y / size.height * ellipsePage.height,
    width: ellipse.bounds.width / size.width * ellipsePage.width,
    height: ellipse.bounds.height / size.height * ellipsePage.height };
  const lastOutline = { x: ellipseOutline.x - ellipsePage.left, y: ellipseOutline.y - ellipsePage.top,
    width: ellipseOutline.width, height: ellipseOutline.height };
  for (const axis of Object.keys(finalEllipse)) assert.ok(Math.abs(finalEllipse[axis] - lastOutline[axis]) <= 1,
    JSON.stringify({ axis, finalEllipse, ellipseOutline, ellipsePage, lastOutline }));
  const releasedEllipse = await evaluate(`${ui(body(ellipse.id))}.getBoundingClientRect().toJSON()`);
  const releasedViewport = await canvasViewport();
  for (const axis of Object.keys(finalEllipse)) assert.ok(Math.abs(releasedEllipse[axis] - ellipseOutline[axis]) <= 1,
    JSON.stringify({ axis, releasedEllipse, ellipseOutline, previewViewport, releasedViewport }));
  await history('撤销');
  await until(async () => !(await inserted(item => item.id === ellipse.id)), 'undo the dragged preset');
  assert.equal((await status()).cursor, beforePresets.cursor + 1);
  await history('重做');
  assert.equal((await shownPreset('ellipse')).id, ellipse.id);
  assert.equal((await status()).cursor, beforePresets.cursor + 2);

  await hit('draw a connector', '.document-ribbon ' + button('连接线'));
  await drag(.76, .68, .49, .83);
  const connector = await until(async () => {
    const shape = await inserted(item => item.type === 'connector');
    return shape && await evaluate(`Boolean(${ui(body(shape.id) + connectorPath)})`) && shape;
  }, 'display the newly drawn connector');
  assert.deepEqual([connector.flipHorizontal, connector.flipVertical], [true, false]);
  const route = await evaluate(`(() => {
    const path = ${ui(body(connector.id) + connectorPath)};
    const length = path.getTotalLength(), matrix = path.getScreenCTM();
    const midpoint = path.getPointAtLength(length / 2).matrixTransform(matrix);
    const adjacent = path.getPointAtLength(length * .51).matrixTransform(matrix);
    const dx = adjacent.x - midpoint.x, dy = adjacent.y - midpoint.y;
    const distance = Math.hypot(dx, dy);
    const hitAt = offset => {
      const point = { x: midpoint.x - dy / distance * offset, y: midpoint.y + dx / distance * offset };
      const target = document.elementFromPoint(point.x, point.y);
      return { point, id: target?.closest('[data-slide-shape]')?.dataset.slideShape ?? '',
        stroke: Boolean(target?.closest('.office-slide-stroke-hit')) };
    };
    return { near: hitAt(3), far: hitAt(9) };
  })()`);
  assert.deepEqual([route.near.id, route.near.stroke], [connector.id, true]);
  assert.notEqual(route.far.id, connector.id);
  const beforeLineHits = await status();
  await physicalClick(route.far.point);
  await until(() => evaluate(`!${ui(body(connector.id) + '.office-active-object')}`), 'reject the point nine DIP away from the diagonal connector');
  await physicalClick(route.near.point);
  await until(() => evaluate(`Boolean(${ui(body(connector.id) + '.office-active-object')})`), 'select the connector three DIP from its rendered line');
  assert.equal((await status()).revision, beforeLineHits.revision);
  await shot('pptx-016-connector-with-distance-hit');
  const deck = await view();
  assert.ok(Math.abs(text.bounds.width / size.width - .28) < .003);
  assert.ok(Math.abs(ellipse.bounds.width / size.width - .17) < .003);
  assert.ok(Math.abs(connector.bounds.width / size.width - .27) < .003);
  await saveDocument();

  const saved = unzipSync(readFileSync(path));
  assert.deepEqual(Object.keys(saved).sort(), Object.keys(original).sort());
  assert.deepEqual(Object.keys(saved).filter(part => Buffer.compare(saved[part], original[part]) !== 0), [deck.slides[1].partPath]);
  await reopenSavedOffice(fixtures, paper(1));
  await hit('show the whole saved slide', '.document-reading-controls ' + button('单页查看'));
  await valueOf('select.slide-picker', '2');
  await until(() => evaluate(`Boolean(${ui(coldShape(text.id))}?.textContent.includes(${JSON.stringify(wording)}) &&
    ${ui(coldShape(rectangle.id))} && ${ui(coldShape(ellipse.id) + ' svg[data-geometry="ellipse"] > path[d]')} &&
    ${ui(coldShape(connector.id) + connectorPath)})`), 'draw the persisted native shapes after reopening');
  for (const shape of [text, rectangle, ellipse, connector]) {
    const reopened = await inserted(item => item.id === shape.id);
    assert.deepEqual(reopened.bounds, shape.bounds);
  }
  const reopenedText = await inserted(shape => shape.id === text.id);
  assert.equal(reopenedText.textBody.paragraphs[0].marginLeft, 24);
  assert.equal(reopenedText.textBody.paragraphs[0].runs[1].bold, true);
  assert.deepEqual(reopenedText.textBody.paragraphs[0].runs.map(run => run.fontFamily), ['Georgia', 'Georgia', 'Georgia']);
  await shot('pptx-20-native-drawings-cold-reopened');
  await hit('return to the presentation editor', button('编辑') + '.document-mode');
  await until(() => evaluate(`Boolean(${ui('.document-mode[aria-label="只读"]:not([aria-busy])')})`), 'settle the saved deck editor');
  await hit('select the saved text box slide', '.office-nav [data-slide-number="2"]');
  const nativePage = (await view()).slides[1];
  await until(() => evaluate(`${ui(paper(2))}?.dataset.slideId === ${JSON.stringify(nativePage.id)}
    && Boolean(${ui('.office-nav [data-slide-number="2"][aria-current="page"]')})`), 'activate the correct saved slide before show');
  await hit('open the slideshow tab', tab('放映'));
  await mouseClick('.document-ribbon ' + button('从当前页放映'));
  const stage = '.office-slideshow[open] .office-slideshow-viewport .slide-surface';
  try {
    await until(() => evaluate(`${ui(stage)}?.dataset.slideId === ${JSON.stringify(nativePage.id)}
      && ${ui(stage)}?.textContent.includes(${JSON.stringify(wording)})`), 'show the saved box in the actual slideshow');
  } catch (cause) {
    await shot('pptx-082-slideshow-diagnostic');
    const state = await evaluate(`({
      stage: ${ui(stage)}?.dataset.slideId, text: ${ui(stage)}?.textContent,
      slide: ${ui(paper(2))}?.dataset.slideId, notice: ${ui('#notice')}?.innerText,
    })`);
    throw new Error(JSON.stringify(state), { cause });
  }
  assert.equal(await evaluate(`Boolean(${ui(stage + ' [data-slide-text-placement]')})`), false);
  for (const shape of [rectangle, ellipse]) {
    const bounds = await until(() => evaluate(`(() => {
      const paper = ${ui(stage)};
      const object = paper?.querySelector('[data-presentation-shape="${shape.id}"]');
      if (!object) return;
      const page = paper.getBoundingClientRect(), rect = object.getBoundingClientRect();
      return { x: (rect.left - page.left) / page.width, y: (rect.top - page.top) / page.height,
        width: rect.width / page.width, height: rect.height / page.height };
    })()`), 'draw the saved preset in actual playback');
    for (const [key, dimension] of [['x', 'width'], ['y', 'height'], ['width', 'width'], ['height', 'height']]) {
      assert.ok(Math.abs(bounds[key] - shape.bounds[key] / size[dimension]) < .002, JSON.stringify({ key, bounds }));
    }
  }
  await shot('pptx-082-styled-text-box-in-show');
  await hit('close the slideshow', '.office-slideshow[open] ' + button('关闭'));
  if (savedChecklistSamples) {
    copyFileSync(path, join(savedChecklistSamples, 'pptx-20-desktop-drawing-insertions.pptx'));
    writeFileSync(join(savedChecklistSamples, 'text-placement-proof.json'), JSON.stringify({
      defaultBounds, beforeRevision: beforePlacement.revision, beforeCursor: beforePlacement.cursor, rejected: rejected[0],
      shape: text.id, bounds: reopenedText.bounds, paragraphs: reopenedText.textBody.paragraphs,
    }, null, 2));
    writeFileSync(join(savedChecklistSamples, 'preset-placement-proof.json'), JSON.stringify({
      clickPage, canceledOutline, ellipseOutline, lastOutline, finalEllipse, releasedEllipse, idleOutlineWrites,
      previewViewport, releasedViewport,
      rectangle: rectangle.bounds, ellipse: ellipse.bounds,
    }, null, 2) + '\n');
    writeFileSync(join(savedChecklistSamples, 'connector-and-shadow-hit-proof.json'), JSON.stringify({
      shadow: shadowHit, connector: route,
    }, null, 2) + '\n');
  }
  passed('PPTX-016 clicks on native fill, outside the shadow source, and on either side of the connector hit limit');
  passed('PPTX-058 crosshair, rubber-band preview, Escape before and during drawing, default sizing, history and playback');
  passed('PPTX-UI-008 the preset preview stays still and matches the released native shape');
  passed('PPTX-082 clicks, drags, empty cancellation, formatted input, recovery, history and slideshow');
  passed('PPTX-E125', 'PPTX-E168', 'PPTX-E174');
  await toggleMax(false);
  await resize(1280, 900);
}
