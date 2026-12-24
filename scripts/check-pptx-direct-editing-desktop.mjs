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
import { selectSlideText, slideTextEditor } from './check-pptx-text-input.mjs';
import assert from 'node:assert/strict';
import { copyFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';

const drawings = 'pptx-18-canvas-geometry-and-groups.pptx';
const operations = 'pptx-01-operations-briefing.pptx';
const guides = 'pptx-10-saved-view-and-guides.pptx';
export const pptxDirectEditingFixtures = [drawings, operations, guides];

export async function checkPptxDirectEditingDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, mousePoint, openOffice, project, reopenSavedOffice, resize,
    saveDocument, savedChecklistSamples, shot, toggleMax, ui, until, passed } = context;
  const page = (index = 1) => `.document-body .slide-surface[data-document-page="${index}"]:not([hidden])`;
  const shape = (id, index = 1) => page(index) + ` [data-slide-shape="${id}"]`;
  const nav = index => `.office-nav [data-slide-number="${index}"]`;
  const menu = name => `[role=menuitem][aria-label="${name}"]`;
  const ribbon = '.document-ribbon:not([hidden])';
  const quick = '.office-slide-quick-tools';
  const editing = '.document-mode[aria-label="编辑"]';
  const shown = (selector, label) => until(() => evaluate(`Boolean(${ui(selector)}?.getClientRects().length)`), label);
  const preview = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation;
  const object = async (id, index = 1) => (await preview()).slides[index - 1].elements.find(item => item.id === id);
  const clickOn = async (selector, options = {}) => {
    const { button = 'left', modifiers = 0 } = options;
    const point = options.point ?? await mousePoint(selector);
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...point, button, buttons: button === 'left' ? 1 : 2, clickCount: 1, modifiers });
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...point, button, clickCount: 1, modifiers });
  };
  const clickObject = async (selector, options) => {
    await mousePoint(selector);
    const point = await evaluate(`(() => {
      const { x, y, width, height } = ${ui(selector)}.getBoundingClientRect();
      return { x: x + width * .25, y: y + Math.min(7, height * .15) };
    })()`);
    await clickOn(selector, { ...options, point });
  };
  const key = async (key, windowsVirtualKeyCode) => {
    await call('Input.dispatchKeyEvent', { type: 'keyDown', key, code: key, windowsVirtualKeyCode });
    await call('Input.dispatchKeyEvent', { type: 'keyUp', key, code: key, windowsVirtualKeyCode });
  };
  const drag = async (selector, dx, dy, observe, from) => {
    const start = from ?? await mousePoint(selector);
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...start, button: 'left', buttons: 1, clickCount: 1 });
    for (const step of [.25, .5, .75, 1]) {
      await call('Input.dispatchMouseEvent', { type: 'mouseMoved', x: start.x + dx * step, y: start.y + dy * step, button: 'left', buttons: 1 });
    }
    await observe?.();
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', x: start.x + dx, y: start.y + dy, button: 'left', clickCount: 1 });
  };
  const edit = async () => {
    await hit('enter editing from the default reader', editing);
    await shown(page() + ' [data-slide-shape]', 'editable drawing layer');
  };
  const currentPage = async index => {
    const { revision } = await host.runtime.dispatch('document.status', { id: await activeDocument() });
    await until(() => evaluate(`${ui(page(index))}?.dataset.documentRevision === ${JSON.stringify(String(revision))}`),
      'render the current revision of slide ' + index);
  };
  const go = async index => {
    await hit('navigate to slide ' + index, nav(index));
    await currentPage(index);
  };
  const positionChanges = (before, after) => [after.x - before.x, after.y - before.y];
  const settle = async (index = 1) => {
    // Committing the AST may precede the matching page projection. Use that
    // revision for pointer targeting, then wait for the frame to be laid out.
    await currentPage(index);
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
  };

  await resize(1620, 970);
  await openOffice(drawings, page());
  await shown('.document-reading-controls:not([hidden])', 'PPTX opens in the reader');
  assert.equal(await evaluate(`Boolean(${ui(page() + ' [data-slide-shape]')})`), false);
  await edit();
  await clickObject(shape('4'));
  await shown(quick + ' button[aria-label="图层顺序"]', 'selected object shows a workbench popup');
  await clickObject(shape('4'), { button: 'right' });
  await shown(menu('编辑文字'), 'right-click has object editing commands');
  await shown(menu('添加到会话'), 'right-click retains the workbench reference action');
  await key('Escape', 27);
  await clickObject(shape('5'), { modifiers: 8 });
  await shown(quick + ' button[aria-label="对齐对象"]', 'multiple selected shapes show the arrange toolbar');
  assert.deepEqual(await evaluate(`Array.from(${ui(page())}.querySelectorAll('.office-active-object[data-slide-shape]'),
    node => node.dataset.slideShape).sort()`), ['4', '5']);
  const original = [(await object('4')).bounds, (await object('5')).bounds];
  const originalSlide = (await preview()).slides[0];
  const layerOrder = originalSlide.elements.map(drawing => drawing.id);
  const active = await activeDocument();
  const currentRevision = () => host.runtime.dispatch('document.status', { id: active });
  const initialRevision = (await currentRevision()).revision;
  const selectionFrame = page() + ' > .office-slide-selection-frame';
  const previewFrame = () => evaluate(`(() => {
    const frame = ${ui(selectionFrame)}?.getBoundingClientRect();
    const drawings = ['4','5'].map(key => document.querySelector(${JSON.stringify(page())} + ' [data-slide-shape="' + key + '"]').getBoundingClientRect());
    const sameBounds = frame && Math.abs(frame.left - Math.min(...drawings.map(box => box.left))) < .65
      && Math.abs(frame.top - Math.min(...drawings.map(box => box.top))) < .65
      && Math.abs(frame.right - Math.max(...drawings.map(box => box.right))) < .65
      && Math.abs(frame.bottom - Math.max(...drawings.map(box => box.bottom))) < .65;
    return { sameBounds: Boolean(sameBounds), x: frame?.left, y: frame?.top };
  })()`);
  const groupStart = await previewFrame();
  assert.equal(groupStart.sameBounds, true);
  const midpoint = selector => evaluate(`(() => {
    const { left, width } = ${ui(selector)}.getBoundingClientRect();
    return left + width / 2;
  })()`);
  const pageCenter = await midpoint(page());
  for (const [selector, label] of [[selectionFrame, 'selection boundary'], [shape('5'), 'primary object']]) {
    const start = await midpoint(selector);
    await drag(shape('4'), pageCenter - start + 1.5, 13, async () => {
      const guide = page() + ' .office-slide-smart-guide[data-orientation="vertical"]';
      await shown(guide, 'align the ' + label + ' to the slide center');
      assert.ok(Math.abs(await midpoint(selector) - pageCenter) <= .65, label);
      assert.equal((await previewFrame()).sameBounds, true);
      assert.equal((await currentRevision()).revision, initialRevision);
      await key('Escape', 27);
    });
  }
  assert.equal((await currentRevision()).revision, initialRevision);
  assert.deepEqual([(await object('4')).bounds, (await object('5')).bounds], original);
  await drag(shape('4'), 46, 55, async () => {
    const draft = await previewFrame();
    assert.ok(draft.sameBounds && draft.x > groupStart.x + 38 && draft.y > groupStart.y + 47, JSON.stringify({ groupStart, draft }));
    assert.equal((await currentRevision()).revision, initialRevision);
    await shot('pptx-044-move-selected-drawings-with-their-frame');
  });
  await until(async () => (await object('5')).bounds.y !== original[1].y, 'the other selected shape moves in the same drag');
  const moved = [(await object('4')).bounds, (await object('5')).bounds];
  assert.deepEqual(positionChanges(original[0], moved[0]), positionChanges(original[1], moved[1]));
  assert.deepEqual((await preview()).slides[0].elements.map(drawing => drawing.id), layerOrder);
  passed('PPTX-044 align the whole selection and the primary object without changing member spacing');
  for (const [label, expected] of [['撤销', original], ['重做', moved]]) {
    await hit(label + ' both drawings in the same move', '.office-quick-actions button[aria-label="' + label + '"]:not(:disabled)');
    await until(async () => JSON.stringify([(await object('4')).bounds, (await object('5')).bounds]) === JSON.stringify(expected),
      label + ' the original pair of drawings');
  }
  await settle();

  await clickObject(shape('4'));
  if (await evaluate(`Boolean(${ui(quick)})`)) await key('Escape', 27);
  const activeBorder = shape('4') + ' > .office-slide-move-border';
  const borderPoint = await evaluate(`(() => {
    const border = ${ui(activeBorder)};
    const { x, bottom, width } = border.getBoundingClientRect();
    const point = { x: x + width * .72, y: bottom + 3 };
    return border.contains(document.elementFromPoint(point.x, point.y)) && point;
  })()`);
  assert.ok(borderPoint, 'the active selection border is draggable three DIP outside the object');
  const peerX = (await object('5')).bounds.x;
  const pageWidth = await evaluate(ui(page()) + '.getBoundingClientRect().width');
  const delta = (peerX - moved[0].x) / (await preview()).slideSize.width * pageWidth;
  await drag(shape('4'), delta + 2, 0, () => shown(page() + ' .office-slide-smart-guide[data-orientation="vertical"]',
    'alignment guide appears while dragging the selection border near another shape'), borderPoint);
  await until(async () => (await object('4')).bounds.x === peerX, 'drag snaps to the other shape edge');
  const aligned = (await object('4')).bounds;
  for (const [label, expected] of [['撤销', moved[0]], ['重做', aligned]]) {
    await hit(label + ' the move from the selection border', '.office-quick-actions button[aria-label="' + label + '"]:not(:disabled)');
    await until(async () => JSON.stringify((await object('4')).bounds) === JSON.stringify(expected), label + ' the border move');
  }
  await settle();

  await clickObject(shape('4'));
  const rotate = shape('4') + ' button.office-slide-rotate-handle';
  await shown(rotate, 'selected shape has a rotation handle');
  await drag(rotate, 43, 14);
  const rotated = await until(async () => {
    const angle = (await object('4')).rotation;
    return Math.abs(angle) > 10 && angle < 180 ? angle : undefined;
  }, 'rotation changes the native transform');
  await settle();
  await hit('select the rotated shape to inspect all resize handles', shape('4'));
  if (await evaluate(`Boolean(${ui(quick)})`)) await key('Escape', 27);
  const borderOwners = await evaluate(`(() => {
    const border = ${ui(activeBorder)};
    const matrix = border.getScreenCTM();
    const projected = (x, y) => new DOMPoint(x, y).matrixTransform(matrix);
    return ['top','right','bottom','left'].map(side => {
      const hits = [24,33,67,76].map(position => {
        const [x,y,ix,iy] = { top: [position,0,position,2], right: [100,position,98,position],
          bottom: [position,100,position,98], left: [0,position,2,position] }[side];
        const at = projected(x,y), interior = projected(ix,iy);
        const dx = at.x - interior.x, dy = at.y - interior.y;
        const distance = Math.hypot(dx, dy);
        const hit = amount => document.elementFromPoint(at.x + dx / distance * amount, at.y + dy / distance * amount);
        const near = hit(3);
        return { near: border.contains(near), outside: border.contains(hit(7)), cursor: near && getComputedStyle(near).cursor };
      });
      return hits.find(hit => hit.near) ?? { side, hits };
    });
  })()`);
  assert.deepEqual(borderOwners, Array.from({ length: 4 }, () => ({ near: true, outside: false, cursor: 'move' })));
  const transformedCursors = ['ew-resize', 'nwse-resize', 'ns-resize', 'nesw-resize'];
  const bearing = (rotated + 90) / 45;
  const expectedCursor = transformedCursors[Math.round(bearing) % 4];
  await until(() => evaluate(`(() => {
    const handles = [...${ui(shape('4'))}.querySelectorAll('.office-slide-resize-handle')];
    const north = handles.find(handle => handle.dataset.direction === 'n');
    return handles.length === 8 && handles.every(handle => handle.getClientRects().length > 0)
      && getComputedStyle(north).cursor === ${JSON.stringify(expectedCursor)};
  })()`), 'paint eight handles with a cursor aligned to the rotated local axis');
  await shot('pptx-033-rotated-resize-cursors');
  passed('PPTX-033 rotated cursor and all eight resize handles');

  const inline = shape('4') + ' ' + slideTextEditor;
  const defocus = () => clickOn('.slide-status-tools:not([hidden]) input[data-zoom]');
  // A click is delivered in whole CSS pixels. The exact middle of the glyph
  // straddles two caret positions, especially on a rotated Retina surface.
  // Exercise both halves with the same integer points for hit testing and input.
  const enterGlyph = async (position, fraction) => {
    await hit('reselect the rotated text shape', shape('4'));
    const glyph = await evaluate(`(() => {
      const node = ${ui(shape('4') + ' [data-slide-text-offset]')}.firstChild;
      const caretCenter = offset => {
        const range = document.createRange();
        range.setStart(node, offset);
        range.collapse(true);
        const rect = range.getBoundingClientRect();
        return { x: rect.left + rect.width / 2, y: rect.top + rect.height / 2 };
      };
      const start = caretCenter(8), end = caretCenter(9);
      const x = Math.round(start.x + (end.x - start.x) * ${fraction});
      const y = Math.round(start.y + (end.y - start.y) * ${fraction});
      const caret = document.caretPositionFromPoint(x, y);
      return { point: { x, y }, position: caret?.offsetNode === node ? caret.offset : -1 };
    })()`);
    assert.equal(glyph.position, position, JSON.stringify(glyph));
    await clickOn(shape('4'), glyph);
    await shown(inline, 'a single click on a rotated glyph enters the inline editor');
    assert.equal(await evaluate(`getComputedStyle(${ui(activeBorder)}).display`), 'none');
    await until(() => evaluate(`document.activeElement === ${ui(inline)} && window.getSelection().isCollapsed
      && window.getSelection().anchorOffset === ${position}`), 'anchor the typing caret at offset ' + position);
    return position;
  };
  await enterGlyph(8, .25);
  await defocus();
  await until(() => evaluate(`!${ui(inline)}`), 'leave the first caret without a change');
  await settle();
  const position = await enterGlyph(9, .75);
  const previous = (await object('4')).text;
  const edited = previous.slice(0, position) + '✓' + previous.slice(position);
  await call('Input.insertText', { text: '✓' });
  await shot('pptx-078-click-and-type');
  await defocus();
  await until(async () => (await object('4')).text === edited, 'commit in-place typing at the original glyph offset');
  const history = action => hit(action, '.office-quick-actions button[aria-label="' + action + '"]:not(:disabled)');
  await history('撤销');
  await until(async () => (await object('4')).text === previous, 'undo direct text entry');
  await history('重做');
  await until(async () => (await object('4')).text === edited, 'redo direct text entry');
  await settle();
  await evaluate(ui(shape('4')) + '.focus()');
  await key('Enter', 13);
  await shown(inline, 'Enter also edits the selected text object');
  await evaluate(selectSlideText(ui(inline), 0, 6));
  await shown(quick + ' button[aria-label="斜体"]', 'text selection shows inline formatting');
  await hit('apply italic to the selected text', quick + ' button[aria-label="斜体"]');
  await until(async () => (await object('4')).textBody.paragraphs[0].runs.some(run => run.text === 'Intake' && run.italic),
    'format modifies only the selected native runs');
  try { await saveDocument() }
  catch (cause) {
    const {revision,dirty,cursor,cleanCursor,astRevision} = await host.runtime.dispatch('document.status',{id:await activeDocument()});
    const controls = await evaluate(`({
      activity:document.querySelector('.slide-activity-status')?.textContent,
      notice:document.querySelector('#notice')?.textContent,
      dirty:!!document.querySelector('.tab[data-active=true] .tab-dirty:not([hidden])'),
      surface:document.querySelector('.document-body .slide-surface')?.dataset.documentRevision,
      editor:!!document.querySelector('[data-slide-inline-editor]'),active:document.activeElement?.className,
      draft:!!document.querySelector('.slide-draft-status:not([hidden])')
    })`);
    throw new Error(JSON.stringify({revision,dirty,cursor,cleanCursor,astRevision,controls}),{cause});
  }
  await reopenSavedOffice(drawings, page());
  const reopened = await preview();
  const reopenedSlide = reopened.slides[0];
  const reopenedDrawings = ['4','5'].map(id => reopenedSlide.elements.find(element => element.id === id));
  assert.equal(reopenedDrawings[0].rotation, rotated);
  assert.deepEqual(reopenedDrawings.map(drawing => drawing.bounds), [aligned, moved[1]]);
  assert.deepEqual(reopenedSlide.elements.map(drawing => drawing.id), layerOrder);
  assert.equal(reopenedSlide.master.partPath, originalSlide.master.partPath);
  assert.equal(reopenedSlide.layout.partPath, originalSlide.layout.partPath);
  assert.equal((await object('4')).text, edited);
  assert.ok((await object('4')).textBody.paragraphs[0].runs.some(run => run.text === 'Intake' && run.italic));
  await shot('pptx-078-direct-text-reopened');
  await edit();
  await hit('switch to the native slideshow tab', ribbon + ' [data-office-tab="show"]');
  await hit('show both saved drawing positions', ribbon + ' button[aria-label="从头放映"]');
  const stage = '.office-slideshow[open] .office-slideshow-viewport .slide-surface';
  await shown(stage + ' [data-presentation-shape="5"]', 'render the reopened drawing pair on the stage');
  const centers = await evaluate(`(() => {
    const stage = ${ui(stage)};
    const { x, y, width, height } = stage.getBoundingClientRect();
    return ['4','5'].map(id => {
      const shape = stage.querySelector('[data-presentation-shape="' + id + '"]').getBoundingClientRect();
      return { x: (shape.x + shape.width / 2 - x) / width, y: (shape.y + shape.height / 2 - y) / height };
    });
  })()`);
  for (const [index, { bounds }] of reopenedDrawings.entries()) {
    assert.ok(Math.abs(centers[index].x - (bounds.x + bounds.width / 2) / reopened.slideSize.width) < .001);
    assert.ok(Math.abs(centers[index].y - (bounds.y + bounds.height / 2) / reopened.slideSize.height) < .001);
  }
  await shot('pptx-019-044-saved-geometry-stage');
  await hit('close the saved slideshow', '.office-slideshow[open] button[aria-label="关闭"]');
  await hit('return the saved presentation to its reader', '.document-mode[aria-label="只读"]');
  await shown('.document-reading-controls:not([hidden])', 'restore the reader before opening the next sample');
  if (savedChecklistSamples) {
    copyFileSync(join(project, drawings), join(savedChecklistSamples, 'border-and-selection-move-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'border-and-selection-move-proof.json'),
      JSON.stringify({ original, moved, aligned, borderPoint, borderOwners, layerOrder, centers }, null, 2) + '\n');
  }
  passed('PPTX-078 rotated glyph entry and Enter');
  passed('PPTX-019 real border move, projected hot zone on four edges and glyph routing');
  await toggleMax(false);

  await openOffice(operations, page());
  await edit();
  await go(3);
  const table = (await preview()).slides[2].elements.find(item => item.type === 'table');
  const border = (axis, index) => shape(table.id, 3) + ` button[data-table-edge="${axis}"][data-index="${index}"]`;
  await shown(border('column', 0), 'table column border can be dragged');
  await drag(border('column', 0), 35, 0);
  const resizedColumns = await until(async () => {
    const next = await object(table.id, 3);
    return next.columns[0].width > table.columns[0].width ? next : undefined;
  }, 'table column is resized by dragging its internal edge');
  assert.equal(resizedColumns.columns[0].width + resizedColumns.columns[1].width, table.columns[0].width + table.columns[1].width);
  assert.equal(resizedColumns.bounds.x, table.bounds.x);
  await settle(3);
  await drag(border('row', 0), 0, 17);
  const resizedRows = await until(async () => {
    const next = await object(table.id, 3);
    return next.rows[0].height > table.rows[0].height ? next : undefined;
  }, 'table row is resized by dragging its internal edge');
  assert.equal(resizedRows.rows[1].height, table.rows[1].height);
  assert.ok(resizedRows.bounds.height > table.bounds.height);

  await go(9);
  const picture = (await preview()).slides[8].elements.find(item => item.type === 'image');
  await clickOn(shape(picture.id, 9));
  const crop = quick + ' [aria-label="在画布上裁剪"]';
  await shown(crop, 'picture toolbar exposes cropping');
  await clickOn(crop);
  const left = shape(picture.id, 9) + ' .office-slide-crop-handle[data-x="left"][data-y="center"]';
  await shown(left, 'picture shows a crop frame');
  await shot('pptx-direct-editing-crop-start');
  await drag(left, 46, 0);
  await shot('pptx-direct-editing-crop-preview');
  assert.deepEqual((await object(picture.id, 9)).crop, picture.crop);
  const applyCrop = quick + ' button[aria-label="应用裁剪"]';
  await shown(applyCrop, 'apply crop remains available after dragging');
  await clickOn(applyCrop);
  const cropped = await until(async () => {
    const next = await object(picture.id, 9);
    return next.crop?.left > (picture.crop?.left ?? 0) ? next : undefined;
  }, 'canvas crop writes the native clip');
  assert.ok(cropped.bounds.width < picture.bounds.width);
  const { revision } = await host.runtime.dispatch('document.status', { id: await activeDocument() });
  await until(() => evaluate(`${ui(page(9))}?.dataset.documentRevision === ${JSON.stringify(String(revision))}`),
    'the editor renders the cropped revision before navigating');

  await clickOn(nav(2));
  await clickOn(nav(4), { modifiers: 8 });
  await shown(nav(2) + '[aria-pressed="true"]', 'first slide in thumbnail selection');
  await shown(nav(3) + '[aria-pressed="true"]', 'range includes the intermediate thumbnail');
  await clickOn(nav(4), { button: 'right' });
  assert.equal(await evaluate(`Array.from(document.querySelectorAll('.office-nav [aria-pressed="true"][data-slide-number]'),
    row => Number(row.dataset.slideNumber)).join(',')`), '2,3,4');
  const hideSlides = menu('隐藏幻灯片') + ':not(:disabled)';
  await shown(hideSlides, 'context menu can hide the whole thumbnail selection');
  await clickOn(hideSlides);
  await until(async () => {
    const message = await evaluate("document.querySelector('#notice')?.textContent?.trim()");
    assert.ok(!message, message);
    return (await preview()).slides.slice(1, 4).every(slide => slide.hidden);
  }, 'hide the selected slides together');
  assert.equal((await preview()).slides[0].hidden, false);
  await saveDocument();
  await reopenSavedOffice(operations, page());
  const savedPicture = await object(picture.id, 9);
  assert.deepEqual(savedPicture.crop, cropped.crop);
  assert.deepEqual(savedPicture.bounds, cropped.bounds);
  assert.equal(savedPicture.locks?.noChangeAspect, picture.locks?.noChangeAspect);
  assert.deepEqual((await object(table.id, 3)).rows.map(row => row.height), resizedRows.rows.map(row => row.height));
  assert.ok((await preview()).slides.slice(1, 4).every(slide => slide.hidden));
  await toggleMax(false);

  await openOffice(guides, page());
  await edit();
  if (!(await preview()).viewProperties.showGuides) {
    await hit('open view controls', ribbon + ' [role=tab][aria-label="视图"]');
    await hit('show the guide lines', ribbon + ' button[aria-label="显示参考线"]');
  }
  const guide = page() + ' .office-slide-guide-drag[data-orientation="vertical"]';
  await shown(guide, 'the authored vertical guide can be dragged');
  const oldGuide = (await preview()).viewProperties.guides.find(guide => guide.orientation === 'vertical').position;
  await drag(guide, 33, 0);
  const nextGuide = await until(async () => (await preview()).viewProperties.guides.find(guide => guide.orientation === 'vertical'
    && guide.position > oldGuide), 'the reference line keeps its dragged position');
  await saveDocument();
  await reopenSavedOffice(guides, page());
  assert.ok((await preview()).viewProperties.guides.some(guide => guide.orientation === 'vertical' && guide.position === nextGuide.position));
  passed('PPTX direct slide editing gestures and shortcuts');
}
