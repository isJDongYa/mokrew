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
import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync, strFromU8 } from 'fflate';
import { applyLiveWorkbenchTheme } from './check-pptx-visual-theme-desktop.mjs';

const name = 'pptx-43-native-contours-and-fills.pptx';
export const pptxPathPointsFixtures = [name];

const caption = label => 'button[aria-label=' + JSON.stringify(label) + ']';
const ribbon = '.document-ribbon:not([hidden]) ';

export async function openSlidePathPointTool({ evaluate, mouseClick, ui, until }) {
  const pathTool = ':is(.document-ribbon:not([hidden]), .office-group-popup) ' + caption('编辑顶点');
  await until(() => evaluate('Boolean(' + ui(pathTool + ':not(:disabled)') + ')'), 'offer Edit Points for the native outline');
  const mode = await evaluate(ui(pathTool) + '.closest(".office-group-slot")?.dataset.officeGroup');
  if (mode === 'compact') {
    await mouseClick(ribbon + caption('几何') + '.office-group-trigger');
  } else if (mode === 'hidden') {
    await mouseClick(ribbon + caption('更多功能组'));
    const choice = '[role=menuitem][aria-label="几何"]';
    await until(() => evaluate('Boolean(' + ui(choice) + ')'), 'offer Geometry in the ribbon overflow');
    await mouseClick(choice);
  }
  await until(() => evaluate(`(() => {
    const button = ${ui(pathTool)};
    const bounds = button.getBoundingClientRect();
    return button.contains(document.elementFromPoint(bounds.left + bounds.width / 2, bounds.top + bounds.height / 2));
  })()`), 'reach the Edit Points command on the ribbon or its open Geometry group');
  await mouseClick(pathTool);
}

export async function checkPptxPathPointsDesktop(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed, hit,
    resize, project, savedChecklistSamples, ui, call, toggleMax, activeDocument, host, mouseClick } = context;
  const surface = '.document-body .slide-surface';
  const page = surface + '[data-document-page="1"]:not([hidden])';
  const shape = page + ' [data-slide-text-object="slide:4"]';
  const vector = shape + ' > .office-slide-geometry';
  const point = shape + '[data-slide-point-edit] [data-path-point="0:1:0"]';
  const filePath = join(project,name);
  const original = unzipSync(readFileSync(filePath));
  const exists = (selector,label) => until(() => evaluate('Boolean(' + ui(selector) + ')'),label);
  const paths = () => evaluate(`[...${ui(vector)}.querySelectorAll(':scope > path')].map(path => path.getAttribute('d'))`);
  const readGeometry = async options => {
    const id = await activeDocument();
    const { snapshot } = (await host.runtime.dispatch('document.preview', { id, view: 'pptx-agent-ast' })).content;
    const { document, content } = await host.runtime.dispatch('document.preview', {
      id, view: 'pptx-agent-ast', selector: { snapshot, scope: 'shape', detail: true, page: 1, shapeId: '4', limit: 1, ...options },
    });
    assert.equal(document.id, id);
    assert.equal(content.kind, 'pptx.ast-selection');
    assert.equal(content.revision, document.astRevision);
    return { revision: content.revision, geometry: content.pptx.shape.geometry };
  };

  await resize(1536,950);
  await applyLiveWorkbenchTheme(context, 'dark');
  await openOffice(name,surface);
  const originalPaths = await paths();
  const source = await readGeometry({});
  assert.equal(source.geometry.pathCount, 2);
  assert.equal(source.geometry.paths.nextOffset, 1);
  assert.equal(source.geometry.handles.items[0].axes[0].name, 'adjX');
  const before = await readGeometry({ pathIndex: 0, offset: 1 });
  const controlPoint = snapshot => snapshot.geometry.path.steps.items[0].points[0];
  assert.equal(before.geometry.path.steps.items[0].kind, 'cubicBezTo');
  assert.deepEqual(controlPoint(before), { point: 0, x: '14000', y: '0' });
  await hit('enter editable native geometry',caption('编辑') + '.document-mode');
  await hit('select the authored custom outline',shape + '[data-slide-shape]');
  const sizeHandles = shape + ' > .office-slide-resize-handles';
  assert.equal(await evaluate('Boolean(' + ui(sizeHandles) + ')'), false);
  const nativeShape = async () => {
    const { content } = await host.runtime.dispatch('document.preview', { id: await activeDocument() });
    return content.presentation.slides[0].elements.find(element => element.id === '4');
  };
  const locks = (await nativeShape()).locks;
  assert.equal(locks.noResize, true);
  await hit('open the View tab for the authored resize lock', ribbon + '[role=tab][aria-label="视图"]');
  const selectionPane = ribbon + caption('选择窗格');
  await hit('open the native drawing restrictions in the Selection pane', selectionPane);
  const details = '.office-slide-object-row[data-slide-object="4"] .office-slide-lock-detail';
  await exists(details, 'show the restriction on the tested custom shape');
  await mouseClick(details);
  const unlock = '[role=menuitem][aria-label="解除尺寸锁定"]:not(:disabled)';
  await exists(unlock, 'offer the explicit resize unlock');
  await mouseClick(unlock);
  await until(async () => !(await nativeShape()).locks?.noResize, 'unlock size in this working copy for the normal-handles check');
  await exists(sizeHandles, 'render the now-permitted resize controls');
  await hit('close the Selection pane', selectionPane);
  await hit('keep the same custom outline selected',shape + '[data-slide-shape]');
  const modeBefore = await readGeometry({ pathIndex: 0, offset: 1 });
  await hit('open Object format',ribbon + '[role=tab][data-office-tab=shape]');
  const pathTool = ':is(.document-ribbon:not([hidden]), .office-group-popup) ' + caption('编辑顶点');
  const state = () => evaluate(`(() => {
    const node = ${ui(shape)};
    const path = node.querySelector('.office-slide-path-points');
    const vertex = path?.querySelector('.office-slide-path-point');
    const visible = selector => {
      const control = node.querySelector(selector);
      return control && getComputedStyle(control).display !== 'none' && getComputedStyle(control).visibility === 'visible';
    };
    return {
      selected: node.classList.contains('office-active-object'),
      focused: document.activeElement === node,
      editing: node.hasAttribute('data-slide-point-edit'),
      pressed: ${ui(pathTool)}?.getAttribute('aria-pressed'),
      points: path?.childElementCount ?? 0,
      resizing: visible('.office-slide-resize-handles'),
      rotating: visible('.office-slide-rotate-handle'),
      colors: vertex && [getComputedStyle(vertex).backgroundColor, getComputedStyle(vertex).borderTopColor],
    };
  })()`);
  const openPathTool = async () => {
    await openSlidePathPointTool(context);
    await exists(point,'editable first cubic control point on actual canvas');
  };
  const enter = async () => {
    await openPathTool();
    const current = await state();
    assert.ok(current.selected && current.editing && current.points > 1);
    assert.equal(current.pressed, 'true');
    assert.equal(current.resizing, false);
    assert.equal(current.rotating, false);
    return current;
  };
  const exit = async () => {
    await until(async () => (await state()).focused, 'restore focus to the selected shape');
    const current = await state();
    assert.equal(current.selected, true);
    assert.equal(current.editing, false);
    assert.equal(current.pressed, 'false');
    assert.equal(current.points, 0);
    assert.equal(current.resizing, true);
    assert.equal(current.rotating, true);
    assert.deepEqual(await readGeometry({ pathIndex: 0, offset: 1 }), modeBefore);
    assert.deepEqual(await paths(), originalPaths);
    return current;
  };
  const pressEscape = async () => {
    for (const type of ['rawKeyDown','keyUp']) {
      await call('Input.dispatchKeyEvent', { type, key: 'Escape', code: 'Escape', windowsVirtualKeyCode: 27 });
    }
  };
  const normal = await state();
  assert.equal(normal.resizing, true);
  assert.equal(normal.rotating, true);
  const dark = await enter();
  await shot('pptx-067-dark-vertex-mode');
  await mouseClick(point);
  await pressEscape();
  const escapeExit = await exit();
  await shot('pptx-067-escape-restores-object-handles');
  await applyLiveWorkbenchTheme(context, 'light');
  const light = await enter();
  assert.notDeepEqual(light.colors, dark.colors);
  await shot('pptx-067-light-vertex-mode');
  const blank = await evaluate(`(() => {
    const paper = ${ui(page)};
    const bounds = paper.getBoundingClientRect();
    for (const dy of [.9, .75, .5, .24]) for (const dx of [.9, .75, .5, .24]) {
      const x = bounds.left + bounds.width * dx;
      const y = bounds.top + bounds.height * dy;
      const hit = document.elementFromPoint(x,y);
      if (hit && paper.contains(hit) && !hit.closest('[data-slide-shape], button, input, textarea, select')) return { x, y };
    }
  })()`);
  assert.ok(blank, 'there is a visible blank spot on the slide');
  await call('Input.dispatchMouseEvent',{ type:'mousePressed', ...blank, button:'left', buttons:1, clickCount:1 });
  await call('Input.dispatchMouseEvent',{ type:'mouseReleased', ...blank, button:'left', clickCount:1 });
  const blankExit = await exit();
  await shot('pptx-067-blank-restores-object-handles');
  await hit('restore the authored resize lock before testing the native vertex drag',
    '.office-quick-actions ' + caption('撤销') + ':not(:disabled)');
  await until(() => evaluate('!' + ui(sizeHandles)), 'restore the authored lock in the canvas');
  const restoredLocks = (await nativeShape()).locks;
  assert.deepEqual(restoredLocks, locks);
  assert.deepEqual((await readGeometry({ pathIndex: 0, offset: 1 })).geometry, before.geometry);
  await applyLiveWorkbenchTheme(context, 'dark');
  await openPathTool();
  assert.equal(await evaluate(ui(point) + '?.getAttribute("aria-label").startsWith("曲线控制点")'),true);
  const position = await evaluate(`(() => {
    const handle = ${ui(point)};
    const rect = handle.getBoundingClientRect();
    return { x:rect.x+rect.width/2, y:rect.y+rect.height/2, width:${ui(shape)}.getBoundingClientRect().width };
  })()`);
  assert.ok(position.width > 120);
  assert.equal(await evaluate('document.elementFromPoint(' + position.x + ',' + position.y + ') === ' + ui(point)),true);
  await shot('checklist-pptx-43-freeform-control-points');
  const start = { x:position.x,y:position.y };
  const destination = { x:position.x+position.width*.12,y:position.y };
  await call('Input.dispatchMouseEvent',{ type:'mousePressed',...start,button:'left',buttons:1,clickCount:1 });
  await call('Input.dispatchMouseEvent',{ type:'mouseMoved',...destination,button:'left',buttons:1,clickCount:1 });
  await until(async () => (await paths())[0] !== originalPaths[0],'Cubic curve updates live while dragging its control point');
  const preview = await paths();
  assert.equal(preview[1],originalPaths[1]);
  await shot('checklist-pptx-43-bezier-live-drag');
  await call('Input.dispatchMouseEvent',{ type:'mouseReleased',...destination,button:'left',clickCount:1 });
  await until(() => evaluate('Boolean(' + ui('.tab[data-active=true] .tab-dirty:not([hidden])') + ')'),'Native geometry revision is dirty');
  const edited = await paths();
  assert.deepEqual(edited, preview, 'the painted Bézier contour is unchanged when the pointer is released');
  const current = await readGeometry({ pathIndex: 0, offset: 1 });
  assert.ok(current.revision > before.revision);
  assert.notEqual(controlPoint(current).x, controlPoint(before).x);
  assert.equal(controlPoint(current).y, controlPoint(before).y);
  for (const [label, expected] of [['撤销', originalPaths], ['重做', edited]]) {
    await hit(label, '.office-quick-actions ' + caption(label) + ':not(:disabled)');
    await until(async () => JSON.stringify(await paths()) === JSON.stringify(expected), 'replay the exact native path');
  }
  assert.deepEqual(unzipSync(readFileSync(filePath)), original);
  await saveDocument();
  const written = unzipSync(readFileSync(filePath));
  for (const [part,data] of Object.entries(original)) if (part !== 'ppt/slides/slide1.xml') assert.deepEqual(written[part],data,part);
  const markup = strFromU8(written['ppt/slides/slide1.xml']);
  const x = Number(markup.match(/<a:cubicBezTo><a:pt x="(\d+)" y="0"\/><a:pt x="73000"/u)?.[1]);
  assert.ok(x > 25700 && x < 26300,String(x));
  await reopenSavedOffice(name,surface);
  const reopened = await readGeometry({ pathIndex: 0, offset: 1 });
  assert.deepEqual(reopened.geometry, current.geometry);
  await exists(vector + ' > path','Edited DrawingML paths render after reopening');
  assert.deepEqual(await paths(),edited);
  await shot('checklist-pptx-43-path-point-saved-reopened');
  await hit('start the reopened shape in the real slide show', '.document-reading-controls:not([hidden]) ' + caption('从当前页放映'));
  const stage = '.office-slideshow[open]';
  const rendered = stage + ' [data-presentation-shape="4"] > .office-slide-geometry';
  const live = await until(() => evaluate(`[...(${ui(rendered)}?.querySelectorAll(':scope > path') ?? [])].map(node => node.getAttribute('d')).join('|')`),
    'paint the saved contour in slideshow');
  assert.equal(live, edited.join('|'));
  await shot('pptx-068-reopened-curve-in-slideshow');
  await hit('close the curve slideshow', stage + ' ' + caption('关闭'));
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(filePath,join(savedChecklistSamples,'pptx-43-path-points-desktop-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'pptx-067-path-mode-proof.json'),
      JSON.stringify({ normal, dark, light, escapeExit, blankExit, locks, restoredLocks, revision: modeBefore.revision }, null, 2) + '\n');
    writeFileSync(join(savedChecklistSamples, 'pptx-43-agent-geometry-proof.json'),
      JSON.stringify({ source, before, current, reopened, originalPaths, preview, edited, live }, null, 2) + '\n');
  }
  passed('PPTX-E170');
  passed('PPTX-067 native path-point mode, two workbench themes, Escape and blank click restore the same shape');
  passed('PPTX-068 physical Bézier drag, preview matches release, native history and slideshow');
  await toggleMax(false);
}
