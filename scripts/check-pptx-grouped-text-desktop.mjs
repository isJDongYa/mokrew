import assert from 'node:assert/strict';
import { copyFileSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync, zipSync } from 'fflate';
import { commitSlideText, selectSlideText, slideTextEditor } from './check-pptx-text-input.mjs';

export async function checkPptxSlideCoordinatesDesktop(context) {
  const { call, evaluate, hit, mousePoint, passed, savedChecklistSamples, shot, toggleMax, ui, until } = context;
  const key = async (key, code) => {
    for (const type of ['keyDown', 'keyUp']) await call('Input.dispatchKeyEvent', { type, key, code: key, windowsVirtualKeyCode: code });
  };
  const settle = () => evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
  const click = async (point, button = 'left') => {
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...point, button, buttons: button === 'left' ? 1 : 2, clickCount: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...point, button, buttons: 0, clickCount: 1 });
  };
  const zoom = '.slide-zoom-controls input[data-zoom]';
  const view = '.document-pane .office-center > .document-body';
  const dock = '.dock[data-window="editor"]';
  const popup = '.overlay-layer :is(.menu-with-toolbar, .menu:not(.menu-with-toolbar .menu))';

  await checkPptxGroupedTextDesktop(context, async ({ editor, child, paper, placed, status }) => {
    const before = await status();
    const geometry = child + ' > svg.office-slide-geometry';
    const local = await evaluate(`(() => {
      const matrix = ${ui(geometry)}.getScreenCTM().inverse();
      const point = new DOMPoint(${placed.point.x}, ${placed.point.y}).matrixTransform(matrix);
      return { x: point.x, y: point.y };
    })()`);
    await evaluate(`(() => {
      window.pptxCoordinateContext = undefined;
      document.addEventListener('contextmenu', event => {
        window.pptxCoordinateContext = { x: event.clientX, y: event.clientY, screenX: event.screenX,
          screenY: event.screenY, shape: event.target.closest('[data-slide-shape]')?.dataset.slideShape,
          trusted: event.isTrusted };
      }, true);
    })()`);
    const projected = () => evaluate(`(() => {
      const frame = ${ui(view)}, canvas = ${ui(paper)}, matrix = ${ui(geometry)}?.getScreenCTM();
      if (!frame || !canvas || !matrix) return;
      const p = new DOMPoint(${local.x}, ${local.y}).matrixTransform(matrix);
      const region = frame.getBoundingClientRect();
      return { point: { x: p.x, y: p.y }, dpr: devicePixelRatio, viewportWidth: innerWidth,
        canvas: canvas.getBoundingClientRect().toJSON(), dock: ${ui(dock)}.getBoundingClientRect().toJSON(),
        view: region.toJSON(), scroll: { x: frame.scrollLeft, y: frame.scrollTop },
        scrollWidth: frame.scrollWidth - frame.clientWidth, scrollHeight: frame.scrollHeight - frame.clientHeight,
        zoom: ${ui(zoom)}.value, matrix: [matrix.a, matrix.b, matrix.c, matrix.d, matrix.e, matrix.f] };
    })()`);
    const samples = [];
    const sample = async (label, dpr) => {
      await settle();
      const view = await until(projected, 'measure the same nested local point in ' + label);
      assert.equal(view.dpr, dpr);
      const physical = { x: Math.round(view.point.x * dpr), y: Math.round(view.point.y * dpr) };
      const point = { x: physical.x / dpr, y: physical.y / dpr };
      const error = { x: Math.abs(view.point.x - point.x), y: Math.abs(view.point.y - point.y) };
      assert.ok(error.x <= 1 && error.y <= 1, JSON.stringify({ view, point, error }));
      const atPoint = `(() => {
        const target = document.elementFromPoint(${point.x}, ${point.y});
        const glyph = document.caretPositionFromPoint(${point.x}, ${point.y});
        return { target: target?.outerHTML.slice(0, 200), shape: target?.closest('[data-slide-shape]')?.dataset.slideShape,
          offset: Number(glyph?.offsetNode.parentElement?.closest('[data-slide-text-offset]')?.dataset.slideTextOffset) + glyph?.offset,
          active: document.activeElement?.outerHTML.slice(0, 200) };
      })()`;
      const beforeClick = await evaluate(atPoint);
      await click(point);
      const hit = await until(() => evaluate(`(() => {
        const root = ${ui(editor)}, selection = document.getSelection(), node = selection.anchorNode;
        if (document.activeElement !== root || !node || !root.contains(node)) return;
        const run = node.parentElement.closest('[data-slide-text-offset]');
        if (!run) return;
        return { offset: Number(run.dataset.slideTextOffset) + selection.anchorOffset, collapsed: selection.isCollapsed };
      })()`), 'click a device-pixel rounded point inside the same group glyph').catch(async cause => {
        throw new Error(JSON.stringify({ view, point, beforeClick, afterClick: await evaluate(atPoint) }), { cause });
      });
      assert.deepEqual(hit, { offset: placed.offset, collapsed: true }, JSON.stringify({ point, view }));
      await evaluate('window.pptxCoordinateContext = undefined');
      await click(point, 'right');
      const context = await until(() => evaluate('window.pptxCoordinateContext'), 'receive the actual contextmenu event');
      assert.equal(context.shape, '71');
      assert.ok(context.trusted);
      assert.ok(Math.abs(context.x - point.x) <= 1 && Math.abs(context.y - point.y) <= 1, JSON.stringify({ context, point }));
      const menu = await until(() => evaluate(`(() => {
        const panel = ${ui(popup)};
        if (panel?.style.visibility !== 'visible' || panel.getAnimations().some(item => item.playState === 'running')) return;
        return panel.getBoundingClientRect().toJSON();
      })()`), 'measure the visible context menu at the projected pointer');
      const anchorError = { x: Math.min(Math.abs(menu.left - context.x), Math.abs(menu.right - context.x)),
        y: Math.min(Math.abs(menu.top - context.y - 4), Math.abs(menu.bottom - context.y + 4)) };
      assert.ok(anchorError.x <= 1 && anchorError.y <= 1, JSON.stringify({ anchorError, context, menu }));
      const capture = await call('Page.captureScreenshot', { format: 'png' });
      const imageWidth = Buffer.from(capture.data, 'base64').readUInt32BE(16);
      assert.equal(imageWidth, Math.round(view.viewportWidth * dpr));
      samples.push({ label, local, ...view, physical, error, hit, context, menu, anchorError, imageWidth });
      if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, 'slide-coordinate-proof.json'), JSON.stringify(samples, null, 2) + '\n');
      await shot('pptx-ui-001-context-' + label);
      await key('Escape', 27);
      await until(() => evaluate(`!${ui(popup)}`), 'dismiss only the anchored menu');
    };
    const panToGlyph = async () => {
      const before = await until(projected, 'measure the magnified group before panning');
      const x = Math.round(Math.max(0, Math.min(before.scrollWidth,
        before.scroll.x + before.point.x - before.view.left - before.view.width * .48)));
      const y = Math.round(Math.max(0, Math.min(before.scrollHeight,
        before.scroll.y + before.point.y - before.view.top - before.view.height * .36)));
      assert.ok(x > 0 && y > 0, JSON.stringify({ before, x, y }));
      await call('Input.dispatchMouseEvent', { type: 'mouseWheel', ...await mousePoint(view),
        deltaX: x - before.scroll.x, deltaY: y - before.scroll.y });
      await until(async () => {
        const next = await projected();
        return next && Math.abs(next.scroll.x - x) <= 3 && Math.abs(next.scroll.y - y) <= 3;
      }, 'pan the magnified canvas with a physical two-axis wheel event');
    };
    const setDpr = (width, height, deviceScaleFactor) => call('Emulation.setDeviceMetricsOverride', {
      width, height, screenWidth: width, screenHeight: height, deviceScaleFactor, mobile: false,
    });

    await sample('fitted-dpr1', 1);
    await toggleMax(false);
    const divider = await until(() => evaluate(`(() => {
      const left = ${ui(dock)}.getBoundingClientRect().left;
      for (const edge of document.querySelectorAll('.dock > .handle.right[role=separator]')) {
        const box = edge.getBoundingClientRect();
        const x = (box.left + box.right) / 2;
        if (box.width && Math.abs(x - left) < 12) return { x, y: (box.top + box.bottom) / 2 };
      }
    })()`), 'find the actual divider beside the presentation Dock');
    const dockBefore = await evaluate(`${ui(dock)}.getBoundingClientRect().width`);
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...divider, button: 'left', buttons: 1, clickCount: 1 });
    const drop = { x: divider.x + 85, y: divider.y };
    await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...drop, buttons: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...drop, button: 'left', buttons: 0, clickCount: 1 });
    await until(async () => (await evaluate(`${ui(dock)}.getBoundingClientRect().width`)) + 50 < dockBefore, 'drag the Dock narrower');
    await setDpr(1740, 1050, 1.25);
    const beforeZoom = await until(projected, 'measure the fit scale in the resized Dock');
    const increments = Math.round((200 - parseFloat(beforeZoom.zoom)) / 10);
    for (let step = 0; step < increments; step++) {
      await hit('enlarge the slide using the visible zoom controls', '.slide-status-tools button[aria-label="放大"]');
    }
    const zoomed = await projected();
    assert.ok(parseFloat(zoomed?.zoom) > 190 && parseFloat(zoomed?.zoom) < 210, JSON.stringify({ beforeZoom, zoomed }));
    await panToGlyph();
    await sample('narrow-pan-dpr1_25', 1.25);
    await setDpr(1740, 1050, 2);
    await sample('narrow-pan-dpr2', 2);
    assert.deepEqual(samples[2].scroll, samples[1].scroll);
    assert.equal((await status()).cursor, before.cursor);
    passed('PPTX-UI-001 native group rotation and reflection, Dock resizing, live zoom and scroll, device pixels and pointer menu anchors');
  });
}

const fixture = 'pptx-85-nested-connected-drawing-groups.pptx';
export const pptxGroupedTextFixtures = [fixture];
const paper = page => `.document-body .slide-surface[data-document-page="${page}"]:not([hidden])`;
const shape = id => paper(3) + ` [data-slide-shape="${id}"]`;
const button = label => `button[aria-label="${label}"]`;
const nav = '.office-nav [data-slide-number="3"]';
const stage = '.office-slideshow[open] .office-slideshow-viewport .slide-surface';
const eq = JSON.stringify;

export async function checkPptxGroupedTextDesktop(context, afterCaret, nativeViewport = false) {
  const { activeDocument, call, evaluate, hit, host, mousePoint, openOffice, passed, project, reopenSavedOffice,
    resize, saveDocument, savedChecklistSamples, shot, ui, until } = context;
  const path = join(project, fixture);
  const initial = unzipSync(readFileSync(path));
  const outerId = '79', innerId = '78', childId = '71';
  const child = shape(childId);
  const editor = child + ' > .slide-text-box' + slideTextEditor;
  const grip = child + ' button.office-slide-resize-handle[data-direction="se"]';
  const status = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
  const models = async () => {
    const { content } = await host.runtime.dispatch('document.preview', { id: await activeDocument(), view: 'workbench' });
    const page = content.presentation.slides[2];
    const outer = page.elements.find(element => element.id === outerId);
    const inner = outer.children.find(element => element.id === innerId);
    return { page, outer, inner, child: inner.children.find(element => element.id === childId) };
  };
  const ready = async () => {
    const { revision } = await status();
    await until(() => evaluate(`${ui(paper(3))}?.dataset.documentRevision === ${eq(String(revision))}`), 'paint the saved native slide revision');
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
  };
  const editPage = async () => {
    const edit = '.document-mode[aria-label="编辑"]';
    if (await evaluate(`Boolean(${ui(edit)})`)) await hit('enter the native drawing editor', edit);
    await until(() => evaluate(`Boolean(${ui('.document-mode[aria-label="只读"]:not([aria-busy])')})`), 'settle the edit mode');
    await hit('navigate to the nested drawing groups', nav);
    await ready();
    await hit('fit all nested drawing shapes on the screen', '.slide-status-tools button[aria-label="适应整页"]');
    await evaluate('document.fonts.ready.then(() => true)');
  };
  const selected = id => until(() => evaluate(`[...${ui(paper(3))}.querySelectorAll('.office-active-object[data-slide-shape]')]
    .map(node => node.dataset.slideShape).join(',') === ${eq(id)}`), 'select the exclusive nested drawing ' + id);
  const mouse = (type, point, count = 1) => call('Input.dispatchMouseEvent', {
    type, ...point, button: type === 'mouseMoved' ? 'none' : 'left',
    buttons: type === 'mouseReleased' ? 0 : 1, clickCount: count,
  });
  const click = async (point, count) => {
    await mouse('mousePressed', point, count);
    await mouse('mouseReleased', point, count);
  };
  const key = async (key, code) => {
    for (const type of ['keyDown', 'keyUp']) await call('Input.dispatchKeyEvent', { type, key, code: key, windowsVirtualKeyCode: code });
  };
  const glyph = () => until(() => evaluate(`(() => {
    const run = ${ui(child + ' [data-slide-text-offset]')}, text = run.firstChild;
    const range = document.createRange();
    range.setStart(text, 5);
    range.setEnd(text, 6);
    const box = range.getBoundingClientRect();
    for (const u of [.5, .3, .7, .15, .85]) for (const v of [.5, .3, .7]) {
      const point = { x: Math.round(box.left + box.width * u), y: Math.round(box.top + box.height * v) };
      const caret = document.caretPositionFromPoint(point.x, point.y);
      if (!run.contains(document.elementFromPoint(point.x, point.y)) || caret?.offsetNode !== text) continue;
      const stable = [-.65, .65].every(dx => [-.65, .65].every(dy => {
        const near = document.caretPositionFromPoint(point.x + dx, point.y + dy);
        return near?.offsetNode === text && near.offset === caret.offset;
      }));
      if (stable) return { point, offset: Number(run.dataset.slideTextOffset) + caret.offset };
    }
  })()`), 'locate an actual glyph and its insertion point under the group transforms');
  const bounds = () => evaluate(`${ui(child)}.getBoundingClientRect().toJSON()`);

  if (!nativeViewport) await resize(1740, 1050);
  await openOffice(fixture, paper(1));
  await editPage();
  const source = await models();
  assert.deepEqual([source.outer.type, source.inner.type, source.child.text], ['group', 'group', 'Blueprint intake']);
  const initialCursor = (await status()).cursor;
  await click((await glyph()).point);
  await selected(outerId);
  const center = await evaluate(`(() => {
    const box = ${ui(shape(outerId))}.getBoundingClientRect();
    return { x: box.left + box.width / 2, y: box.top + box.height / 2 };
  })()`);
  const rotationHandle = await mousePoint(shape(outerId) + ' > .office-slide-rotate-handle');
  const angle = Math.PI / 6;
  const dx = rotationHandle.x - center.x, dy = rotationHandle.y - center.y;
  const rotatedPoint = { x: center.x + dx * Math.cos(angle) - dy * Math.sin(angle), y: center.y + dx * Math.sin(angle) + dy * Math.cos(angle) };
  await mouse('mousePressed', rotationHandle);
  await mouse('mouseMoved', rotatedPoint);
  await mouse('mouseReleased', rotatedPoint);
  await until(async () => Math.abs((await models()).outer.rotation - 30) < .2, 'rotate the outer group using its own physical handle');
  await ready();
  await click((await glyph()).point);
  await selected(innerId);
  await hit('open object format for the selected inner group', '.document-ribbon [role=tab][data-office-tab="shape"]');
  await hit('reflect the inner group horizontally', '.document-ribbon ' + button('水平翻转') + ':not(:disabled)');
  await until(async () => (await models()).inner.flipHorizontal, 'persist a distinct reflection on the inner group');
  await ready();
  const transformed = await models();
  const blank = await evaluate(`(() => {
    const r = ${ui(paper(3))}.getBoundingClientRect();
    return { x: r.right - 25, y: r.bottom - 28 };
  })()`);
  await click(blank);
  await selected('');
  const spot = await glyph();
  await click(spot.point, 1);
  await selected(outerId);
  await click(spot.point, 2);
  await selected(innerId);
  assert.equal(await evaluate(`Boolean(${ui(editor)})`), false, 'double-click must not enter text under the still-selected inner group');

  const fill = await until(() => evaluate(`(() => {
    const node = ${ui(child)}, rect = node.getBoundingClientRect();
    for (const x of [.18, .30, .70, .82]) for (const y of [.75, .25, .60]) {
      const point = { x: rect.left + rect.width * x, y: rect.top + rect.height * y };
      const target = document.elementFromPoint(point.x, point.y);
      if (node.contains(target) && !target.closest('button, [data-slide-text-offset]')) return point;
    }
  })()`), 'find non-glyph fill inside the transformed child');
  await click(fill);
  await selected(childId);
  assert.equal(await evaluate(`getComputedStyle(${ui(child)}).outlineStyle`), 'solid');
  await mousePoint(grip);
  const placed = await glyph();
  await click(placed.point);
  const caret = await until(() => evaluate(`(() => {
    const root = ${ui(editor)}, selected = window.getSelection(), character = selected.anchorNode?.parentElement;
    if (root !== document.activeElement || !root?.contains(character)) return;
    return { offset: Number(character.closest('[data-slide-text-offset]').dataset.slideTextOffset) + selected.anchorOffset,
      outline: getComputedStyle(${ui(child)}).outlineStyle, collapsed: selected.isCollapsed };
  })()`), 'retain the clicked logical character and switch to a text edit boundary');
  assert.deepEqual(caret, { offset: placed.offset, outline: 'dashed', collapsed: true });
  if (afterCaret) return afterCaret({ editor, child, paper: paper(3), placed, status });
  await evaluate(selectSlideText(ui(editor), 10, 16));
  assert.equal(await evaluate('window.getSelection().toString()'), 'intake');
  await shot('pptx-077-nested-reflected-glyph-and-selection');
  await key('Escape', 27);
  if (await evaluate(`Boolean(${ui(editor)})`)) await key('Escape', 27);
  await selected(childId);
  await until(() => evaluate(`!${ui(editor)} && getComputedStyle(${ui(child)}).outlineStyle === 'solid'`), 'return to the child object boundary');
  assert.equal((await status()).cursor, initialCursor + 2);
  await click((await glyph()).point);
  await until(() => evaluate(`document.activeElement === ${ui(editor)}`), 'reopen the same nested text editor');
  await evaluate(selectSlideText(ui(editor), 10, 16));
  await call('Input.insertText', { text: 'review' });
  await commitSlideText(context);
  await until(async () => (await models()).child.text === 'Blueprint review', 'confirm an edit on the nested child only');
  await ready();

  const beforeMove = await bounds();
  const border = await evaluate(`(() => {
    const edge = ${ui(child + ' > .office-slide-move-border')};
    const point = new DOMPoint(63, 100).matrixTransform(edge.getScreenCTM());
    const target = document.elementFromPoint(point.x, point.y);
    return edge.contains(target) ? { x: point.x, y: point.y } : undefined;
  })()`);
  assert.ok(border, 'hit the transformed selection border without entering the glyphs');
  const target = { x: border.x + 27, y: border.y + 16 };
  await mouse('mousePressed', border);
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...target, button: 'none', buttons: 1, modifiers: 1 });
  const movedView = await until(async () => {
    const next = await bounds();
    return Math.abs(next.left - beforeMove.left - 27) < 1 && Math.abs(next.top - beforeMove.top - 16) < 1 && next;
  }, 'move the nested drawing from its frame using a screen-space grab');
  assert.deepEqual((await models()).child.bounds, source.child.bounds);
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...target, button: 'left', clickCount: 1, modifiers: 1 });
  const moved = await until(async () => {
    const { child } = await models();
    return child.bounds.x !== source.child.bounds.x && child;
  }, 'persist the group-local move');
  await ready();
  await selected(childId);

  const point = await mousePoint(grip);
  const beforeResize = await bounds();
  const drop = { x: point.x - 26, y: point.y + 18 };
  await mouse('mousePressed', point);
  await mouse('mouseMoved', drop);
  const resizedView = await until(async () => {
    const rect = await bounds();
    return Math.abs(rect.width - beforeResize.width) > 4 && rect;
  }, 'drag the transformed corner and repaint the native child without entering text');
  assert.deepEqual((await models()).child.bounds, moved.bounds);
  assert.equal(await evaluate(`Boolean(${ui(editor)})`), false);
  await shot('pptx-077-nested-reflected-corner-preview');
  await mouse('mouseReleased', drop);
  const saved = await until(async () => {
    const { child } = await models();
    return child.bounds.width !== moved.bounds.width && child;
  }, 'persist only the nested drawing geometry');
  await ready();
  assert.equal((await status()).cursor, initialCursor + 5);
  const keyOf = value => [value.outer.rotation || 0, Boolean(value.inner.flipHorizontal), value.child.text, value.child.bounds];
  const checkpoints = [
    keyOf(source),
    [transformed.outer.rotation, false, source.child.text, source.child.bounds],
    keyOf(transformed),
    [transformed.outer.rotation, true, saved.text, source.child.bounds],
    [transformed.outer.rotation, true, saved.text, moved.bounds],
    [transformed.outer.rotation, true, saved.text, saved.bounds],
  ];
  for (const [label, targets] of [['撤销', checkpoints.slice(0, -1).reverse()], ['重做', checkpoints.slice(1)]]) {
    for (const expected of targets) {
      await hit(label + ' the native group or text edit', '.office-quick-actions ' + button(label) + ':not(:disabled)');
      await until(async () => eq(keyOf(await models())) === eq(expected), 'replay the exact group, text and geometry state');
      await ready();
    }
  }
  await saveDocument();
  const native = unzipSync(readFileSync(path));
  assert.deepEqual(Object.keys(native).sort(), Object.keys(initial).sort());
  assert.deepEqual(Object.keys(native).filter(part => !Buffer.from(native[part]).equals(initial[part])), [source.page.partPath]);
  await reopenSavedOffice(fixture, '.slide-surface:not([hidden])');
  assert.deepEqual(keyOf(await models()), checkpoints.at(-1));
  await editPage();
  await hit('show actual playback controls', '.document-ribbon [role=tab][aria-label="放映"]');
  await hit('play the saved third slide', '.document-ribbon ' + button('从当前页放映'));
  const playback = await until(() => evaluate(`(() => {
    const page = ${ui(stage)};
    const group = page?.querySelector('[data-presentation-shape="${outerId}"]');
    const reflected = group?.querySelector('[data-presentation-shape="${innerId}"]');
    const text = reflected?.querySelector('[data-presentation-shape="${childId}"]');
    if (!text) return;
    const matrix = node => {
      const m = new DOMMatrix(getComputedStyle(node).transform);
      return { angle: Math.atan2(m.b, m.a) * 180 / Math.PI, determinant: m.a * m.d - m.b * m.c };
    };
    return { text: text.textContent, group: matrix(group), inner: matrix(reflected),
      controls: text.querySelectorAll('[data-slide-inline-editor], .office-slide-resize-handle').length };
  })()`), 'render the saved nested child in actual playback');
  assert.equal(playback.text, 'Blueprint review');
  assert.ok(Math.abs(playback.group.angle - transformed.outer.rotation) < .01);
  assert.ok(playback.inner.determinant < 0);
  assert.equal(playback.controls, 0);
  await shot('pptx-077-saved-nested-text-in-show');
  await hit('close the native slideshow', '.office-slideshow[open] ' + button('关闭'));
  if (savedChecklistSamples) {
    copyFileSync(path, join(savedChecklistSamples, 'nested-text-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'nested-text-proof.json'), JSON.stringify({
      caret, moves: { beforeMove, movedView, beforeResize, resizedView }, checkpoints, playback,
    }, null, 2) + '\n');
  }
  passed('PPTX-016 PPTX-077 transformed nested targets, glyph caret, group hierarchy, frame move, corner resize, native history and playback');
}

export async function checkPptxCanvasKeyboardDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, openOffice, passed, project, reopenSavedOffice,
    resize, saveDocument, savedChecklistSamples, shot, ui, until } = context;
  const path = join(project, fixture);
  const original = unzipSync(readFileSync(path));
  const editable = shape('75') + ' > .slide-text-box' + slideTextEditor;
  const status = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
  const readSlide = async () => (await host.runtime.dispatch('document.preview',
    { id: await activeDocument(), view: 'workbench' })).content.presentation.slides[2];
  const nativeText = async () => (await readSlide()).elements.find(item => item.id === '75');
  const ready = async () => {
    const { revision } = await status();
    await until(() => evaluate(`${ui(paper(3))}?.dataset.documentRevision === ${eq(String(revision))}`), 'paint the current keyboard edit revision');
  };
  const edit = async () => {
    await hit('start native slide editing', '.document-mode[aria-label="编辑"]');
    await until(() => evaluate(`Boolean(${ui('.document-mode[aria-label="只读"]:not([aria-busy])')})`), 'prepare the editor for keyboard focus');
    await hit('open the slide with ordered drawing groups', nav);
    await ready();
    await hit('show the entire keyboard navigable canvas', '.slide-status-tools button[aria-label="适应整页"]');
  };
  const key = async (key, code, modifiers) => {
    for (const type of ['keyDown', 'keyUp']) await call('Input.dispatchKeyEvent', { type, key, code: key, windowsVirtualKeyCode: code, modifiers });
  };
  const focusState = () => evaluate(`({
    canvas: document.activeElement === ${ui(paper(3))}, target: document.activeElement?.dataset.slideShape ?? '',
    selected: [...${ui(paper(3))}.querySelectorAll('.office-active-object[data-slide-shape]')].map(node => node.dataset.slideShape),
  })`);
  const route = [];
  const moveFocus = async (id, backward = false) => {
    await key('Tab', 9, backward ? 8 : 0);
    const entry = await focusState();
    assert.deepEqual(entry, { canvas: false, target: id, selected: [id] });
    route.push({ backward, ...entry });
  };

  await resize(1740, 1050);
  await openOffice(fixture, paper(1));
  await edit();
  const sourcePage = await readSlide();
  const base = await status();
  const earlier = await nativeText();
  assert.equal(earlier.text, 'Dispatch');
  const blank = await evaluate(`(() => {
    const box = ${ui(paper(3))}.getBoundingClientRect();
    return { x: box.right - 25, y: box.bottom - 28 };
  })()`);
  for (const type of ['mousePressed', 'mouseReleased']) await call('Input.dispatchMouseEvent', { type, ...blank, button: 'left', clickCount: 1 });
  assert.deepEqual(await focusState(), { canvas: true, target: '', selected: [] });
  for (const id of ['75', '79', '78', '71', '72']) await moveFocus(id);
  for (const id of ['71', '78', '79', '75']) await moveFocus(id, true);
  assert.equal((await status()).cursor, base.cursor);
  await shot('pptx-025-tab-focus-matches-the-native-object');
  await key('ArrowRight', 39);
  const nudged = await until(async () => {
    const item = await nativeText();
    return item.bounds.x === earlier.bounds.x + 12700 && item;
  }, 'nudge the object selected by keyboard focus by exactly one point');
  await ready();
  await until(() => evaluate(`document.activeElement === ${ui(shape('75'))}`), 'keep the same drawing keyboard target after nudge');
  await key('F2', 113);
  await until(() => evaluate(`document.activeElement === ${ui(editable)}`), 'start editing the selected shape using the keyboard');
  await key('ArrowLeft', 37);
  const caret = await evaluate('window.getSelection().anchorOffset');
  assert.equal(caret, 'Dispatch'.length - 1);
  await key('Tab', 9);
  assert.equal(await evaluate(`document.activeElement === ${ui(editable)}`), true);
  const wording = 'Dispatc\th';
  assert.equal(await evaluate(`${ui(editable)}.textContent`), wording);
  assert.equal((await status()).cursor, base.cursor + 1);
  await shot('pptx-025-tab-stays-in-inline-text');
  await commitSlideText(context);
  await until(async () => (await nativeText()).text === wording, 'confirm the real tab character in the native shape text');
  await ready();
  await key('F2', 113);
  await until(() => evaluate(`document.activeElement === ${ui(editable)}`), 'restore the authored text as an editable shape');
  await key('Escape', 27);
  assert.deepEqual(await focusState(), { canvas: false, target: '75', selected: ['75'] });
  await key('Escape', 27);
  assert.deepEqual(await focusState(), { canvas: true, target: '', selected: [] });
  for (const [label, x, value] of [['撤销', nudged.bounds.x, earlier.text], ['撤销', earlier.bounds.x, earlier.text],
    ['重做', nudged.bounds.x, earlier.text], ['重做', nudged.bounds.x, wording]]) {
    await hit(label + ' keyboard nudge or text', '.office-quick-actions ' + button(label) + ':not(:disabled)');
    await until(async () => {
      const item = await nativeText();
      return item.bounds.x === x && item.text === value;
    }, 'replay the independent native keyboard changes');
    await ready();
  }
  await saveDocument();
  const bytes = unzipSync(readFileSync(path));
  assert.deepEqual(Object.keys(bytes).sort(), Object.keys(original).sort());
  assert.deepEqual(Object.keys(bytes).filter(part => !Buffer.from(bytes[part]).equals(original[part])), [sourcePage.partPath]);
  await reopenSavedOffice(fixture, '.slide-surface:not([hidden])');
  assert.equal((await nativeText()).text, wording);
  assert.deepEqual((await nativeText()).bounds, nudged.bounds);
  await edit();
  await hit('open native show commands', '.document-ribbon [role=tab][aria-label="放映"]');
  await hit('play the saved keyboard-edited slide', '.document-ribbon ' + button('从当前页放映'));
  const shown = stage + ' [data-presentation-shape="75"]';
  await until(() => evaluate(`${ui(shown)}?.textContent === ${eq(wording)}`), 'play the saved text with its authored tab');
  assert.match(await evaluate(`getComputedStyle(${ui(shown + ' .slide-text-paragraph')}).tabSize`), /px$/u);
  await shot('pptx-025-saved-native-tab-in-show');
  await hit('close the slideshow', '.office-slideshow[open] ' + button('关闭'));
  if (savedChecklistSamples) {
    copyFileSync(path, join(savedChecklistSamples, 'canvas-keyboard-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'canvas-keyboard-proof.json'), JSON.stringify({
      route, caret, persistedText: wording, startingBounds: earlier.bounds, nudgedBounds: nudged.bounds,
    }, null, 2) + '\n');
  }
  passed('PPTX-025 native object tab order, nested focus, nudge, inline tab, Escape, history and playback');
}
const pictureDeck='pptx-34-native-picture-batch-and-export.pptx';
export const pptxLayeredHitFixtures=[fixture,pictureDeck];

export async function checkPptxLayeredHitDesktop(context) {
  const { call,evaluate,ui,until,activeDocument,host,passed,savedChecklistSamples,shot,project,saveDocument,reopenSavedOffice,hit }=context;
  const path=join(project,fixture);
  const parts=unzipSync(readFileSync(path));
  const slide='ppt/slides/slide3.xml';
  const resource='ppt/media/overlap.png';
  const rels='ppt/slides/_rels/slide3.xml.rels';
  const edit=(name,operation)=>{parts[name]=Buffer.from(operation(Buffer.from(parts[name]).toString()))};
  parts[resource]=unzipSync(readFileSync(join(project,pictureDeck)))['ppt/media/image1.png'];
  edit('[Content_Types].xml',s=>s.replace('</Types>','<Override PartName="/'+resource+'" ContentType="image/png"/></Types>'));
  edit(rels,s=>s.replace('</Relationships>','<Relationship Id="rOverlap" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/overlap.png"/></Relationships>'));
  const picture='<p:pic><p:nvPicPr><p:cNvPr id="870" name="Turned crop"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>'+
    '<p:blipFill><a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="rOverlap"/>'+
    '<a:srcRect l="18000" t="12000" r="31000" b="5000"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'+
    '<p:spPr><a:xfrm rot="2220000"><a:off x="1900000" y="1934000"/><a:ext cx="560000" cy="500000"/></a:xfrm>'+
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>';
  // This fixture's two live connectors cross the centre of the crop after reflection.
  // Keep their geometry in the file as hidden layers above the picture.
  const visibleWires=context.retainWires===true;
  if(!visibleWires)edit(slide,s=>s.replace(/<p:cNvPr id="(73|77)"/gu,'<p:cNvPr id="$1" hidden="1"'));
  edit(slide,s=>s.replace(/(id="71".*?<\/p:sp>)/su,'$1'+picture+picture.replace('id="870"','id="871" hidden="1"')));
  writeFileSync(path,zipSync(parts));
  const read=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument()})).content.presentation.slides[2]
    .elements.find(e=>e.id==='79').children.find(e=>e.id==='78').children;
  const records=[];
  const click=async p=>{
    for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',{
      type,x:p.x,y:p.y,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1});
  };
  const selected=id=>until(()=>evaluate(`[...${ui(paper(3))}.querySelectorAll('.office-active-object[data-slide-shape]')]
    .map(node=>node.dataset.slideShape).join(',')===${eq(id)}`),'select through overlapping group '+id);
  const check=async stage=>{
    const models=await read();
    const target=models.find(e=>e.id==='870');
    assert.deepEqual(target.crop,{left:18,top:12,right:31,bottom:5});
    assert.equal(target.rotation,37);
    assert.ok(models.find(e=>e.id==='871').hidden);
    const corner=await evaluate(`(()=>{const r=${ui(paper(3))}.getBoundingClientRect();return {x:r.right-20,y:r.bottom-18}})()`);
    for(const [dx,dy,expected] of [[0,0,'870'],[-300000,270000,'71'],[210000,95000,'870'],[-390000,-260000,'71']]){
      await click(corner);await selected('');
      const point=await evaluate(`(()=>{
        const matrix=${ui(shape('71')+' > svg.office-slide-geometry')}.getScreenCTM();
        const {x,y}=new DOMPoint(${1340000+dx},${484000+dy}).matrixTransform(matrix);
        const el=document.elementFromPoint(x,y);
        return {x,y,closest:el.closest('[data-slide-shape]')?.dataset.slideShape,
          covered:document.elementsFromPoint(x,y).map(n=>n.closest('[data-slide-shape]')?.dataset.slideShape).filter(Boolean),
          determinant:matrix.a*matrix.d-matrix.b*matrix.c,hidden:!!${ui(shape('871'))}};
      })()`);
      const angle=37*Math.PI/180;
      const local=[Math.cos(angle)*dx+Math.sin(angle)*dy, -Math.sin(angle)*dx+Math.cos(angle)*dy];
      assert.equal(Math.abs(local[0])<280000&&Math.abs(local[1])<250000,expected==='870');
      assert.ok(point.determinant<0&&!point.hidden);
      if(visibleWires) {
        assert.equal(point.closest,'77');
        assert.ok(point.covered.indexOf('870')>point.covered.indexOf('77'));
        const stroke=await evaluate(`(()=>{
          const path=document.elementFromPoint(${point.x},${point.y});
          const p=new DOMPoint(${point.x},${point.y}).matrixTransform(path.getScreenCTM().inverse());
          return path.isPointInStroke(p);
        })()`);
        assert.equal(stroke,true);
        for(const step of ['79','77']) {await click(point);await selected(step)}
        records.push({stage,local,point,stroke});
        break;
      }
      assert.equal(point.closest,expected,JSON.stringify({dx,dy,point}));
      for(const step of ['79','78',expected]) {await click(point);await selected(step)}
      records.push({stage,local,point,expected,crop:target.crop});
    }
  };
  await checkPptxGroupedTextDesktop(context,async({placed})=>{
    records.push({glyph:placed});
    await check('edited');
  });
  await saveDocument();
  await reopenSavedOffice(fixture,paper(1));
  await hit('edit saved overlap','.document-mode[aria-label="编辑"]');
  await hit('open saved group',nav);
  await hit('fit group','.slide-status-tools button[aria-label="适应整页"]');
  await until(()=>evaluate('Boolean('+ui(shape('870'))+')'),'load cropped image');
  await check('reopened');
  await shot('cropped-overlap-reflected-rotated');
  if(savedChecklistSamples){
    copyFileSync(path,join(savedChecklistSamples,'nested-hit.pptx'));
    writeFileSync(join(savedChecklistSamples,'nested-hit.json'),JSON.stringify(records,null,2)+'\n');
  }
  passed('PL-33 crop, hidden cover, overlapping glyph, rotated outer group and mirrored inner group');
}
export async function checkPptxWireOverlapDesktop(context) {
  await checkPptxLayeredHitDesktop({...context,retainWires:true});
}
