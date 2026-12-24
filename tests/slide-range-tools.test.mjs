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
import test from 'node:test';
import { installed } from '../scripts/document-check.mjs';

const { mountSlideRangeTools } = await installed('growth.document.pptx/dist/ui/slide-range-tools.js');
const { editSlideInline } = await installed('growth.document.pptx/dist/ui/slide-inline-text.js');

function rangeEditor(t) {
  const tasks = new Map();
  const events = [];
  class Field extends EventTarget {
    selectionStart = 1;
    selectionEnd = 3;
    closest() { return this }
  }
  const frames = {
    requestAnimationFrame(paint) { const key = Symbol(); tasks.set(key, paint); return key },
    cancelAnimationFrame(key) { tasks.delete(key) },
    Element:Field, HTMLElement:Field, HTMLTextAreaElement:Field, CSS:{},
  };
  for (const [name, value] of Object.entries(frames)) {
    const former = Object.getOwnPropertyDescriptor(globalThis, name);
    Object.defineProperty(globalThis, name, { configurable:true, value });
    t.after(() => former ? Object.defineProperty(globalThis, name, former) : delete globalThis[name]);
  }
  const view = new EventTarget(), field = new Field(), surface = {};
  field.ownerDocument = { activeElement:field, defaultView:view };
  const controller = new AbortController();
  t.after(() => controller.abort());
  let current = surface;
  const canvas = {
    app:{}, documentRoot:field, lifetime:controller.signal, editable:true, currentSlideSurface:() => current,
    inlineEditors:new WeakMap([[field, { syncSelection:() => events.push('sample') }]]),
  };
  const host = {
    menus:{showTools:() => events.push('toolbar'), closeTools:() => events.push('close')},
    commands:{ scheduleRibbon:() => events.push('schedule'), syncRibbon:() => events.push('paint') },
    formattingInputActive:() => false,
  };
  const tools = mountSlideRangeTools(canvas, host);
  return {
    tools, events, controller, canvas, field, surface, leave() { current = null },
    select() { tools.select(surface, { start:1, end:3 }, () => field) },
    send(name, pointerId = 1) {
      const event = Object.assign(new Event(name), { pointerId, isPrimary:true, button:0 });
      (name === 'pointerdown' ? field : view).dispatchEvent(event);
    },
    paint() {
      const ready = [...tasks.values()];
      tasks.clear();
      for (const run of ready) run();
    },
  };
}

test('release samples the right editor and flushes the range before opening the toolbar', t => {
  const { select, send, paint, events } = rangeEditor(t);
  send('pointerdown');
  select();
  send('pointermove');
  paint();
  send('pointerup', 2);
  assert.deepEqual(events, ['close']);
  send('pointerup');
  paint();
  assert.deepEqual(events, ['close', 'sample', 'paint', 'toolbar']);
});

test('a shortcut consumes one pending refresh and dismissal cancels the deferred popup', t => {
  const { select, send, paint, events, tools } = rangeEditor(t);
  send('pointerdown');
  select();
  send('keydown');
  paint();
  tools.dismiss();
  send('pointerup');
  assert.deepEqual(events, ['close', 'paint', 'close', 'sample']);
});

test('changing surface or aborting the view discards an obsolete range', t => {
  const { select, send, paint, events, controller, leave } = rangeEditor(t);
  select();
  leave();
  paint();
  send('pointerdown');
  select();
  controller.abort();
  send('pointerup');
  paint();
  assert.deepEqual(events, ['schedule', 'close']);
});

test('restoring an inline range leaves the first Escape with the editor', t => {
  const { tools, events, field, surface, paint, canvas } = rangeEditor(t);
  const selection = { setBaseAndExtent() {} };
  const owner = { focus() { field.ownerDocument.activeElement = owner } };
  Object.assign(field, {
    ownerDocument: Object.assign(new EventTarget(), field.ownerDocument, { getSelection: () => selection }),
    childNodes: [], dataset: {}, querySelectorAll: () => [], focus() {}, hasAttribute: () => false,
    getAttribute: () => null, setAttribute() {}, removeAttribute() {},
  });
  const initial = { start: 1, end: 3 };
  const editor = editSlideInline({
    root: field, owner, label: 'Title', paragraphs: [{ runs: [{ text: 'Title' }] }], initial,
    select: (range, show) => tools.select(surface, range, () => field, show),
    render() {}, commit: () => assert.fail('Escape must not write a draft'),
    close: cancelled => events.push(cancelled ? 'cancel' : 'commit'),
  });
  assert.deepEqual(editor.selection(), initial);
  assert.deepEqual(canvas.range, initial);
  paint();
  assert.deepEqual(events, ['schedule', 'close']);
  field.dispatchEvent(Object.assign(new Event('keydown'), { key: 'Escape' }));
  assert.deepEqual(events, ['schedule', 'close', 'cancel']);
  assert.equal(field.ownerDocument.activeElement, owner);
});
