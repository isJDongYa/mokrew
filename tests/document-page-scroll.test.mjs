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

const { trackPageScroll } = await installed('document/dist/ui/document-pages.js');

function stack(t, continuous = true) {
  const frames = new Map();
  let token = 1;
  const request = globalThis.requestAnimationFrame;
  const cancel = globalThis.cancelAnimationFrame;
  globalThis.requestAnimationFrame = run => { frames.set(++token, run); return token };
  globalThis.cancelAnimationFrame = id => frames.delete(id);
  t.after(() => {
    if (request) globalThis.requestAnimationFrame = request;
    else delete globalThis.requestAnimationFrame;
    if (cancel) globalThis.cancelAnimationFrame = cancel;
    else delete globalThis.cancelAnimationFrame;
  });
  const release = new AbortController();
  const viewport = Object.assign(new EventTarget(), {
    scrollTop: 0, scrollHeight: 1216, clientHeight: 300,
    getBoundingClientRect: () => ({ top: 50 }),
  });
  const pages = [8, 408, 808].map(y => ({
    dataset: {},
    getBoundingClientRect: () => ({ top: 50 + y - viewport.scrollTop, height: 400 }),
  }));
  const events = [];
  const scroll = trackPageScroll(viewport, pages, release.signal, {
    continuous: () => continuous,
    select: index => events.push(index),
    afterScroll: () => events.push('remember'),
  });
  const flush = () => {
    for (const [id, run] of frames) { frames.delete(id); run() }
  };
  const notify = () => viewport.dispatchEvent(new Event('scroll'));
  return { viewport, pages, scroll, events, flush, notify, release };
}

test('a queued jump does not swallow a following manual scroll', t => {
  const { scroll, viewport, notify, flush, events } = stack(t);
  scroll.jump(2, 0);
  assert.equal(viewport.scrollTop, 400);
  notify();
  flush();
  assert.deepEqual(events, ['remember']);
  scroll.jump(1, 0);
  notify();
  viewport.scrollTop = 916;
  notify();
  flush();
  assert.deepEqual(events, ['remember', 3, 'remember']);
});

test('a single page retains its inset and cancels pending work when unmounted', t => {
  const { scroll, viewport, notify, flush, events, release } = stack(t, false);
  scroll.jump(2, 0, 36);
  assert.equal(viewport.scrollTop, 372);
  notify();
  flush();
  assert.deepEqual(events, ['remember']);
  notify();
  release.abort();
  notify();
  flush();
  assert.deepEqual(events, ['remember']);
});

test('retain the direction of a live selection, but never restore detached nodes', t => {
  const { scroll, viewport, pages } = stack(t);
  const calls = [];
  const selection = { anchorNode: pages[1], anchorOffset: 6, focusNode: pages[0], focusOffset: 2,
    setBaseAndExtent: (...args) => calls.push(args) };
  viewport.ownerDocument = { getSelection: () => selection };
  viewport.contains = node => pages.includes(node);
  scroll.jump(2, .25);
  scroll.keepSelection(2, offset => assert.equal(offset, .25));
  assert.deepEqual(calls, [[pages[1], 6, pages[0], 2]]);
  scroll.keepSelection(2, () => pages.splice(1, 1));
  assert.equal(calls.length, 1);
});
