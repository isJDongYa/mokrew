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
import test from 'node:test';
import assert from 'node:assert/strict';
import {
  ScrollBoxState,
  VirtualListCache,
  VirtualListState,
  getVisibleVirtualItems,
  rect,
  renderVirtualListItems,
} from '../dist/index.js';

test('virtual list computes visible variable-height rows', () => {
  const state = new VirtualListState({ viewportHeight: 5 });
  state.scrollTo(2);

  const visible = getVisibleVirtualItems([
    { id: 'a', height: 3 },
    { id: 'b', height: 4 },
    { id: 'c', height: 2 },
  ], state);

  assert.deepEqual(visible.map((entry) => ({
    index: entry.index,
    id: entry.item.id,
    offset: entry.offsetLine,
    height: entry.visibleHeight,
  })), [
    { index: 0, id: 'a', offset: 2, height: 1 },
    { index: 1, id: 'b', offset: 0, height: 4 },
  ]);
});

test('virtual list caches finished item renders by width and version', () => {
  let renderCount = 0;
  const item = {
    id: 'a',
    height: 1,
    version: 1,
    finished: true,
    render(width) {
      renderCount += 1;
      return [`a:${width}:${renderCount}`];
    },
  };
  const cache = new VirtualListCache();

  assert.deepEqual(renderVirtualListItems([item], { width: 10, cache }), ['a:10:1']);
  assert.deepEqual(renderVirtualListItems([item], { width: 10, cache }), ['a:10:1']);
  assert.equal(renderCount, 1);

  item.version = 2;
  assert.deepEqual(renderVirtualListItems([item], { width: 10, cache }), ['a:10:2']);
  assert.equal(renderCount, 2);
});

test('scrollbox keeps sticky end until the user scrolls away', () => {
  const state = new ScrollBoxState({
    viewport: rect(0, 0, 10, 4),
    contentWidth: 10,
    contentHeight: 10,
    stickyY: 'end',
  });

  assert.equal(state.offsetY, 6);
  state.updateContentSize(10, 12);
  assert.equal(state.offsetY, 8);

  state.scrollBy(0, -2);
  assert.equal(state.offsetY, 6);
  state.updateContentSize(10, 14);
  assert.equal(state.offsetY, 6);

  state.scrollToEnd();
  state.updateContentSize(10, 16);
  assert.equal(state.offsetY, 12);
});
