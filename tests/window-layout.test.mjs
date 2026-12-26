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
import { test } from 'node:test';
import { tabKey } from '../dist/tree/node_modules/@mokrew/workbench/dist/workbench.js';
import { showGrowthWindow, growthWindow, editorTab, captureWindowLayout, changeWindowLayout, displayedDocks, initialWindowLayout, occupiedDocks,
  readWindowLayoutPresets, restoreWindowLayout, validWindowLayout, windowKind } from '../dist/tree/node_modules/@mokrew/workbench/dist/window-layout.js';

const apply = changeWindowLayout;
const show = (l, window, dock) => apply(l, { type: 'show', window, dock });
const hide = (l, ...docks) => apply(l, { type: 'hide', docks });
const resize = (l, dock, direction, delta) => apply(l, { type: 'resize', dock, direction, delta, minimum: 600 });
const reopen = l => restoreWindowLayout(JSON.parse(JSON.stringify(captureWindowLayout(l))), 1818);
const toggle = (l, window) => {
  const current = occupiedDocks(l).find(item => item.window === window);
  return current ? hide(l, current.id) : show(l, window);
};
const rect = (layout, id) => occupiedDocks(layout).find(d => d.id === id).rect;
const rects = l => occupiedDocks(l).map(d => [d.id, d.window, d.rect]);

test('ordinary rail toggles never transpose the sidebar and conversation, including across restarts', () => {
  const start = resize(initialWindowLayout(1818), 1, 'right', 482);
  for (const sequence of [
    ['sessions', 'session', 'sessions', 'session'],
    ['session', 'sessions', 'session', 'sessions'],
    ['sessions', 'editor', 'sessions', 'session', 'editor', 'session'],
    ['sessions', 'terminal', 'sessions', 'session', 'terminal', 'session'],
    ['session', 'sessions', 'session', 'editor', 'sessions', 'editor'],
  ]) {
    let current = start;
    for (const item of sequence) current = reopen(toggle(current, item));
    assert.deepEqual(rects(current), rects(start), sequence.join(' '));
  }
});

test('maximizing, switching focus, compact rendering and restarting keep the unmaximized splits', () => {
  const base = resize(show(show(initialWindowLayout(1830), 'editor'), 'terminal'), 3, 'down', -980);
  for (const { id } of occupiedDocks(base)) {
    const full = apply(base, { type: 'maximize', dock: id });
    for (const compact of [true, false]) {
      assert.deepEqual(displayedDocks(full, compact).map(item => item.id), [id]);
      assert.deepEqual(rects(full), rects(base));
    }
    assert.equal(captureWindowLayout(full).maximized, undefined);
    assert.equal(full.maximized, id);
    assert.deepEqual(reopen(full), { ...base, focus: id });
    const switched = show(full, id === 2 ? 'sessions' : 'session');
    assert.equal(switched.maximized, switched.focus);
    assert.deepEqual(rects(reopen(switched)), rects(base));
    assert.deepEqual(rects(apply(switched, { type: 'maximize', dock: switched.focus })), rects(base));
    const hidden = hide(full, id);
    assert.equal(hidden.maximized, undefined);
    assert.deepEqual(rects(show(reopen(hidden), full.docks[id - 1].window)), rects(base));
  }
});

function permutations(values) {
  return values.length ? values.flatMap(i => permutations(values.filter(v => v !== i)).map(rest => [i, ...rest])) : [[]];
}

test('all opening and folding orders preserve customized widths and the editor/terminal split', () => {
  const full = resize(resize(show(show(initialWindowLayout(2300), 'terminal'), 'editor'), 2, 'right', -370), 3, 'down', 480);
  const orders = permutations([1, 2, 3, 4]);
  for (const close of orders) {
    const empty = close.reduce((state, id) => hide(state, id), full);
    for (const open of orders) {
      let state = reopen(empty);
      for (const id of open) state = show(state, full.docks[id - 1].window);
      assert.deepEqual(rects(state), rects(full));
    }
  }
});

test('explicitly reversed and vertical custom splits survive hiding, moving, presets and reloading', () => {
  for (const direction of ['left', 'down', 'right', 'up']) {
    let layout = apply(initialWindowLayout(), { type: 'split', dock: 1, window: 'session', direction });
    if (direction === 'left') layout = resize(layout, 2, 'right', -2600);
    assert.deepEqual(rects(reopen(layout)), rects(layout));
    const preset = readWindowLayoutPresets([{ name: 'User', layout: hide(layout, 2, 1) }])[0].layout;
    const opened = show(show(preset, 'sessions'), 'session');
    assert.deepEqual(rects(opened), rects(layout));
    assert.deepEqual(rects(show(show(show(opened, 'session', 1), 'session', 2), 'sessions')), rects(layout));
  }
});

test('a four-way junction resizes just the grabbed segment and retains hidden siblings', () => {
  for (const vertical of [false, true]) {
    const across = vertical ? 'down' : 'right';
    const along = vertical ? 'right' : 'down';
    let grid = initialWindowLayout(5000);
    if (vertical) grid = apply(grid, { type: 'split', dock: 1, window: 'session', direction: across });
    grid = apply(grid, { type: 'split', dock: 1, window: 'editor', direction: along });
    grid = apply(grid, { type: 'split', dock: 2, window: 'terminal', direction: along });
    const extra = apply(grid, { type: 'split', dock: 3, window: 'files', direction: along });
    grid = hide(extra, extra.assignments.files);
    for (const dock of [1, 3]) {
      const resized = resize(grid, dock, across, 1170);
      const span = vertical ? 'height' : 'width';
      assert.equal(rect(resized, dock)[span], 6170);
      assert.equal(rect(resized, dock + 1)[span], 3830);
      const other = dock === 1 ? 3 : 1;
      assert.deepEqual(rects(resized).slice(other - 1, other + 1), rects(grid).slice(other - 1, other + 1));
      const opened = show(reopen(resized), 'files');
      assert.equal(rect(opened, opened.assignments.files)[span], rect(resized, 3)[span]);
      assert.deepEqual(rects(hide(opened, opened.assignments.files)), rects(resized));
    }
  }
});

test('all eight slots retain position and size after closing a subset and reopening in reverse order', () => {
  const windows = ['sessions', 'session', 'editor', 'terminal', 'browser', 'files', 'search', 'archived'];
  const full = windows.reduce((state, window, index) => show(state, window, index + 1), initialWindowLayout());
  const original = rects(full);
  assert.throws(() => apply(full, { type: 'split', dock: 2, window: 'skills', direction: 'left' }), /八个 Dock/u);
  assert.deepEqual(rects(full), original);
  const moved = apply(full, { type: 'split', dock: 2, window: 'files', direction: 'left' });
  assert.equal(occupiedDocks(moved).length, 8);
  assert.equal(rect(moved, 6).x + rect(moved, 6).width, rect(moved, 2).x);
  for (let mask = 0; mask < 256; mask++) {
    const ids = full.docks.filter(dock => mask & (1 << (dock.id - 1))).map(dock => dock.id);
    let state = reopen(hide(full, ...ids));
    for (const id of ids.reverse()) state = show(state, windows[id - 1]);
    assert.deepEqual(rects(state), rects(full));
  }
});

test('view replacements respect their assigned Dock, independent of focus and opening order', () => {
  const groups = [
    ['sessions', 'files', 'search', 'skills', 'templates', 'approvals'],
    ['session', 'archived', 'growth'],
    ['editor', 'editor-empty', 'document', 'image', 'browser', 'webpage'],
    ['terminal'],
  ];
  const base = show(show(initialWindowLayout(), 'editor'), 'terminal');
  for (const views of [groups.flat(), groups.flat().reverse()]) {
    let state = base;
    for (const view of views) {
      const target = groups.findIndex(group => group.includes(view)) + 1;
      state = show(apply(state, { type: 'focus', dock: target % 4 + 1 }), windowKind(view));
      assert.equal(state.focus, target);
      assert.deepEqual(occupiedDocks(state).map(item => item.rect), occupiedDocks(base).map(item => item.rect));
    }
  }
});

test('only the split tree persists, with no cached screen rectangles or temporary maximization', () => {
  const full = apply(show(initialWindowLayout(2310), 'editor'), { type: 'maximize', dock: 3 });
  const saved = captureWindowLayout(full);
  assert.ok(saved.partition);
  assert.ok(saved.docks.every(dock => !('rect' in dock)));
  assert.ok(!('maximized' in saved));
  assert.deepEqual(rects(reopen(full)), rects(full));
  const missing = { ...saved, partition: undefined };
  assert.deepEqual(restoreWindowLayout(missing, 1818), initialWindowLayout(1818));
  assert.deepEqual(readWindowLayoutPresets([{ name: 'bad', layout: missing }, { name: 'a', layout: saved }]),
    [{ name: 'a', layout: saved }]);
});

test('invalid partitions cannot produce duplicate or unbounded dock layouts', () => {
  for (const invalid of [1, null, {axis: 'x', share: 1, first: 1, second: 2},
    {axis: 'y', share: .5, first: 1, second: 1}, {axis: 'x', share: .3, first: 1, second: 42}]) {
    const layout = { ...initialWindowLayout(), partition: invalid };
    assert.equal(validWindowLayout(layout), false);
    assert.deepEqual(restoreWindowLayout(layout, 1818), initialWindowLayout(1818));
  }
});

test('Growth docks coexist with the session and retain individual positions across moves and restore', () => {
  const first = 'growth:metrics/dashboard';
  const second = 'growth:metrics/trace';
  const sidebar = 'growth:files.custom/folders';
  const start = initialWindowLayout();
  const side = showGrowthWindow(start, sidebar, 'sidebar');
  assert.equal(side.docks[0].window, sidebar);
  const panel = showGrowthWindow(side, first, 'panel');
  const both = showGrowthWindow(panel, second, 'bottom');
  const find = (state, window) => occupiedDocks(state).find(dock => dock.window === window);
  const session = find(both, 'session');
  assert.ok(find(both, first).rect.x > session.rect.x);
  assert.ok(find(both, second).rect.y >= session.rect.y + session.rect.height);
  assert.equal(occupiedDocks(both).length, 4);
  const moved = show(both, first, 8);
  const restored = reopen(hide(moved, 8));
  assert.equal(find(showGrowthWindow(restored, first, 'panel'), first).id, 8);
  const replaced = show(restored, 'terminal', 8);
  assert.equal(find(showGrowthWindow(replaced, first, 'panel'), 'terminal').id, 8);
  for (const bad of ['growth:bad', 'growth:../bad', 'growth:a/b/c', 'growth:../bad/../path', 'growth:abc/', 'growth:abc/1']) {
    assert.equal(growthWindow(bad), false);
  }
  for (const invalid of [0, '8', 9, {}]) {
    assert.equal(validWindowLayout({ ...moved, assignments: { ...moved.assignments, [first]: invalid } }), false);
  }
});

test('Growth editor tabs are scoped to files, owners, modes and the registered view', () => {
  const tab = { type: 'growth-editor', resource: 'draw/canvas', path: '/tmp/a.cad', name: 'a.cad', sessionId: 'session' };
  assert.equal(editorTab(tab), true);
  assert.equal(windowKind(tab.type), 'editor');
  assert.equal(editorTab({ ...tab, type: 'growth' }), false);
  for (const edit of [{ path: '/tmp/b.cad' }, { resource: 'draw/inspect' }, { sessionId: 'other' }, { readOnly: true }]) {
    assert.notEqual(tabKey(tab), tabKey({ ...tab, ...edit }));
  }
});
