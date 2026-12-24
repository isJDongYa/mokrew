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

// Screen order is independent of DOM order. Inspect the rendered box and
// window name for each Dock, and keep an edited divider as a restart marker.
export async function checkDockLayout(evaluate, until, call, side, previous) {
  const geometry = () => evaluate(`Array.from(document.querySelectorAll('#docks > .dock'), dock => {
    const r = dock.getBoundingClientRect();
    return [dock.dataset.dock, dock.dataset.window, r.x, r.y, r.width, r.height];
  })`);
  await until(() => evaluate("document.querySelectorAll('#docks > .dock').length === 2"), 'restore both Docks after exit');
  const start = await geometry();
  assert.deepEqual(start.map(row => row.slice(0, 2)), [['1', 'sessions'], ['2', 'session']]);
  assert.ok(start[0][2] < start[1][2] && start[0][4] < start[1][4], 'tree stays left of the wider session');
  if (previous) assert.deepEqual(start, previous, 'reopening restores the exact divider instead of resetting it');
  if (!side) return;
  const rail = id => evaluate(`document.querySelector('#activity [data-rail-view="${id}"]').click()`);
  if (!previous) {
    await evaluate(`document.querySelector('[data-dock="1"] [role=separator]').dispatchEvent(
      new KeyboardEvent('keydown', { key: 'ArrowRight', bubbles: true, cancelable: true }))`);
    assert.ok((await geometry())[0][4] > start[0][4], 'divider moved before the restart');
  }
  const resized = await geometry();
  for (const sequence of [
    ['sessions', 'session', 'sessions', 'session'],
    ['sessions', 'editor', 'sessions', 'session', 'editor', 'session'],
  ]) {
    for (const id of sequence) await rail(id);
    assert.deepEqual(await geometry(), resized, 'rail sequence restores Dock geometry: ' + sequence.join(', '));
  }
  const doubleClickTitle = async () => {
    const point = await evaluate(`(() => {
      const r = document.querySelector('[data-dock="${side}"] .window-title').getBoundingClientRect();
      return { x: r.left + r.width / 2, y: r.top + r.height / 2 };
    })()`);
    for (const clickCount of [1, 2]) {
      for (const type of ['mousePressed', 'mouseReleased']) {
        await call('Input.dispatchMouseEvent', { type, ...point, button: 'left', clickCount });
      }
    }
  };
  await evaluate(`document.querySelector('[data-dock="${side}"] .dock-nav-menu').dispatchEvent(
    new MouseEvent('dblclick', { bubbles: true, cancelable: true }))`);
  assert.deepEqual(await geometry(), resized, 'header buttons do not toggle the Dock');
  await doubleClickTitle();
  const expanded = await geometry();
  assert.deepEqual(expanded.map(row => row[0]), [String(side)], 'double-click maximizes the selected Dock');
  await doubleClickTitle();
  assert.deepEqual(await geometry(), resized, 'double-click restores the exact split');
  await evaluate(`document.querySelector('[data-dock="${side}"] .dock-nav-menu').click()`);
  await evaluate(`document.querySelector('[role=menuitem]:is([aria-label="最大化"],[aria-label="Maximize"])').click()`);
  const only = await geometry();
  assert.deepEqual(only, expanded, 'the menu and title bar maximize identically');
  assert.equal(only.length, 1);
  assert.equal(only[0][0], String(side));
  assert.ok(only[0][4] > resized[1][4]);
  return resized;
}
