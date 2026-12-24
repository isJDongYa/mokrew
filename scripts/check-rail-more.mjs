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
import { setTimeout as delay } from 'node:timers/promises';

// Exercise the real hover boundary and hit targets, then leave the Archive dock open.
export async function checkRailMore({ evaluate, call, until, shot }) {
  const control = id => 'document.querySelector("#activity [data-rail-view=' + id + ']")';
  const more = control('more');
  const archive = control('archived');
  const expanded = () => evaluate(more + '.ariaExpanded === "true" && !' + archive + '.closest(".rail-strip").hidden');
  const closed = () => evaluate(more + '.ariaExpanded === "false" && !' + archive + '.getClientRects().length');
  const box = selector => evaluate(selector + '.getBoundingClientRect().toJSON()');
  const move = (x, y) => call('Input.dispatchMouseEvent', { type: 'mouseMoved', x, y });
  const click = async ({ left, top, width, height }) => {
    for (const type of ['mousePressed', 'mouseReleased']) {
      await call('Input.dispatchMouseEvent', { type, x: left + width / 2, y: top + height / 2, button: 'left', clickCount: 1 });
    }
  };
  const key = async (key, windowsVirtualKeyCode, modifiers = 0) => {
    await call('Input.dispatchKeyEvent', { type: 'keyDown', key, windowsVirtualKeyCode, modifiers, text: key === 'Enter' ? '\r' : '' });
    await call('Input.dispatchKeyEvent', { type: 'keyUp', key, windowsVirtualKeyCode, modifiers });
  };
  assert.deepEqual(await evaluate('[...document.querySelectorAll("#activity .rail-utility button")].filter(b => b.getClientRects().length).map(b => b.dataset.railView)'), ['account', 'more']);
  assert.equal(await evaluate('document.querySelectorAll("#activity .rail-main [data-rail-view=archived]").length'), 0);
  assert.ok(await closed());
  const trigger = await box(more);
  assert.ok(trigger.top >= (await box(control('account'))).bottom);
  assert.equal(trigger.bottom, (await box('document.querySelector("#status")')).top);
  const y = trigger.top + trigger.height / 2;
  await move(trigger.left + trigger.width / 2, y);
  await until(expanded, 'hover on More opens the extra toolbar');
  const strip = await box(archive + '.closest(".rail-strip")');
  assert.ok(strip.left > trigger.right && strip.bottom === trigger.bottom);
  const item = await box(archive);
  await move((strip.left + trigger.right) / 2, y);
  await delay(240);
  assert.ok(await expanded(), 'pausing in the visual gap does not start the close timer');
  await move(item.left + item.width / 2, item.top + item.height / 2);
  await delay(240);
  assert.ok(await expanded(), 'crossing the gap keeps the toolbar open');
  await until(() => evaluate('document.querySelector("[role=tooltip]")?.textContent === ' + archive + '.ariaLabel'), 'Archive hover label');
  await shot('rail-more');
  await move(280, 100);
  await until(closed, 'leaving the extra toolbar dismisses it');
  await click(trigger);
  await move(280, 100);
  await delay(240);
  assert.ok(await expanded(), 'click holds the toolbar open');
  await click(trigger);
  assert.ok(await closed());
  await evaluate(more + '.focus()');
  await key('ArrowRight', 39);
  assert.ok(await evaluate('document.activeElement === ' + archive));
  await key('Escape', 27);
  assert.ok(await closed());
  assert.ok(await evaluate('document.activeElement === ' + more));
  await key('Enter', 13);
  assert.ok(await evaluate('document.activeElement === ' + archive), 'Enter opens More and focuses Archive');
  await key('F10', 121, 8);
  assert.ok(await closed());
  assert.equal(await evaluate('document.querySelectorAll("[role=menu] [role=menuitem]").length'), 8);
  await key('Escape', 27);
  await click(trigger);
  await click(item);
  await until(() => evaluate('Boolean(document.querySelector(".dock[data-view=archived]"))'), 'Archive activated from More');
  assert.ok(await closed());
  assert.equal(await evaluate(more + '.dataset.selected'), 'true');
}
