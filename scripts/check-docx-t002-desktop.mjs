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
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { setupWordRibbon } from './check-docx-top-desktop.mjs';

export const t002Fixtures = ['docx-01-operations-handbook.docx'];

export async function checkDocxT002(context) {
  const { activeDocument, call, evaluate, project, shot, passed, until } = context;
  const { click, exit, press, observe, idle, select, status, word, line, name, record } = await setupWordRibbon(context, t002Fixtures[0]);
  const trigger = '.document-ribbon:not([hidden]) .office-file-menu';
  const menu = '.word-file-menu[role=menu]';
  const commands = menu + ' .word-file-commands';
  const recent = menu + ' .word-file-recent:not([hidden])';
  const submenu = menu + ' .word-file-submenu:not([hidden])';
  const expected = ['新建…', '打开', '保存', '另存为', '导出 PDF', '导出页面图片', '打印', '打印预览'];
  const hash = () => createHash('sha256').update(readFileSync(join(project, name))).digest('hex');
  const original = hash(), id = await activeDocument(), initial = await status();
  const title = line('E0000000'), before = await word();
  const selected = await select(title, title, 2, 9);
  assert.equal(selected, '观测站运行手册');
  const selection = () => evaluate('(' + (() => {
    const s = getSelection();
    const offset = (node, n) => {
      const owner = (node instanceof Element ? node : node?.parentElement)?.closest('[data-paragraph]');
      if (!owner) return;
      const r = new Range();
      r.selectNodeContents(owner);
      r.setEnd(node, n);
      return [owner.dataset.paragraph, r.toString().length];
    };
    return { text: s.toString(), anchor: offset(s.anchorNode, s.anchorOffset), focus: offset(s.focusNode, s.focusOffset) };
  }).toString() + ')()');
  const range = await selection();
  assert.equal(range.anchor[1], 2);
  assert.equal(range.focus[1], 9);
  const trace = [];
  async function intact() {
    await idle();
    assert.equal(await activeDocument(), id);
    const now = await status();
    for (const key of ['revision', 'cursor', 'dirty', 'path']) assert.equal(now[key], initial[key], key);
    assert.deepEqual(await word(), before);
    assert.deepEqual(await selection(), range);
    assert.equal(hash(), original);
  }
  async function open(part) {
    const point = await evaluate('(' + ((trigger, part) => {
      const button = document.querySelector(trigger);
      const glyph = button.querySelector(part === 'arrow' ? '.icon:last-child' : '.icon:first-child');
      const text = document.createTreeWalker(button, NodeFilter.SHOW_TEXT).nextNode();
      const range = new Range();
      range.selectNodeContents(text);
      const box = (part === 'text' ? range : glyph).getBoundingClientRect();
      const x = box.x + box.width / 2, y = box.y + box.height / 2;
      if (!box.width || !box.height || !button.contains(document.elementFromPoint(x, y))) throw new Error('File control obscured');
      return { x, y };
    }).toString() + ')(' + JSON.stringify(trigger) + ',' + JSON.stringify(part) + ')');
    for (const type of ['mousePressed', 'mouseReleased']) {
      await call('Input.dispatchMouseEvent', { type, ...point, button: 'left', buttons: type === 'mousePressed' ? 1 : 0, clickCount: 1 });
    }
    await observe(menu);
    await observe(recent);
    await idle();
    const panel = await evaluate('(' + ((commands, recent) => {
      const left = document.querySelector(commands), right = document.querySelector(recent);
      const a = left.getBoundingClientRect(), b = right.getBoundingClientRect();
      const controls = [...left.querySelectorAll('[role=menuitem]')].map(item => ({
        label: item.ariaLabel, current: item.getAttribute('aria-current'),
        disabled: item.matches(':disabled,[aria-disabled=true]'), reason: item.title,
      }));
      return { controls, separators: left.querySelectorAll('.menu-separator').length, recent: right.textContent,
        columns: a.width > 0 && b.width > 0 && a.right <= b.left + 1 && Math.min(a.bottom, b.bottom) > Math.max(a.top, b.top) };
    }).toString() + ')(' + JSON.stringify(commands) + ',' + JSON.stringify(recent) + ')');
    assert.equal(panel.columns, true);
    assert.deepEqual(panel.controls.slice(0, expected.length).map(entry => entry.label), expected);
    assert.ok(panel.separators >= 2);
    assert.ok(panel.recent.includes(name));
    assert.deepEqual(panel.controls.filter(item => item.current === 'true').map(item => item.label), ['打开']);
    for (const item of panel.controls.filter(item => item.disabled)) assert.ok(item.reason.trim(), 'disabled reason for ' + item.label);
    trace.push({ part, point, panel });
    await shot('t002-file-' + part + '-' + trace.length);
  }

  await open('icon');
  await exit(menu);
  await intact();
  await open('text');
  await exit(menu);
  await intact();
  await open('text');
  await click(commands + ' [aria-label="打印"] + .word-file-expand');
  await observe(submenu);
  const printActions = await evaluate('Array.from(document.querySelectorAll(' +
    JSON.stringify(submenu + ' [role=menuitem]') + '), item => item.ariaLabel)');
  assert.deepEqual(printActions, ['打印', '打印预览', '手动双面打印']);
  await shot('t002-file-print-submenu');
  await press('Escape', 'Escape', 27);
  await until(() => evaluate('!document.querySelector(".word-file-submenu")?.getClientRects().length && ' +
    '!!document.querySelector(".word-file-menu .word-file-recent")?.getClientRects().length'), 'Escape from print to recent');
  await observe(commands + ' [aria-label="打开"][aria-current=true]');
  await shot('t002-file-return-recent');
  await exit(menu);
  await intact();
  await open('arrow');
  assert.deepEqual(trace.at(-1).panel, trace[0].panel);
  const parent = commands + ' [aria-label="打印"]';
  await click(parent + ' + .word-file-expand');
  await observe(submenu);
  for (let i = 0; i < 2; ++i) {
    await press('ArrowRight', 'ArrowRight', 39);
    await observe(submenu + ' [aria-label="打印"]:focus');
    await press('ArrowLeft', 'ArrowLeft', 37);
    await observe(parent + '[aria-current=true]:focus');
    await observe(parent + ' + [aria-expanded=false]');
    assert.equal(await evaluate('document.querySelector(".word-file-submenu").getClientRects().length'), 0);
  }
  await shot('t003-left-print');
  await press('ArrowDown', 'ArrowDown', 40);
  await observe(commands + ' [aria-label="打印预览"]:focus');
  const outside = await evaluate('(' + (() => {
    const panel = document.querySelector('.word-file-menu').getBoundingClientRect();
    const x = panel.right + 36, y = panel.top + 28;
    if (document.elementFromPoint(x, y)?.matches('.overlay-layer > .backdrop')) return { x, y };
  }).toString() + ')()');
  assert.ok(outside, 'backdrop outside File');
  for (const type of ['mousePressed', 'mouseReleased']) {
    await call('Input.dispatchMouseEvent', { type, ...outside, button: 'left', buttons: type === 'mousePressed' ? 1 : 0, clickCount: 1 });
  }
  await until(() => evaluate('!document.querySelector(".word-file-menu")'), 'outside closes File');
  await intact();
  record('t003-arrow', name, { id, range, outside, parent: '打印', reopened: true, next: '打印预览', retained: true });
  passed('DOCX-T-003 file arrow, nested arrows twice, parent, sibling and outside cancel');
  await shot('t002-restored-title');
  record('t002-file', name, { id, range, sha256: original, trace, printActions, returnedToRecent: true, selectionAndAstUnchanged: true });
  passed('DOCX-T-002 icon and label open the same File menu, local order, disabled reasons, nested Escape and original selection');
}
