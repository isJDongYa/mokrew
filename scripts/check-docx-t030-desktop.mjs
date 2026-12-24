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
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { localDocxDriver } from './check-docx-visual-desktop.mjs';

export const t030Fixtures = ['docx-04-multilingual-formatting.docx'];
const font = '.document-ribbon:not([hidden]) input[aria-label="字体"]';
const pane = '.word-font-combo-menu', query = pane + ' input[aria-label="筛选字体"]';
const option = name => pane + ' [role=option][aria-label="' + name + '"]';
const key = name => name.trim().normalize('NFKC').toLowerCase();

export async function checkDocxT030(context) {
  const { evaluate, call, mouseClick, mousePoint, passed, project, resize, shot, until } = context;
  const { scenario, observe, line, select, record, status, word, typing, press, history } = localDocxDriver(context);
  const name = t030Fixtures[0], bytes = readFileSync(join(project, name));
  const p = line('E0000003'), preview = '.document-body .word-font-hover-preview';
  const idle = () => evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
  const show = async () => {
    // Font controls are replaced when the selected script changes.
    // Wait until the pending selection paint has committed before aiming.
    await idle();
    // The caret is a decorative glyph. Hit its own geometry through the input.
    const at = await evaluate('(' + (selector => {
      const control = document.querySelector(selector);
      const box = control.parentElement.querySelector('.word-font-combo-caret').getBoundingClientRect();
      const x = box.x + box.width / 2, y = box.y + box.height / 2;
      if (!box.width || document.elementFromPoint(x,y) !== control) throw new Error('Unreachable font arrow');
      return { x, y };
    }).toString() + ')(' + JSON.stringify(font) + ')');
    await call('Input.dispatchMouseEvent', { type:'mouseMoved', ...at });
    for (const type of ['mousePressed', 'mouseReleased']) {
      await call('Input.dispatchMouseEvent', { type, ...at, button:'left', buttons:type === 'mousePressed' ? 1 : 0, clickCount:1 });
    }
    await observe(pane + ' [data-word-font-ready]');
    await observe(query);
    return at;
  };
  const leave = async selected => {
    await press('Escape', 'Escape', 27);
    await until(() => evaluate('!document.querySelector(".word-font-combo-menu,.word-font-hover-preview") && ' +
      (selected ? 'getSelection().direction === "backward" && ' : 'getSelection().isCollapsed && ') +
      'getSelection().toString()===' + JSON.stringify(selected)), 'return to the original selection');
  };
  const readMenu = () => evaluate('(' + (selector => {
    const pane = document.querySelector(selector);
    const rows = [...pane.querySelectorAll('[role=option]')];
    return { groups:[...pane.querySelectorAll('.word-font-section')].map(el => el.textContent), names:rows.map(el => el.ariaLabel),
      current:rows.filter(el => el.ariaSelected === 'true').map(el => el.ariaLabel) };
  }).toString() + ')(' + JSON.stringify(pane) + ')');
  const measure = () => evaluate('(' + (selector => {
    const p = document.querySelector(selector);
    const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
    const styles = [];
    while (walker.nextNode()) {
      const node = walker.currentNode;
      if (node.parentElement.closest('[aria-hidden=true],[contenteditable=false]')) continue;
      const { fontFamily, fontSize, fontWeight, fontStyle, color } = getComputedStyle(node.parentElement);
      for (const char of node.data) styles.push([char, fontFamily, fontSize, fontWeight, fontStyle, color]);
    }
    return styles;
  }).toString() + ')(' + JSON.stringify(p) + ')');
  await resize(1760, 980);
  await scenario(name);
  const original = await word(), baseline = await status(), part = original.blocks[3];
  const stop = part.text.indexOf('Bold') + 4;
  for (const end of [2, 4, 7]) {
    const range = await select(p, p, 2, end, true);
    await show();
    assert.deepEqual((await readMenu()).current, [end<=4 ? part.runs[0].eastAsiaFont : part.runs[0].fontFamily]);
    await shot(end === 2 ? 't030-caret' : end===4 ? 't030-chinese' : 't030-uniform');
    await leave(range);
    assert.equal(await evaluate('getSelection().focusOffset'), 2);
    assert.equal((await status()).revision, baseline.revision);
  }
  const selected = await select(p, p, 1, stop, true);
  const initial = await measure();
  assert.equal(selected, part.text.slice(1, stop));
  const at = await show(), menu = await readMenu();
  assert.deepEqual(menu.current, [part.runs[0].fontFamily]);
  assert.ok(menu.groups.includes('已用字体') && menu.groups.includes('本机字体'));
  const available = await evaluate('window.queryLocalFonts().then(fonts => fonts.map(f => f.family))');
  const all = new Set(menu.names.map(key));
  assert.equal(all.size, menu.names.length, 'a family shared by document, theme and device appears only once');
  for (const name of [...available, ...original.fonts.map(f => f.name)]) assert.ok(all.has(key(name)), name);
  const inactive = () => evaluate('Array.from(CSS.highlights.get("word-paper-inactive") ?? [], r => r.toString()).join("")');
  assert.equal(await inactive(), selected, 'opening the list preserves the inactive paper selection');
  await shot('t030-local-list');
  await typing('eorg');
  await until(async () => (await readMenu()).names.length === 1, 'search by middle of font name');
  assert.deepEqual((await readMenu()).names, ['Georgia']);
  const move = async selector => {
    await call('Input.dispatchMouseEvent', { type:'mouseMoved', ...await mousePoint(selector) });
    await idle();
  };
  await move(option('Georgia'));
  await observe(preview);
  const hovering = await measure();
  assert.equal(hovering.length, initial.length);
  for (let i = 0; i < hovering.length; i++) {
    if (i < 1 || i >= stop) assert.deepEqual(hovering[i], initial[i]);
    else assert.ok(hovering[i][1].includes('Georgia'), 'preview in target position ' + i);
  }
  assert.equal((await status()).revision, baseline.revision);
  await shot('t030-hover-on-paper');
  await move(query);
  assert.equal(await evaluate('document.querySelectorAll(".word-font-hover-preview").length'), 0);
  assert.deepEqual(await measure(), initial);
  assert.equal(await inactive(), selected, 'moving off a font restores the original range before closing the menu');
  await shot('t030-leave-paper');
  await leave(selected);
  assert.deepEqual((await word()).blocks, original.blocks);
  assert.equal((await status()).cursor, baseline.cursor);

  // Record one actual choice to seed Recently used, then undo that preparatory edit.
  await show();
  await typing('Geor');
  await observe(option('Georgia'));
  await mouseClick(option('Georgia'));
  await until(async () => (await status()).cursor === baseline.cursor + 1, 'seed recent font with a real selection');
  // A runtime revision can precede the next editable paper projection. Select
  // the mixed range only after every affected glyph is actually on the page.
  await until(async () => {
    const applied = await measure();
    return applied.length === initial.length && applied[0][1] === initial[0][1]
      && applied.slice(1, stop).every(glyph => glyph[1].includes('Georgia'));
  }, 'newly committed family visible on the paper');
  await idle();
  const mixed = await select(p, p, 0, stop, true);
  await show();
  assert.equal(await evaluate('document.querySelector(' + JSON.stringify(font) + ').value'), '混合');
  assert.deepEqual((await readMenu()).current, []);
  assert.equal(await inactive(), mixed);
  await shot('t030-mixed');
  await leave(mixed);
  assert.equal((await status()).cursor, baseline.cursor + 1);
  await history('撤销');
  await until(async () => (await status()).cursor === baseline.cursor && !(await status()).dirty, 'restore initial file');
  await observe('.document-ribbon:not([hidden]) button[aria-label="重做"]:enabled');
  await idle();
  assert.equal(await select(p, p, 1, stop, true), selected);
  const restored = await status();
  await show();
  const recent = await readMenu();
  assert.equal(recent.groups[0], '最近使用');
  assert.equal(recent.names[0], 'Georgia');
  assert.equal(recent.names.filter(n => key(n) === 'georgia').length, 1);
  assert.deepEqual(recent.current, menu.current);
  await shot('t030-recent');
  await leave(selected);
  assert.equal((await status()).revision, restored.revision);
  assert.deepEqual(await measure(), initial);
  assert.deepEqual((await word()).blocks, original.blocks);
  assert.deepEqual(readFileSync(join(project, name)), bytes);
  record('t030-font-menu', name, { at, selected, current:menu.current, groups:menu.groups, unique:all.size,
    local:new Set(available.map(key)).size, recent:recent.names.slice(0, 6), hovered: hovering.slice(0, stop + 1) });
  passed('DOCX-T-030 arrow, current, local, document and recent fonts, unique families, filtering, hover and selection restore');
}
