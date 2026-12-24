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
import { setupWordRibbon } from './check-docx-top-desktop.mjs';

export const t016Fixtures = ['docx-01-operations-handbook.docx'];

export async function checkDocxT016(context) {
  const { evaluate, mousePoint, resize, shot, passed, until } = context;
  const { click, exit, idle, name, observe, p, press, record, select, status, word } = await setupWordRibbon(context, t016Fixtures[0]);
  const before = await status(), original = await word();
  const selection = await select(p, p, 0, 14, true);
  assert.equal(selection.length, 14);
  const ribbon = '.document-ribbon[data-word-ribbon]:not([hidden])';
  const more = ribbon + ' .office-tab-overflow[aria-label="更多选项卡"]';
  const menu = '.overlay-layer [role=menu]';
  const rows = [];
  const inspect = async (id, narrow = true) => {
    await idle();
    const row = await evaluate(`(() => {
      const ribbon = document.querySelector('${ribbon}');
      const dock = ribbon.closest('.dock').getBoundingClientRect();
      const track = ribbon.querySelector('.document-ribbon-tabs').getBoundingClientRect();
      const tabs = [...ribbon.querySelectorAll('[role=tab][data-office-tab]')].map(t => {
        const b = t.getBoundingClientRect();
        const visible = !t.inert && b.width > 0 && getComputedStyle(t).visibility === 'visible';
        return { id:t.dataset.officeTab, label:t.ariaLabel, selected:t.ariaSelected==='true', visible,
          hit:t.contains(document.elementFromPoint(b.x+b.width/2, b.y+b.height/2)),
          inside:b.left >= track.left-1 && b.right <= track.right+1,
          x:b.x, width:b.width, inert:t.inert };
      });
      return { dock:dock.width, tabs, more:!!ribbon.querySelector('.office-tab-overflow').offsetWidth,
        selection:getSelection().toString(), menu:!!document.querySelector('${menu}'),
        search:!!document.querySelector('.office-command-search') };
    })()`);
    rows.push(row);
    if (narrow) assert.equal(row.dock, 416);
    assert.equal(row.more, narrow);
    assert.equal(row.menu, false, 'tab menu must close when its trigger is hidden');
    assert.equal(row.search, false);
    assert.equal(row.selection, selection);
    assert.deepEqual(row.tabs.filter(t => t.selected).map(t => t.id), [id]);
    assert.ok(row.tabs.find(t => t.id === id).visible);
    for (const t of row.tabs) {
      if (t.visible) assert.ok(t.hit && t.inside, JSON.stringify(t));
      else assert.ok(t.inert && !t.hit, JSON.stringify(t));
    }
    return row;
  };
  const open = async row => {
    await click(more);
    await observe(menu);
    const entries = await evaluate(`[...document.querySelectorAll('${menu} button')].map(b => {
      const r = b.getBoundingClientRect();
      return { label:b.ariaLabel, checked:b.ariaChecked === 'true' || !!b.querySelector('.icon[style*="check.svg"]'),
        onScreen:r.x>=0 && r.y>=0 && r.right<=innerWidth+1 && r.bottom<=innerHeight+1,
        hit:b.contains(document.elementFromPoint(r.x+r.width/2,r.y+r.height/2)) };
    })`);
    row.entries = entries;
    assert.deepEqual(entries.map(e => e.label), row.tabs.map(t => t.label));
    assert.deepEqual(entries.filter(e => e.checked).map(e => e.label), row.tabs.filter(t => t.selected).map(t => t.label));
    assert.ok(entries.every(e => e.onScreen && e.hit), JSON.stringify(entries));
  };
  const choose = label => click(menu + ' button[aria-label="' + label + '"]');
  await resize(464, 980);
  await until(() => evaluate(`document.querySelector('${ribbon}').closest('.dock').offsetWidth===416`), '416 pixel dock');
  const home = await inspect('home');
  assert.equal(home.tabs.at(-1).id, 'developer');
  assert.ok(!home.tabs.at(-1).visible);
  await open(home);
  await shot('t016-home-more');
  await choose('开发工具');
  const last = await inspect('developer');
  await shot('t016-last');
  await open(last);
  await shot('t016-last-more');
  await choose('开始');
  await inspect('home');
  await press('End', 'End', 35);
  await inspect('developer');
  await press('Home', 'Home', 36);
  const back = await inspect('home');
  await shot('t016-keyboard-back');
  await open(back);
  await exit(menu);
  const cancelled = await inspect('home');
  await open(cancelled);
  await resize(1760, 980);
  const wide = await inspect('home', false);
  assert.ok(wide.tabs.every(t => t.visible));
  await mousePoint(ribbon + ' [data-office-tab="developer"]');
  await shot('t016-restored');
  const after = await status();
  for (const key of ['revision', 'cursor', 'dirty', 'path']) assert.equal(after[key], before[key]);
  assert.deepEqual((await word()).blocks, original.blocks);
  record('t016-tabs', name, { rows, cursor:after.cursor, revision:after.revision, selection });
  passed('DOCX-T-016');
}
