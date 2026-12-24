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
import { setupWordRibbon } from './check-docx-top-desktop.mjs';

export const t405Fixtures = ['docx-01-operations-handbook.docx'];
const ribbon = '.document-ribbon:not([hidden]) ';
const button = label => 'button[aria-label="' + label + '"]';
const item = label => '[role=menuitem][aria-label="' + label + '"]';
const tab = id => ribbon + '[data-office-tab="' + id + '"]';
const popup = '.office-group-popup';
const moreGroups = ribbon + '.office-group-overflow';
const moreTabs = ribbon + '.office-tab-overflow';

// Run inside the inspected renderer. Include the actual hit target at the
// trailing edge, where a clipped tab or a late overflow button can overlap.
export function inspectRibbon(selector) {
  const panel = document.querySelector(selector);
  const dock = panel.closest('.dock').getBoundingClientRect();
  const show = el => !!el?.offsetWidth && !el.closest('[inert]') && getComputedStyle(el).visibility === 'visible';
  const issue = [];
  const info = el => {
    const r = el.getBoundingClientRect();
    const label = el.ariaLabel;
    const xs = [r.left + 2, r.x + r.width / 2, r.right - 2];
    const targets = xs.map(x => document.elementFromPoint(x, r.y + r.height / 2));
    if (el.closest('.word-paste-split')) targets.push(document.elementFromPoint(r.right - 2,r.bottom - 6));
    const hits = targets.map(other => el.contains(other));
    if (r.left < dock.left - 0.5 || r.right > dock.right + 0.5 || r.top < 0 || r.bottom > innerHeight)
      issue.push([label,'outside',r.left,r.right]);
    if (!el.matches(':disabled') && hits.includes(false))
      issue.push([label,'obscured',...targets.map((other, i) => hits[i] ? null : other?.closest('[aria-label]')?.ariaLabel)]);
    const text = el.querySelector('.office-action-label');
    if (show(text)) {
      const b = text.getBoundingClientRect();
      if (b.left < r.left - 1 || b.right > r.right + 1) issue.push([label,'text',r.left,r.right,b.left,b.right]);
    }
    return { label, rect:[r.x,r.y,r.width,r.height], hits };
  };
  const tabs = [...panel.querySelectorAll('[data-office-tab]')].filter(show).map(el => ({ id:el.dataset.officeTab, ...info(el) }));
  const groups = [...panel.querySelectorAll('.office-group-slot')].map(slot => {
    const name = slot.querySelector('[role=group]')?.ariaLabel;
    const controls = [...slot.querySelectorAll('button[aria-label],input[aria-label],select[aria-label]')].filter(show);
    const items = controls.map(info);
    return { name, mode:slot.dataset.officeGroup, detail:slot.hasAttribute('data-word-condensed'), items };
  });
  const tail = groups.flatMap(g => g.items).at(-1)?.label;
  const extra = [...panel.querySelectorAll('.office-group-overflow,.office-tab-overflow,.office-ribbon-head > button:last-child')]
    .filter(show).map(info);
  return { width:innerWidth, dock:dock.width, active:panel.querySelector('[data-office-tab][aria-selected=true]')?.dataset.officeTab,
    tabs, groups, extra, tail, issue, selection:getSelection().toString(), direction:getSelection().direction };
}

export async function checkDocxT405(context) {
  const { call, evaluate, resize, shot, until, passed, project, valueOf } = context;
  const { name, p, idle, observe, word, status, select, record, press } = await setupWordRibbon(context,t405Fixtures[0]);
  const file = join(project,name), original = readFileSync(file), source = await word(), baseline = await status();
  const views = [], clicks = [], changes = [];
  const read = (fn, arg) => evaluate('(' + fn.toString() + ')(' + JSON.stringify(arg) + ')');
  const snapshot = () => read(inspectRibbon,ribbon);
  const reset = async (width, height = 980) => { await resize(width,height); await idle() };
  const dismiss = async selector => {
    await press('Escape','Escape',27);
    await until(() => read(s => !document.querySelector(s),selector), 'close ' + selector);
    await idle();
  };
  const click = async selector => {
    await observe(selector);
    const spot = await read(s => {
      const el = document.querySelector(s);
      const r = el.getBoundingClientRect();
      const x = Math.floor(r.right - 1), y = Math.floor(r.y + r.height / 2);
      const target = document.elementFromPoint(x,y);
      return { width:innerWidth, label:el.ariaLabel, hit:el.contains(target), target:target?.closest('[aria-label]')?.ariaLabel, x, y };
    },selector);
    assert.ok(spot.hit, JSON.stringify({selector,spot}));
    clicks.push(spot);
    const { x, y } = spot;
    for (const type of ['mousePressed','mouseReleased']) {
      await call('Input.dispatchMouseEvent', { type, x, y, button:'left', buttons:type === 'mousePressed' ? 1 : 0, clickCount:1 });
    }
  };
  const activate = async id => {
    const view = await snapshot();
    if (view.tabs.some(t => t.id === id)) await click(tab(id));
    else {
      await click(moreTabs);
      await click(item(id === 'home' ? '开始' : '开发工具'));
    }
    const after = await snapshot();
    assert.equal(after.active,id);
    assert.ok(after.tabs.some(t => t.id === id));
  };
  const check = (view,width) => {
    assert.equal(view.width,width);
    assert.equal(view.dock,width - 48);
    assert.equal(view.selection,sample);
    assert.equal(view.direction,'backward');
    assert.equal(view.active,'home');
    assert.deepEqual(view.issue,[],JSON.stringify({width,issue:view.issue}));
  };
  const open = async label => {
    await click(moreGroups);
    await observe(item(label));
    await click(item(label));
    await observe(popup + '[aria-label="' + label + '"]');
    const rect = await read(s => {
      const r = document.querySelector(s).getBoundingClientRect();
      return [r.left,r.top,innerWidth-r.right,innerHeight-r.bottom];
    },popup);
    assert.ok(rect.every(n => n >= -0.5),label + ' ' + rect);
  };
  await valueOf('.word-status-tools input[data-zoom]','104%');
  const sample = await select(p,p,0,14,true);
  assert.equal(sample,'设备交接  接班后先核对站点');
  // A width near the condensed margin change must not oscillate between
  // two layouts after a single resize, even across several animation frames.
  await reset(736);
  const frames = await read(s => new Promise(resolve => {
    const panel = document.querySelector(s);
    const rows = [];
    const frame = () => {
      rows.push([innerWidth,panel.clientWidth,panel.querySelector('.office-ribbon-body').clientWidth,
        panel.hasAttribute('data-word-condensed'),...Array.from(panel.querySelectorAll('.office-group-slot'),g => g.dataset.officeGroup)]);
      if (rows.length < 5) requestAnimationFrame(frame);
      else resolve(rows);
    };
    requestAnimationFrame(frame);
  }),ribbon);
  record('t405-reflow',name,{ frames });
  for (const current of frames) assert.deepEqual(current,frames[0],JSON.stringify(frames));
  for (const width of [1760,1440,1280,886,464]) {
    await reset(width);
    const view = await snapshot();
    check(view,width);
    const tail = view.tail;
    assert.ok(tail);
    const visible = view.groups.filter(g => g.mode !== 'hidden');
    if (width === 464) {
      assert.deepEqual(visible.slice(0,3).map(g => g.mode),['inline','inline','inline']);
      for (const label of ['字体','字号','加粗','左对齐','两端对齐','段落设置']) {
        assert.ok(visible.some(g => g.items.some(control => control.label === label)),label + ' on the 416 Dock');
      }
    } else assert.ok(visible.some(g => g.name === '编辑'));
    views.push(view);
    console.log(width,'tail',tail,visible.map(g=>g.name+'/'+g.mode).join(' '));
    await activate(view.tabs.at(-1).id);
    if (view.tabs.at(-1).id !== 'developer') await activate('developer');
    await shot('t405-' + width + '-last-tab');
    await activate('home');
    const compact = visible.at(-1).mode === 'compact';
    const terminal = compact ? ({ '编辑':'定位','样式与布局':'排列','选择':'选择','段落':'段落设置' })[tail] : tail;
    const panel = ({ '选择':item('选择当前段落'), '排列':item('文字环绕'),
      '段落设置':'dialog.word-settings[open]', '定位':'dialog.word-settings[open] [name=kind]' })[terminal];
    assert.ok(panel,JSON.stringify({ width,tail,compact,terminal }));
    if (compact) {
      await click(ribbon + '.office-group-trigger[aria-label="' + tail + '"]');
      await observe(popup);
      await shot('t405-' + width + '-compact');
      await click(popup + ' ' + button(terminal));
    } else await click(ribbon + '[data-office-group=inline] ' + button(terminal));
    await observe(panel);
    await shot('t405-' + width + '-terminal');
    await dismiss(panel);
    if (await read(s => !!document.querySelector(s),popup)) await dismiss(popup);
    check(await snapshot(),width);
    if (width === 464) {
      await click(ribbon + 'input[aria-label="字体"]');
      await observe('.word-font-combo-menu input[aria-label="筛选字体"]');
      await dismiss('.word-font-combo-menu');
      check(await snapshot(),width);
    }
    await open('样式');
    await observe(popup + ' select[aria-label="段落样式"]');
    await shot('t405-' + width + '-last-group');
    await dismiss(popup);
    await click(ribbon + button('折叠功能区'));
    await observe(ribbon + button('展开功能区') + '[aria-expanded=false]');
    await click(tab('home'));
    await observe(ribbon + button('固定功能区') + '[aria-expanded=true]');
    await click(ribbon + button('固定功能区'));
    await observe(ribbon + button('折叠功能区') + '[aria-expanded=true]');
    check(await snapshot(),width);
    record('t405-widths',name,{ sample, views, clicks, changes });
  }
  // At reduced height the list of omitted groups must scroll independently.
  await reset(464,380);
  await click(moreGroups);
  const menu = '[role=menu]:has(' + item('样式') + ')';
  await observe(menu);
  const region = await read(s => {
    const el = document.querySelector(s);
    const r = el.getBoundingClientRect();
    return { x:r.x+r.width/2, y:r.y+r.height/2, delta:el.scrollHeight-el.clientHeight };
  },menu);
  assert.ok(region.delta > 0,JSON.stringify(region));
  await call('Input.dispatchMouseEvent',{type:'mouseWheel', x:region.x,y:region.y, deltaX:0,deltaY:region.delta+100});
  await until(() => read(s => {
    const el = document.querySelector(s);
    return el.scrollTop > 0 && el.scrollHeight - el.clientHeight - el.scrollTop < 1;
  },menu),'scroll to the last hidden group');
  await shot('t405-overflow-scrolled');
  await click(item('样式'));
  await observe(popup + ' select[aria-label="段落样式"]');
  await dismiss(popup);
  await reset(464);
  await open('编辑');
  await reset(1760);
  await until(() => read(s => !document.querySelector(s),popup),'widening returns the commands from the popup');
  const restored = await snapshot();
  check(restored,1760);
  assert.deepEqual(restored.groups,views[0].groups);
  await shot('t405-restored');
  const measured=await homeFolds({read,resize,snapshot,check});
  changes.push(...measured.changes);
  const seen=measured.seen;
  await reset(1760);
  check(await snapshot(),1760);
  record('t405-switches',name,{ changes, widths:[...seen.values()].sort((a,b)=>a.width-b.width) });
  assert.deepEqual(await word(),source);
  assert.equal((await status()).cursor,baseline.cursor);
  assert.deepEqual(readFileSync(file),original);
  record('t405-widths',name,{ sample, views, clicks, changes, restored });
  passed('DOCX-T-405 last tab, group and command clicks, folding, overflow and return to wide view');
}

export async function homeFolds({read,resize,snapshot,check}) {
  const changes=[];
  // Find the actual switching pixels on the installed font set. Split at
  // responsive CSS boundaries as well, because a narrower rule can fit more
  // groups. Each endpoint below is a real viewport, not a simulated layout.
  const seen = new Map();
  const measure = async width => {
    if (seen.has(width)) return seen.get(width);
    await resize(width,980);
    await read(s => new Promise(done => {
      const watcher = new ResizeObserver(() => { watcher.disconnect(); done() });
      watcher.observe(document.querySelector(s));
    }), ribbon);
    const view = await snapshot();
    check(view,width);
    const state = {
      width, dock:view.dock, tabs:view.tabs.map(t => t.id).join(' '), tail:view.tail,
      groups:view.groups.filter(g => g.mode !== 'hidden').map(g => [g.name,g.detail ? 'condensed' : g.mode]),
      extra:view.extra.map(b => b.label),
    };
    seen.set(width,state);
    return state;
  };
  const signature = s => JSON.stringify([s.tabs,s.groups,s.tail,s.extra]);
  const refine = async (left,right) => {
    if (signature(left) === signature(right)) return;
    if (right.width === left.width + 1) {
      changes.push([left,right]);
      console.log('switch',left.width,left.tail,'→',right.width,right.tail);
      return;
    }
    const middle = await measure(Math.floor((left.width + right.width) / 2));
    await refine(left,middle);
    await refine(middle,right);
  };
  const anchors = new Set([464,1760,886,1280,1440]);
  for (let width = 464; width < 1760; width += 32) anchors.add(width);
  for (const dock of [420,680,700,990,1290,1460,1500,1620]) {
    for (const margin of [-1,0,1]) anchors.add(dock + 48 + margin);
  }
  const compact = await measure(727);
  const regular = await measure(728);
  assert.ok(compact.groups.some(([,mode]) => mode === 'condensed'));
  assert.ok(regular.groups.every(([,mode]) => mode !== 'condensed'));
  let previous;
  for (const width of [...anchors].sort((a,b) => a-b)) {
    const next = await measure(width);
    if (previous) await refine(previous,next);
    previous = next;
  }
  assert.ok(changes.length > 0);
  return {seen,changes};
}
