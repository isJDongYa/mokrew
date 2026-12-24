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

export const t017Fixtures = ['docx-01-operations-handbook.docx'];

export async function checkDocxT017(context) {
  const { evaluate, mousePoint, resize, shot, passed, until } = context;
  const { click, exit, idle, name, observe, p, read, record, select, status, word } = await setupWordRibbon(context, t017Fixtures[0]);
  const before = await status(), original = await word();
  const selection = await select(p, p, 0, 14, true);
  assert.equal(selection.length, 14);
  const ribbon = '.document-ribbon[data-word-ribbon]:not([hidden])';
  const more = ribbon + ' .office-group-overflow[aria-label="更多功能组"]';
  const popup = '.office-group-popup[data-word-popup]';
  const menu = '.overlay-layer [role=menu]';
  const form = '.overlay-layer .form-popover';
  const picker = '.path-picker[open]';
  const tab = id => ribbon + ' [data-office-tab="' + id + '"]';
  const button = label => ' button[aria-label="' + label + '"]';
  const item = label => menu + button(label);
  const trigger = group => ribbon + ' .office-group-trigger[aria-label="' + group + '"]';
  const checks = [];
  const panel = async (selector, stage) => {
    await observe(selector);
    await idle();
    const info = await evaluate(`(() => {
      const e = document.querySelector(${JSON.stringify(selector)});
      const r = e.getBoundingClientRect();
      const commands = [...e.querySelectorAll('button[aria-label],input[aria-label],select[aria-label]')].filter(b => b.offsetWidth);
      return { label:e.ariaLabel, rect:[r.x,r.y,r.width,r.height], viewport:[innerWidth,innerHeight],
        inBounds:r.width>0 && r.height>0 && r.x>=-1 && r.y>=-1 && r.right<=innerWidth+1 && r.bottom<=innerHeight+1,
        commands:commands.map(b=>b.ariaLabel), horizontalOverflow:e.scrollWidth-e.clientWidth,
        outside:commands.filter(b=>{
          const box=b.getBoundingClientRect();
          return box.left < r.left-1 || box.right>r.right+1;
        }).map(b=>b.ariaLabel) };
    })()`);
    checks.push({stage, ...info});
    assert.ok(info.inBounds, JSON.stringify({stage, info}));
    if (selector === popup) {
      assert.deepEqual(info.outside, [], JSON.stringify({stage, info}));
      assert.ok(info.horizontalOverflow <= 1, JSON.stringify({stage, info}));
    }
    return info;
  };
  const clean = async () => {
    await idle();
    const state = await evaluate(`(() => ({
      layers:document.querySelectorAll('.overlay-layer > .backdrop,.office-group-popup,.form-popover,.path-picker[open]').length,
      expanded:document.querySelectorAll('[data-word-ribbon] :is(.office-group-trigger,.office-group-overflow)[aria-expanded=true]').length,
      selection:getSelection().toString()
    }))()`);
    assert.deepEqual(state, { layers:0, expanded:0, selection });
  };
  const dock = async narrow => {
    await resize(narrow ? 464 : 1760, 980);
    await idle();
    await until(() => evaluate(`document.querySelector('${ribbon}').closest('.dock').offsetWidth===${narrow ? 416 : 1712}`), 'dock size');
  };
  const groupState = group => read(trigger(group), `closest('.office-group-slot').dataset.officeGroup`);
  const openGroup = async group => {
    const mode = await groupState(group);
    if (mode === 'compact') await click(trigger(group));
    else {
      assert.equal(mode, 'hidden', group);
      await click(more);
      const list = await panel(menu, '更多功能组 / ' + group);
      assert.equal(list.commands.filter(c => c === group).length, 1, group);
      if (group === '文本整理') await shot('t017-more-groups');
      await click(item(group));
    }
    const info = await panel(popup, mode + ' / ' + group);
    assert.equal(info.label, group);
    return mode;
  };
  const restore = async (group, command, baseline, anchor) => {
    await dock(false);
    await clean();
    const mode = await groupState(group);
    assert.equal(mode, baseline, group + ' restores previous width mode');
    const inline = ribbon + ' [role=group][aria-label="' + group + '"]' + button(command);
    assert.equal(await evaluate('document.querySelectorAll(' + JSON.stringify(inline) + ').length'), 1);
    if (mode === 'inline') await mousePoint(inline);
    if (mode === 'compact') await mousePoint(trigger(group));
    const oldHit = await evaluate(`document.elementFromPoint(${anchor.x},${anchor.y})?.closest('.office-group-popup,.overlay-layer,.office-group-overflow,.office-group-trigger[aria-expanded=true]')?.className`);
    assert.ok(!oldHit, group + ' stale anchor: ' + oldHit);
    // Late groups may still belong to More at the original desktop width.
    // Increase the viewport until the original command is back in the row.
    if (mode !== 'inline') {
      await resize(5120, 980);
      await idle();
      await clean();
    }
    assert.equal(await groupState(group), 'inline', group + ' expands back into the ribbon');
    const restored = await mousePoint(inline);
    const width = await evaluate('innerWidth');
    const oldTrigger = await read(trigger(group), 'inert');
    assert.equal(oldTrigger, true, 'the compact trigger is inert after expansion');
    checks.push({ stage:'恢复 / ' + group, mode, anchor, width, restored, oldTrigger });
    if (mode !== 'inline') await dock(false);
  };
  const cases = [
    ['home', '文本整理', '文本转换成表格', form, '分隔方式', 'convert'],
    ['home', '东亚版式', '双行合一', form, '括号样式', 'typography'],
    ['insert', '附件', '插入附件', picker, null, 'attachment'],
    ['insert', '链接', '链接', 'dialog.word-link-dialog[open]', '要显示的文字', 'links'],
    ['insert', '符号与域', '域', 'dialog.word-settings[open]', '域指令', 'field'],
    ['layout', '页面背景', '页边框', form, '页边框线型', 'background'],
    ['layout', '水印', '图片水印', menu, '设置图片水印', 'watermark'],
  ];
  await click(tab('developer'));
  const compactBaseline = await groupState('内容控件');
  await dock(true);
  assert.equal(await openGroup('内容控件'), 'compact');
  await shot('t017-compact');
  await exit(popup);
  await clean();
  const compactAnchor = await mousePoint(trigger('内容控件'));
  await openGroup('内容控件');
  await restore('内容控件', '文本控件', compactBaseline, compactAnchor);
  for (const [id, group, command, child, field, suffix] of cases) {
    await click(tab(id));
    const baseline = await groupState(group);
    await dock(true);
    const mode = await openGroup(group);
    const action = popup + button(command) + ':enabled';
    await mousePoint(action);
    if (suffix === 'field' || suffix === 'links') {
      const terminal = await evaluate(`(() => {
        const row=document.querySelector('${popup}');
        const last=[...row.querySelectorAll('button')].filter(b=>b.offsetWidth && !b.disabled).at(-1);
        last.scrollIntoView({block:'nearest',inline:'nearest'});
        const b=last.getBoundingClientRect();
        return {name:last.ariaLabel,hit:last.contains(document.elementFromPoint(b.right-2,b.bottom-3))};
      })()`);
      assert.ok(terminal.hit,JSON.stringify(terminal));
      checks.push({stage:'末项',terminal});
    }
    await shot('t017-' + suffix + '-group');
    await click(action);
    const sub = await panel(child, group + ' / ' + command);
    if (field) assert.ok(sub.commands.includes(field), JSON.stringify(sub));
    assert.ok(sub.horizontalOverflow <= 1 && !sub.outside.length, JSON.stringify(sub));
    await shot('t017-' + suffix + '-child');
    await exit(child);
    await clean();
    const anchor = await mousePoint(mode === 'compact' ? trigger(group) : more);
    await openGroup(group);
    if (group === '水印') {
      await click(action);
      await observe(item('设置图片水印'));
    }
    await restore(group, command, baseline, anchor);
    await shot('t017-' + suffix + '-restored');
  }
  const after = await status();
  for (const key of ['revision','cursor','dirty','path']) assert.equal(after[key], before[key]);
  assert.deepEqual((await word()).blocks, original.blocks);
  record('t017-overflow', name, { checks, cursor:after.cursor, revision:after.revision, selection });
  passed('DOCX-T-017');
}
