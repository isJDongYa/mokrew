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
import { installMemoryClipboard } from './docx-memory-clipboard.mjs';
import { setupWordRibbon } from './check-docx-top-desktop.mjs';

export const t406Fixtures = ['docx-01-operations-handbook.docx'];
const button = label => 'button[aria-label="' + label + '"]';
const cmd = label => '.document-ribbon:not([hidden]) ' + button(label);
const dialog = 'dialog.word-settings[open]';
const menus = {
  '粘贴选项':'[role=menuitem][aria-label="选择性粘贴"]',
  '下划线样式':'[role=menuitemradio][aria-label="双线"]',
};
const shape = w => w.blocks[4].runs.flatMap(r => Array.from(r.text,c =>
  [c,r.underlineStyle || 'none',!!r.bold,!!r.italic,r.fontSize,r.color,r.fontFamily]));
const same = (a,b) => JSON.stringify(a) === JSON.stringify(b);
const byText = w => w.blocks.map(b => b.text);

function point({ selector, zone, main }) {
  const b = document.querySelector(selector), rect = b.getBoundingClientRect();
  const icon = [...b.querySelectorAll('.icon')].find(i => i.getBoundingClientRect().width);
  const area = zone === 'icon' ? icon.getBoundingClientRect() : rect;
  let x = Math.floor(area.x + area.width/2), y = Math.floor(area.y + area.height/2), gap, boundary;
  if (zone === 'left') x = Math.ceil(rect.left);
  if (zone === 'right') x = Math.ceil(rect.right) - 1;
  if (zone === 'join') {
    const [first,second] = [...b.parentElement.children].map(el => el.getBoundingClientRect());
    gap = second.left - first.right;
    y = Math.floor((Math.max(first.top,second.top) + Math.min(first.bottom,second.bottom))/2);
    // A centred ribbon can start at a half pixel. Probe every integral CSS
    // pixel straddling that boundary and click the last main / first arrow.
    boundary = [Math.floor(second.left)-1,Math.floor(second.left),Math.floor(second.left)+1].map(at =>
      [at,document.elementFromPoint(at,y)?.closest('button')?.ariaLabel]);
    const arrow = b.parentElement.lastElementChild.ariaLabel;
    const edge = boundary[1][1] === arrow ? Math.floor(second.left) : Math.ceil(second.left);
    x = edge - (main ? 1 : 0);
  }
  const target = document.elementFromPoint(x,y);
  return { x,y,gap,boundary, rect:[rect.left,rect.top,rect.width,rect.height], hit:b.contains(target),
    target:target?.closest('button')?.ariaLabel, hint:b.dataset.hint };
}

export async function checkDocxT406(context) {
  const clipboard = await installMemoryClipboard(context);
  const { call, evaluate, mouseClick, passed, project, reopenSavedOffice, saveDocument, shot, until, valueOf } = context;
  const { name, p, select, record, observe, status, word, history, roundtrip, press, idle, fill, clickGlyph } = await setupWordRibbon(context,t406Fixtures[0]);
  const file = join(project,name), bytes = readFileSync(file), source = await word(), baseline = await status();
  const journal = { points:[], hints:[], focus:[], dialogs:[], writes:[] };
  const read = (fn,arg) => evaluate('(' + fn.toString() + ')(' + JSON.stringify(arg) + ')');
  const state = selector => read(s => document.querySelectorAll(s).length,selector);
  const sample = source.blocks[4].text;
  const replacement = '手册交班';
  const pasted = replacement + sample.slice(4);
  const pick = async (from = 0,to = 4,text = sample) => {
    const selected = await select(p,p,from,to,true);
    assert.equal(selected,text.slice(from,to));
    return selected;
  };
  const close = async panel => {
    await press('Escape','Escape',27);
    await until(async () => !(await state(panel)),'close ' + panel);
  };
  const spot = async (label,zone) => {
    const selector = cmd(label);
    await observe(selector + ':enabled');
    const pos = await read(point,{ selector, zone, main:label === '粘贴' || label === '下划线' });
    journal.points.push({ label, zone, ...pos });
    assert.ok(pos.hit,JSON.stringify({ label,zone,pos }));
    assert.equal(pos.target,label);
    if (zone === 'join') {
      assert.equal(pos.gap,0);
      const pair = label.startsWith('粘贴') ? ['粘贴','粘贴选项'] : ['下划线','下划线样式'];
      assert.deepEqual([pos.boundary[0][1],pos.boundary.at(-1)[1]],pair);
      assert.ok(pair.includes(pos.boundary[1][1]));
    }
    return pos;
  };
  const click = async (label,zone) => {
    const { x,y } = await spot(label,zone);
    await evaluate('window.__t406clicks.length=0');
    for (const type of ['mousePressed','mouseReleased']) {
      await call('Input.dispatchMouseEvent',{ type,x,y,button:'left',buttons:type === 'mousePressed' ? 1 : 0,clickCount:1 });
    }
    assert.deepEqual(await evaluate('window.__t406clicks'),[label], 'one ribbon action at ' + label + ' ' + zone);
  };
  const tip = async (label,keyboard) => {
    const hint = await until(() => read(s => {
      const b = document.querySelector(s);
      const text = document.querySelector('.workbench-hint[role=tooltip]')?.textContent;
      if (!text || text !== b.dataset.hint) return;
      const css = getComputedStyle(b);
      return { text, hover:b.matches(':hover'), focused:b === document.activeElement, ring:b.matches(':focus-visible'),
        outline:[css.outlineStyle,css.outlineWidth,css.outlineOffset] };
    },cmd(label)), 'matching tooltip on ' + label).catch(async error => {
      console.log(label,keyboard,await read(s => {
        const b = document.querySelector(s);
        return { controls:[...document.querySelectorAll('[role=tooltip]')].map(t=>t.textContent), hit:b.matches(':hover'), active:document.activeElement.ariaLabel, hint:b.dataset.hint };
      },cmd(label)));
      throw error;
    });
    assert.ok(hint.text.includes(label),hint.text);
    if (label === '粘贴' || label === '下划线') {
      const modifier = process.platform === 'darwin' ? '⌘' : 'Ctrl+';
      assert.ok(hint.text.includes(modifier + (label === '粘贴' ? 'V' : 'U')),hint.text);
    }
    if (!keyboard) assert.ok(hint.hover);
    else {
      assert.ok(hint.focused && hint.ring);
      assert.ok(hint.outline[0] !== 'none' && parseFloat(hint.outline[1]) > 0);
    }
    assert.equal(await state('.word-selection-toolbar'),0);
    journal[keyboard ? 'focus' : 'hints'].push({label,...hint});
  };
  const openMenu = async (label,zone) => {
    const panel = menus[label], before = await status();
    if (zone === 'keyboard') await press('ArrowDown','ArrowDown',40);
    else await click(label,zone);
    await observe(panel);
    assert.equal(await state(panel),1);
    await observe(cmd(label) + '[aria-expanded=true]');
    assert.equal((await status()).revision,before.revision);
  };
  const undo = async (before,verify) => {
    await history('撤销');
    await until(async () => (await status()).cursor === before.cursor && verify(await word()),'restore document');
    await observe(cmd('重做') + ':enabled');
    await idle();
  };
  try {
    await evaluate('window.__t406clicks=[]; window.__t406listen=e=>{ const b=e.target.closest(".document-ribbon button"); if(b) window.__t406clicks.push(b.ariaLabel) }; document.addEventListener("click",window.__t406listen,true); true');
    await clipboard.write({ 'text/plain':replacement });
    await valueOf('.word-status-tools input[data-zoom]','104%');
    await pick();
    await idle();
    await observe('.word-selection-toolbar');
    for (const label of ['粘贴','粘贴选项','下划线','下划线样式','字体设置']) {
      const { x,y } = await spot(label,'icon');
      await call('Input.dispatchMouseEvent',{type:'mouseMoved',x,y});
      await tip(label,false);
      if (['粘贴选项','字体设置'].includes(label)) await shot('t406-hover-' + label);
    }
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',x:5,y:5});
    for (const [main,arrow] of [['粘贴','粘贴选项'],['下划线','下划线样式']]) {
      await pick();
      await observe('.word-selection-toolbar');
      await read(s => document.querySelector(s).focus({ preventScroll:true }),cmd(main));
      await press('ArrowRight','ArrowRight',39);
      await tip(arrow,true);
      await press('ArrowLeft','ArrowLeft',37);
      await tip(main,true);
      await press('Tab','Tab',9);
      await observe(cmd(arrow) + ':focus-visible');
      await shot('t406-focus-' + arrow);
      await openMenu(arrow,'keyboard');
      await close(menus[arrow]);
      await observe(cmd(arrow) + ':focus');
    }
    const launcher = '字体设置';
    await pick();
    await observe('.word-selection-toolbar');
    await read(s => {
      const control = document.querySelector(s);
      const order = [...control.closest('.office-tool-group').querySelectorAll('button,input,select')]
        .filter(el => el.tabIndex >= 0 && el.offsetWidth && !el.disabled && !el.closest('[inert]'));
      order[order.indexOf(control)-1].focus({ preventScroll:true });
    },cmd(launcher));
    await press('Tab','Tab',9);
    await tip(launcher,true);
    await shot('t406-focus-font-settings');
    for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{
      type,key:'Enter',code:'Enter',windowsVirtualKeyCode:13,...(type === 'keyDown' ? { text:'\r' } : {}) });
    await observe(dialog);
    await close('dialog.word-settings');
    await until(() => read(t => getSelection().toString() === t,sample.slice(0,4)), 'restore the pre-dialog selection');
    for (const [zone,start,end] of [['center',2,2],['right',0,4],['left',0,10]]) {
      if (start === end) {
        await clickGlyph(p,start);
        await until(() => evaluate('getSelection().isCollapsed && !document.querySelector(".word-selection-toolbar")'),'collapse at the clicked glyph');
        await idle();
      }
      const selected = start === end ? '' : await pick(start,end);
      await click(launcher,zone);
      await observe(dialog);
      assert.equal(await state(dialog),1);
      const info = await read(s => {
        const d = document.querySelector(s);
        return { title:d.ariaLabel, heading:d.querySelector('h2').textContent, focused:d.contains(document.activeElement),
          focus:document.activeElement.ariaLabel || document.activeElement.name,
          tabs:[...d.querySelectorAll('[role=tab]')].map(t => [t.ariaLabel,t.ariaSelected]),
          face:d.querySelector('[name=face]').value, sample:d.querySelector('.word-font-sample').textContent,
          size:d.querySelector('[name=fontSize]').value, submit:!d.querySelector('[type=submit]').disabled };
      },dialog);
      journal.dialogs.push({ zone,selected,...info });
      assert.equal(info.title,launcher);
      assert.equal(info.heading,launcher);
      assert.ok(info.focused && info.submit && info.sample);
      assert.deepEqual(info.tabs,[['字体','true'],['字符间距','false']]);
      assert.equal(info.focus,'中文字体');
      assert.equal(await evaluate('document.activeElement.name'),'eastAsiaFont');
      assert.equal(info.sample,selected || '字体预览  AaBb  123');
      assert.equal(info.size,'11');
      assert.equal(info.face,end === 10 ? '' : 'bold');
      await shot('t406-launcher-' + zone);
      if (zone === 'left') {
        await fill('fontSize','16');
        info.previewSize = await read(s => document.querySelector(s).style.fontSize,dialog + ' .word-font-sample span');
        assert.equal(info.previewSize,'16pt');
        await mouseClick(dialog + ' [role=tab][aria-label="字符间距"]');
        await observe(dialog + ' [role=tab][aria-label="字符间距"][aria-selected=true]');
        await shot('t406-spacing');
        await mouseClick(dialog + ' [role=tab][aria-label="字体"]');
        assert.equal(await read(s => document.querySelector(s).value,dialog + ' [name=fontSize]'),'16');
        await mouseClick(dialog + ' ' + button('取消'));
      } else if (zone === 'center') await mouseClick(dialog + ' button[type=submit]');
      else await close('dialog.word-settings');
      await until(() => read(text => !document.querySelector('dialog.word-settings') && getSelection().toString() === text,selected),
        'return from font settings');
      if (selected) assert.equal(await evaluate('getSelection().direction'),'backward');
      assert.equal((await status()).revision,baseline.revision);
    }
    for (const arrow of Object.keys(menus)) {
      for (const zone of ['center','right','join']) {
        await pick();
        await openMenu(arrow,zone);
        if (zone === 'join') await shot('t406-join-' + arrow);
        await close(menus[arrow]);
        assert.equal((await status()).cursor,baseline.cursor);
      }
    }
    assert.deepEqual(await word(),source);
    assert.deepEqual(readFileSync(file),bytes);

    for (const zone of ['center','left','join']) {
      await pick();
      const before = await status();
      await click('粘贴',zone);
      const applied = w => w.blocks[4].text === pasted;
      const original = w => w.blocks[4].text === sample;
      await until(async () => (await status()).cursor === before.cursor + 1 && applied(await word()),'one paste at ' + zone);
      assert.equal(await state(menus['粘贴选项']),0);
      journal.writes.push({label:'粘贴',zone,from:before.cursor,to:(await status()).cursor});
      if (zone === 'join') await roundtrip(original,applied);
      else await undo(before,original);
    }
    const old = shape(await word());
    const expected = style => old.map((row,i) => i >= 6 && i < 14 ? [row[0],style,...row.slice(2)] : row);
    const matches = style => w => same(shape(w),expected(style));
    for (const zone of ['center','left','join']) {
      await pick(6,14,pasted);
      const before = await status();
      await click('下划线',zone);
      await until(async () => (await status()).cursor === before.cursor + 1 && matches('single')(await word()),'one underline at ' + zone);
      assert.equal(await state(menus['下划线样式']),0);
      journal.writes.push({label:'下划线',zone,from:before.cursor,to:(await status()).cursor});
      await undo(before,w => same(shape(w),old));
    }
    const selected = await pick(6,14,pasted);
    await openMenu('下划线样式','join');
    await mouseClick(menus['下划线样式']);
    await until(async () => matches('double')(await word()),'double underline on the original selection');
    assert.equal((await status()).cursor,baseline.cursor+2);
    await roundtrip(w => same(shape(w),old),matches('double'));
    // Reapply with the main segment only. A hit on the divider must
    // dispatch just one command and must not reopen the style menu.
    await pick(6,14,pasted);
    await click('下划线','join');
    await until(async()=>matches('none')(await word()),'clear the double underline at its last main pixel');
    assert.equal(await state(menus['下划线样式']),0);
    await pick(6,14,pasted);
    await click('下划线','center');
    await until(async()=>matches('double')(await word()),'remember the chosen double underline');
    assert.equal(await state(menus['下划线样式']),0);
    journal.reapply={style:shape(await word()).slice(6,14),cursor:(await status()).cursor};
    assert.equal(journal.reapply.cursor,baseline.cursor+4);
    await roundtrip(matches('none'),matches('double'));
    await shot('t406-remember-double');
    await saveDocument();
    await reopenSavedOffice(name,p);
    const saved = await word();
    assert.deepEqual(shape(saved),expected('double'));
    assert.deepEqual(byText(saved),byText(source).map((t,i) => i === 4 ? pasted : t));
    const lines = await read(s => [...document.querySelector(s).querySelectorAll('.word-run')].filter(el => {
      const css = getComputedStyle(el);
      return css.textDecorationLine.includes('underline') && css.textDecorationStyle === 'double';
    }).map(el => el.textContent).join(''),p);
    assert.equal(lines,selected);
    journal.saved = { paragraph:saved.blocks[4].text, doubleUnderline:lines, runs:saved.blocks[4].runs.map(r =>
      ({ text:r.text, bold:r.bold, underlineStyle:r.underlineStyle, fontSize:r.fontSize, fontFamily:r.fontFamily })) };
    await shot('t406-reopened');
    assert.deepEqual(await clipboard.read(),{ 'text/plain':replacement });
    passed('DOCX-T-406 split boundary, launcher corners, pointer and keyboard focus, single action and saved double line');
  } finally {
    await evaluate('document.removeEventListener("click",window.__t406listen,true);delete window.__t406listen;delete window.__t406clicks;true');
    await clipboard.dispose();
    record('t406-hits',name,journal);
  }
}
