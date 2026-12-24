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

export const t413Fixtures = ['docx-01-operations-handbook.docx'];
const ribbon = '.document-ribbon:not([hidden])';
const slot = '.office-group-slot', popup = '.office-group-popup';
const paper = '.document-body .office-page';
const table = paper + ' [data-word-cell] p[data-paragraph]';
const picture = paper + ' [data-word-picture="1"]';
const equation = paper + ' [data-word-equation-ordinal="0"]';
const button = label => 'button[aria-label="' + label + '"]';
const action = label => ribbon + ' ' + button(label);
const menuItem = label => '[role=menuitem][aria-label="' + label + '"]';
const tab = id => ribbon + ' [data-office-tab="' + id + '"]';

function selection() {
  const selected = getSelection();
  const point = (node,offset) => {
    const owner = (node?.nodeType === Node.ELEMENT_NODE ? node : node?.parentElement)?.closest('[data-paragraph]');
    if (!owner) return null;
    const range = new Range();
    range.setStart(owner,0);
    range.setEnd(node,offset);
    return [owner.dataset.paragraph,range.toString().length,owner.closest('[data-word-cell]')?.dataset.wordCell];
  };
  const image = document.querySelector('[data-word-picture][data-selected]');
  const formula = document.querySelector('[data-word-equation-ordinal][data-selected]');
  const active = image || formula;
  if (active) return { drawing:image?.dataset.wordPicture, equation:formula?.dataset.wordEquationOrdinal,
    paragraph:active.closest('[data-paragraph]')?.dataset.paragraph, page:active.closest('[data-document-page]')?.dataset.documentPage };
  return { anchor:point(selected.anchorNode,selected.anchorOffset), focus:point(selected.focusNode,selected.focusOffset),
    direction:selected.direction, text:selected.toString() };
}

export async function checkDocxT413(context) {
  const { call, evaluate, mouseClick, mousePoint, passed, project, reopenSavedOffice, resize, saveDocument, shot, until, valueOf } = context;
  const { click, clickGlyph, fill, idle, modal, name, observe, p, press, record, roundtrip, select, status, submit, word } =
    await setupWordRibbon(context,t413Fixtures[0]);
  const original = await word(), start = await status(), file = join(project,name), bytes = readFileSync(file);
  const log = { paths:[], positions:[], cancellations:[], tabs:[] };
  const inspect = () => evaluate('(' + selection.toString() + ')()');
  const read = (fn,arg) => evaluate('(' + fn.toString() + ')(' + JSON.stringify(arg) + ')');
  const visible = sel => read(s => {
    const b = document.querySelector(s);
    if (!b || b.closest('[inert]') || !b.offsetWidth) return false;
    const r = b.getBoundingClientRect();
    return b.contains(document.elementFromPoint(r.x+r.width/2,r.y+r.height/2));
  },sel);
  const checkWidth = async () => assert.equal(await read(s => document.querySelector(s).closest('.dock').clientWidth,paper),416);
  const gone = s => until(() => read(selector => !document.querySelector(selector),s),'dismiss ' + s);
  const scroll = async s => {
    await observe(s);
    await read(selector => document.querySelector(selector).scrollIntoView({ block:'center',inline:'center' }),s);
    await idle();
  };
  const activate = async id => {
    const selector = tab(id);
    await observe(selector);
    const direct = await visible(selector);
    log.tabs.push({ id,direct });
    if (direct) await click(selector);
    else {
      const label = await read(s => document.querySelector(s).ariaLabel,selector);
      await click(action('更多选项卡'));
      await click(menuItem(label));
    }
    await observe(selector + '[aria-selected=true]');
    assert.ok(await visible(selector),'selected tab is reachable ' + id);
    await checkWidth();
  };
  const run = async label => {
    const route = await read(({ ribbon, label }) => {
      const panel = document.querySelector(ribbon);
      const row = [...panel.querySelectorAll('.office-group-slot')].find(item =>
        [...item.querySelectorAll('.office-tool-group button')].some(control => control.ariaLabel === label));
      if (!row) return;
      return { label, mode:row.dataset.officeGroup, group:row.querySelector('.office-tool-group').ariaLabel,
        tab:panel.querySelector('[data-office-tab][aria-selected=true]').dataset.officeTab };
    },{ ribbon,label });
    assert.ok(route,label + ' in toolbar');
    if (route.mode !== 'inline') console.log('collapsed',route);
    log.paths.push(route);
    let base = ribbon + ' ' + slot + '[data-office-group=inline] .office-tool-group';
    if (route.mode !== 'inline') {
      if (route.mode === 'compact') await click(ribbon + ' .office-group-trigger[aria-label="' + route.group + '"]');
      else {
        await click(action('更多功能组'));
        await click(menuItem(route.group));
      }
      base = popup;
      await observe(popup + '[aria-label="' + route.group + '"]');
      route.rect = await read(s => {
        const r = document.querySelector(s).getBoundingClientRect();
        return [r.left,r.top,r.right,r.bottom];
      },popup);
      assert.ok(route.rect[0] >= 0 && route.rect[1] >= 0 && route.rect[2] <= 464 && route.rect[3] <= 980);
      await shot('t413-' + log.paths.length + '-group');
    }
    const control = base + ' ' + button(label);
    assert.ok(await visible(control),label + ' visible after expansion');
    await click(control + ':enabled');
  };
  const closeGroup = async () => {
    if (await read(s => !!document.querySelector(s),popup)) {
      await press('Escape','Escape',27);
      await gone(popup);
    }
  };
  const sameTarget = async (label,target) => {
    const active = await inspect();
    log.positions.push({label,active});
    assert.deepEqual(active,target,label);
    await checkWidth();
  };
  const returned = async (id,target) => {
    await closeGroup();
    await observe(tab(id) + '[aria-selected=true]');
    await sameTarget(id + ' cancel',target);
    await activate('insert');
    await sameTarget(id + ' return',target);
    assert.equal((await status()).revision,start.revision);
    assert.deepEqual(await word(),original);
    assert.deepEqual(readFileSync(file),bytes);
    await shot('t413-' + id + '-return');
    log.cancellations.push(id);
    await scroll(p);
    await clickGlyph(p,2);
    await gone(tab(id));
    await observe(tab('insert') + '[aria-selected=true]');
  };
  const enterTable = async () => {
    await scroll(table);
    await clickGlyph(table,2);
    await observe(tab('table'));
    await select(table,table,0,2,true);
    const target = await inspect();
    assert.ok(target.focus?.[2] && target.anchor[2] === target.focus[2]);
    assert.equal(target.direction,'backward');
    assert.equal(target.text,'记录');
    await activate('table');
    await sameTarget('table menu',target);
    await run('表格属性');
    await observe(modal);
    await click(modal + ' [role=tab][aria-label="单元格"]');
    await fill('verticalAlign','bottom');
    return target;
  };
  try {
    await valueOf('.word-status-tools input[data-zoom]','104%');
    await resize(464,980);
    await idle();
    await checkWidth();
    await activate('insert');
    const cell = await enterTable();
    await shot('t413-table');
    await press('Escape','Escape',27);
    await gone('dialog.word-settings');
    await returned('table',cell);

    await scroll(picture);
    await click(picture);
    await observe(tab('picture') + '[aria-selected=true]');
    const image = await inspect();
    const geometry = () => read(s => {
      const frame = document.querySelector(s).getBoundingClientRect();
      return [frame.width,frame.height];
    },picture);
    const pictureSize = await geometry();
    assert.equal(image.drawing,'1');
    await run('裁剪图片');
    const crop = picture + ' .word-picture-crop-box';
    await observe(crop);
    const edge = crop + ' [data-word-crop-handle=top]';
    const height = () => read(s => document.querySelector(s).getBoundingClientRect().height,crop);
    const before = await height(), pt = await mousePoint(edge), to = { ...pt,y:pt.y+18 };
    await call('Input.dispatchMouseEvent',{ type:'mousePressed', ...pt, button:'left',buttons:1,clickCount:1 });
    await call('Input.dispatchMouseEvent',{ type:'mouseMoved', ...to, button:'left',buttons:1 });
    await call('Input.dispatchMouseEvent',{ type:'mouseReleased', ...to,button:'left',clickCount:1 });
    log.crop = { before, afterDrag:await height(), pictureSize };
    assert.ok(log.crop.afterDrag < before-12);
    await shot('t413-crop');
    await run('取消裁剪');
    await gone(crop);
    await gone('.word-picture-crop-stage');
    log.crop.cancelled = await geometry();
    assert.deepEqual(log.crop.cancelled,pictureSize);
    await returned('picture',image);

    await scroll(equation);
    await click(equation);
    await observe(tab('equation') + '[aria-selected=true]');
    const formula = await inspect();
    assert.equal(formula.equation,'0');
    await activate('insert');
    await sameTarget('equation before opening tabs',formula);
    await activate('equation');
    assert.equal(log.tabs.at(-1).direct,false,'equation tools reached from more tabs');
    await sameTarget('equation through overflow',formula);
    await run('公式结构库');
    await observe('.word-math-menu ' + button('分式'));
    await shot('t413-equation');
    await press('Escape','Escape',27);
    await gone('.word-math-menu');
    await returned('equation',formula);

    const tableCell = w => w.blocks.find(b => b.rows)?.rows[0].cells[0];
    const cells = w => w.blocks.find(b => b.rows).rows.flatMap(row => row.cells.map(c => ({
      text:c.blocks.map(p=>p.text), align:c.verticalAlign || 'top',
    })));
    const expected = cells(original);
    expected[0].align = 'bottom';
    const applied = w => tableCell(w).verticalAlign === 'bottom';
    assert.ok(!applied(original));
    await enterTable();
    await submit();
    await until(async () => applied(await word()),'apply bottom alignment once');
    assert.equal((await status()).cursor,start.cursor+1);
    await roundtrip(w => !applied(w),applied);
    await saveDocument();
    // The file tree needs room beside the unmaximized document to reopen it.
    await resize(1760,980);
    await idle();
    await reopenSavedOffice(name,table);
    const saved = await word();
    assert.ok(applied(saved));
    assert.deepEqual(cells(saved),expected);
    assert.deepEqual(saved.blocks.map(b=>b.text),original.blocks.map(b=>b.text));
    await resize(464,980);
    await idle();
    await checkWidth();
    await scroll(table);
    log.saved = await read(s => {
      const p = document.querySelector(s), td = p.closest('[data-word-cell]');
      return { id:td.dataset.wordCell, text:p.textContent, align:getComputedStyle(td).verticalAlign };
    },table);
    assert.equal(log.saved.align,'bottom');
    assert.equal(log.saved.text,expected[0].text[0]);
    await shot('t413-table-reopened');
    passed('DOCX-T-413 416 Dock, table, picture and equation, cancel, return tab and target, cell alignment undo/redo and reopen');
  } finally {
    record('t413-dock',name,log);
  }
}
