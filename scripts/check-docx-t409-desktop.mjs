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
import { unzipSync, strFromU8 } from 'fflate';
import { setupWordRibbon } from './check-docx-top-desktop.mjs';

export const t409Fixtures = ['docx-01-operations-handbook.docx'];
const ribbon = '.document-ribbon:not([hidden]) ';
const tab = id => ribbon + '[data-office-tab="' + id + '"]';
const action = name => ribbon + 'button[aria-label="' + name + '"]';
const props = '.office-properties:not([hidden])';
const sizeInput = '.word-font-combo-menu input[aria-label="输入字号"]';
const color = '.word-font-palette [aria-label="#C00000"]';
const glyphs = b => b.runs.flatMap(r => Array.from(r.text,ch => ({
  ch, size:r.fontSize, color:String(r.color || '').replace(/^#/,'').toUpperCase(), family:r.fontFamily,
  bold:!!r.bold, italic:!!r.italic, line:r.underlineStyle || 'none',
})));
const textOf = w => w.blocks.map(b => b.text);

function projection([p,q]) {
  return [p,q].map(s => {
    const line = document.querySelector(s);
    if (!line) return null;
    return [...line.querySelectorAll('.word-run')].flatMap(run => {
      const css = getComputedStyle(run);
      const rgb = css.color.match(/\d+/g).slice(0,3).map(v => Number(v).toString(16).padStart(2,'0')).join('').toUpperCase();
      const size = Math.round(parseFloat(css.fontSize) * 1.5) / 2;
      return Array.from(run.textContent,c => [c,size,rgb]);
    });
  });
}
function position() {
  const selection = getSelection();
  const point = (node,offset) => {
    const el = node?.nodeType === Node.ELEMENT_NODE ? node : node?.parentElement;
    const p = el?.closest('[data-paragraph]');
    if (!p) return null;
    const range = new Range();
    range.setStart(p,0);
    range.setEnd(node,offset);
    return [p.dataset.paragraph,Number(p.dataset.wordFragmentStart || 0) + range.toString().length];
  };
  // Native mouse drags in Chromium can report a directionless selection.
  // The ordered range and the live anchor/focus still identify its fixed end.
  const end = selection.rangeCount && selection.getRangeAt(0);
  const reverse = end && end.endContainer === selection.anchorNode && end.endOffset === selection.anchorOffset;
  return {
    anchor:point(selection.anchorNode,selection.anchorOffset), focus:point(selection.focusNode,selection.focusOffset),
    nativeDirection:selection.direction, direction:selection.isCollapsed ? 'none' : reverse ? 'backward' : 'forward',
    text:selection.toString(), collapsed:selection.isCollapsed,
    owner:document.activeElement.ariaLabel, paper:!!document.activeElement.closest('.document-body'),
    inactive:Array.from(CSS.highlights.get('word-paper-inactive') ?? [],r => r.toString()).join(''),
  };
}

export async function checkDocxT409(context) {
  const { call, evaluate, shot, saveDocument, reopenSavedOffice, valueOf, until, passed, project } = context;
  const { name, p, line, click, record, word, status, typing, press, history, observe, idle } =
    await setupWordRibbon(context,t409Fixtures[0]);
  await valueOf('.word-status-tools input[data-zoom]','104%');
  const initial = await word(), base = await status();
  const [first,last,next] = initial.blocks.slice(4,7), q = line(last.id.split(':').at(-1));
  const from = 2, to = 14, marker = '交接复核';
  const left = [first.id,from], right = [last.id,to], inserted = [first.id,from+marker.length];
  const at = (selector,offset) => evaluate('(' + ((s,index) => {
    const root = document.querySelector(s);
    const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
    while (walker.nextNode()) {
      const node = walker.currentNode;
      if (node.parentElement.closest('[aria-hidden=true],[contenteditable=false]')) continue;
      if (index > node.length) { index -= node.length; continue }
      const range = new Range();
      range.setStart(node,index);
      range.collapse(true);
      const rect = range.getBoundingClientRect();
      return { x:rect.left,y:rect.top+rect.height/2 };
    }
  }).toString() + ')(' + JSON.stringify(selector) + ',' + offset + ')');
  const anchor = await at(q,to), focus = await at(p,from);
  assert.ok(anchor.y > focus.y && anchor.y < 980);
  await call('Input.dispatchMouseEvent',{ type:'mousePressed',...anchor,button:'left',buttons:1,clickCount:1 });
  for (let i=1;i<=8;i++) {
    await call('Input.dispatchMouseEvent',{ type:'mouseMoved',button:'left',buttons:1,
      x:anchor.x+(focus.x-anchor.x)*i/8, y:anchor.y+(focus.y-anchor.y)*i/8 });
  }
  await call('Input.dispatchMouseEvent',{ type:'mouseReleased',...focus,button:'left',clickCount:1 });
  await idle();
  const selected = await evaluate('getSelection().toString()');
  const trim = s => s.replace(/[\r\n]/g,'');
  assert.equal(trim(selected),first.text.slice(from) + last.text.slice(0,to));
  const source = [first,last].map(glyphs), after = glyphs(next);
  const steps = [], stages = [];
  const inspect = () => evaluate('(' + position.toString() + ')()');
  const range = async (label,collapsed,requirePaper = false) => {
    const current = await inspect();
    steps.push({ label, ...current });
    assert.deepEqual(current.anchor,collapsed || right,label + ' anchor');
    assert.deepEqual(current.focus,collapsed || left,label + ' focus');
    assert.equal(current.direction,collapsed ? 'none' : 'backward',label + ' direction');
    assert.ok(current.nativeDirection === current.direction || current.nativeDirection === 'none',label + ' native direction');
    assert.equal(current.text,collapsed ? '' : selected,label + ' text');
    if (requirePaper) assert.ok(current.paper,label + ' must accept typing');
    return current;
  };
  const format = step => source.map((rows,i) => rows.map((item,j) => {
    if (i ? j >= to : j < from) return item;
    return { ...item, size:step >= 1 ? 16 : item.size, color:step >= 2 ? 'C00000' : item.color };
  }));
  const lengths = textOf(initial), replaced = first.text.slice(0,from) + marker + last.text.slice(to);
  const mergedText = [...lengths.slice(0,4),replaced,...lengths.slice(6)];
  const expectedGlyphs = [...source[0].slice(0,from),...Array.from(marker,ch => ({ ...format(2)[0][from],ch })),...source[1].slice(to)];
  const verify = async (step,label) => {
    await until(async () => (await status()).cursor === base.cursor + step, label + ' history');
    await idle();
    const result = await word();
    const merged = step === 3;
    const actual = result.blocks.slice(4,merged ? 5 : 6).map(glyphs);
    stages.push({ label, step, actual });
    assert.deepEqual(textOf(result),merged ? mergedText : lengths,label + ' paragraph boundaries');
    assert.deepEqual(glyphs(result.blocks[merged ? 5 : 6]),after,label + ' unchanged trailing paragraph');
    assert.deepEqual(actual,merged ? [expectedGlyphs] : format(step),label + ' exact run range');
    // Runtime state is published before the editable DOM has been repainted.
    const wanted = actual.map(row => row.map(g => [g.ch,g.size,g.color]));
    if (merged) wanted.push(null);
    const projected = () => evaluate('(' + projection.toString() + ')(' + JSON.stringify([p,q]) + ')');
    await until(async () => JSON.stringify(await projected()) === JSON.stringify(wanted),label + ' projected glyphs').catch(async error => {
      const current = await projected();
      console.log(label,current.map(row=>row?.slice(0,6)),wanted.map(row=>row?.slice(0,6)),await inspect());
      throw error;
    });
    await range(label,merged ? inserted : undefined,true);
  };
  try {
    await range('reverse',undefined,true);
    await shot('t409-backward');
    await click(ribbon + 'input[aria-label="字号"]');
    await observe(sizeInput + ':focus');
    await typing('16');
    const draft = await inspect();
    steps.push({ label:'size draft',...draft });
    assert.equal(trim(draft.inactive),trim(selected));
    assert.equal((await status()).revision,base.revision);
    await press('Enter','Enter',13);
    await verify(1,'size');
    await shot('t409-size');

    await click(tab('view'));
    await range('view');
    await click(action('属性窗格'));
    await observe(props + ' .word-properties-fold[aria-expanded=true]');
    await range('properties');
    assert.equal((await status()).cursor,base.cursor + 1);
    await shot('t409-properties');
    await click(tab('home'));
    await range('home');
    await click(action('字体颜色选项'));
    await observe(color);
    const palette = await inspect();
    steps.push({ label:'color draft',...palette });
    assert.equal(trim(palette.text || palette.inactive),trim(selected));
    await shot('t409-palette');
    await click(color);
    await verify(2,'color');
    await observe(props);
    await shot('t409-color');

    // There is deliberately no paper click or re-selection between commands.
    await typing(marker);
    await verify(3,'typing');
    await shot('t409-typed');
    for (const step of [2,1,0]) {
      await history('撤销');
      await verify(step,'undo ' + step);
      if (step === 2) {
        await shot('t409-undo-typing');
        await press('ArrowLeft','ArrowLeft',37);
        await idle();
        await range('collapse left',left,true);
        await history('重做');
        await verify(3,'redo after collapse');
        await history('撤销');
        await verify(2,'restore reverse');
        await press('ArrowRight','ArrowRight',39);
        await idle();
        await range('collapse right',right,true);
      }
    }
    for (const step of [1,2,3]) {
      await history('重做');
      await verify(step,'redo ' + step);
    }
    await saveDocument();
    await reopenSavedOffice(name,p);
    const saved = await word();
    assert.deepEqual(textOf(saved),mergedText);
    assert.deepEqual(glyphs(saved.blocks[4]),expectedGlyphs);
    assert.deepEqual(glyphs(saved.blocks[5]),after);
    const xml = strFromU8(unzipSync(readFileSync(join(project,name)))['word/document.xml']);
    assert.equal(xml.split(marker).length,2);
    const rendered = await evaluate('(' + (s => {
      const run = [...document.querySelector(s).querySelectorAll('.word-run')].find(el => el.textContent.includes('交接复核'));
      if (run) {
        const css = getComputedStyle(run);
        return { text:run.textContent, size:css.fontSize, color:css.color, visible:run.getBoundingClientRect().height > 0 };
      }
    }).toString() + ')(' + JSON.stringify(p) + ')');
    assert.ok(rendered?.visible);
    assert.equal(rendered.color,'rgb(192, 0, 0)');
    assert.ok(Math.abs(parseFloat(rendered.size) - 16*4/3) < 0.02);
    stages.push({ label:'reopen', rendered });
    await shot('t409-reopened');
    passed('DOCX-T-409 reverse range survives size, properties and color, typing lands at the joined seam, history and reopen');
  } finally {
    record('t409-selection',name,{ selected, anchor, focus, left, right, inserted, steps, stages });
  }
}
