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
import { installMemoryClipboard } from './docx-memory-clipboard.mjs';

export const t407Fixtures = ['docx-01-operations-handbook.docx'];
const ribbon = '.document-ribbon[data-word-ribbon]:not([hidden])';
const action = title => ribbon + ' button[aria-label="' + title + '"]';
const modal = 'dialog.word-settings[open]';
const layer = '.overlay-layer [role=menu]';
const menu = layer + ' [aria-label="文字格式"]';
const bold = layer + ' [role=menuitemradio][aria-label="加粗"]';
const cases = [
  ['font','字体设置','文本效果…','设置文本效果格式'],
  ['paragraph','段落设置','制表位','制表位'],
  ['table','表格属性','单元格选项','单元格选项'],
];

function edgePoint(selector,right,bottom,move) {
  const viewport = document.querySelector('.document-body');
  const root = document.querySelector(selector);
  const r = viewport.getBoundingClientRect();
  const range = getSelection().getRangeAt(0);
  const rects = [...range.getClientRects()].filter(b=>b.width>6&&b.height>2);
  const box = rects.sort((a,b)=>right?b.right-a.right:a.left-b.left)[0];
  const x = right?box.right-4:box.left+4, y = box.y+box.height/2;
  const dx = x - (right?r.right-20:r.left+20);
  const dy = y - (bottom?r.bottom-24:r.top+24);
  if (move) {
    viewport.scrollLeft += dx;
    viewport.scrollTop += dy;
  }
  const target = document.elementFromPoint(x,y);
  return {x,y,dx,dy,hit:root.contains(target),node:target?.className};
}

function trackPaper() {
  const root = document.querySelector('.document-body');
  const viewport = root.getBoundingClientRect();
  const panels = [...document.querySelectorAll('dialog[open],.overlay-layer [role=menu]')].map(e=>e.getBoundingClientRect());
  for (const p of root.querySelectorAll('.office-page')) {
    const r = p.getBoundingClientRect();
    for (let y=Math.max(viewport.top,r.top)+10;y<Math.min(viewport.bottom,r.bottom)-8;y+=22) {
      for (let x=Math.max(viewport.left,r.left)+10;x<Math.min(viewport.right,r.right)-8;x+=22) {
        if (panels.some(b=>x>=b.left-4 && x<=b.right+4 && y>=b.top-4 && y<=b.bottom+4)) continue;
        const target=document.elementFromPoint(x,y);
        if (!target?.matches('dialog[open],.backdrop')) continue;
        const hits = [];
        const listener = e => hits.push(e.type);
        const events = ['pointerdown','pointerup','click'];
        for (const type of events) root.addEventListener(type,listener,true);
        window.finishPaperCheck = () => {
          for (const type of events) root.removeEventListener(type,listener,true);
          delete window.finishPaperCheck;
          return hits;
        };
        return {x,y,layer:target.className,page:p.dataset.documentPage};
      }
    }
  }
  throw Error('No covered paper point outside the popup');
}

function state() {
  const active = document.activeElement;
  const range = getSelection();
  const root = document.querySelector('.document-body');
  const rect = node => {
    const r = node.getBoundingClientRect();
    return [r.x,r.y,r.width,r.height].map(Math.round);
  };
  const panels = [...document.querySelectorAll('dialog.word-settings[open],.overlay-layer [role=menu]')].map(d => ({
    label:d.ariaLabel, rect:rect(d), active:d.contains(active), modal:d.matches(':modal'),
    overflow:[d.scrollWidth-d.clientWidth,d.scrollHeight-d.clientHeight], scroll:d.scrollTop,
  }));
  return {
    panels, view:[innerWidth,innerHeight], focus:active.ariaLabel || active.name || active.className || active.tagName,
    editor:root.contains(active), focusRect:rect(active), selection:range.toString(), direction:range.direction, scroll:[root.scrollLeft,root.scrollTop],
  };
}

export async function checkDocxT407(context) {
  const { resize, shot, evaluate, call, passed, until } = context;
  const clipboard = await installMemoryClipboard(context);
  try {
    const { click, clickGlyph, idle, line, name, observe, p, press, read, record, select, status, word } =
      await setupWordRibbon(context, t407Fixtures[0]);
    const original = await word(), start = await status();
    const evidence = [];
    const evaluateUI = (fn,...args) => evaluate('(' + fn.toString() + ')(...' + JSON.stringify(args) + ')');
    const capture = async key => {
      await idle();
      await evaluate('Promise.allSettled([...document.querySelectorAll("dialog.word-settings[open],.overlay-layer .menu")].flatMap(n=>n.getAnimations().map(a=>a.finished)))');
      const result = await evaluateUI(state);
      evidence.push({key,...result});
      for (const panel of result.panels) {
        const [x,y,w,h] = panel.rect;
        assert.ok(x>=0 && y>=0 && w>0 && h>0 && x+w<=result.view[0]+1 && y+h<=result.view[1]+1,
          JSON.stringify({key,panel,view:result.view}));
        assert.ok(panel.overflow[0]<=1, key+' horizontal clipping');
        if (panel.label) assert.ok(panel.modal, key+' must retain native modality');
      }
      return result;
    };
    const escape = async key => {
      await press('Escape','Escape',27);
      await idle();
      return capture(key);
    };
    const tap = async ({x,y},button='left') => {
      for (const type of ['mousePressed','mouseReleased']) await call('Input.dispatchMouseEvent',{
        type,x,y,button,buttons:type==='mousePressed'?(button==='right'?2:1):0,clickCount:1,
      });
      await idle();
    };
    const outside = async key => {
      const point = await evaluateUI(trackPaper);
      try { await tap(point) }
      finally {
        const hits = await evaluate('window.finishPaperCheck()');
        evidence.push({key,point,hits});
        assert.deepEqual(hits, [], 'paper received a click through ' + key);
      }
    };
    const returned = (result,selected) => {
      assert.deepEqual(result.panels,[]);
      assert.ok(result.editor);
      assert.equal(result.selection,selected);
      assert.equal(result.direction,'backward');
    };
    const keyboard = async label => {
      await evaluateUI(s => {
        const b = document.querySelector(s);
        const controls = [...b.closest('.office-tool-group').querySelectorAll('button,input,select')]
          .filter(el=>el.tabIndex>=0 && el.offsetWidth && !el.disabled && !el.closest('[inert]'));
        controls[controls.indexOf(b)-1].focus({preventScroll:true});
      },action(label));
      await press('Tab','Tab',9);
      assert.equal(await evaluate('document.activeElement.ariaLabel'),label);
      for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{
        type,key:'Enter',code:'Enter',windowsVirtualKeyCode:13,...(type==='keyDown'?{text:'\r'}:{}),
      });
      await observe(modal+'[aria-label="'+label+'"]');
      const closed=await escape('keyboard-return');
      assert.equal(closed.focus,label);
      assert.deepEqual(closed.panels,[]);
    };
    for (const [key,label,sub,title] of cases) {
      await resize(1760,980);
      const inCell = key==='table';
      const target = inCell ? line('E0000015') : p;
      await clickGlyph(target,1);
      await click(ribbon+' [data-office-tab=' + (inCell?'table':'home') + ']');
      const selected = await select(target,target,0,inCell?4:14,true);
      await capture(key+'-start');
      await click(action(label)+':enabled');
      await observe(modal+'[aria-label="'+label+'"]');
      if (inCell) await click(modal+' [role=tab][aria-label="单元格"]');
      const parent = await capture(key+'-parent');
      assert.deepEqual(parent.panels.map(d=>d.label),[label]);
      await click(modal+' button[aria-label="'+sub+'"]:enabled:not([hidden])');
      await observe(modal+'[aria-label="'+title+'"]');
      const expected = key==='paragraph' ? [title] : [label,title];
      const child = await capture(key+'-child');
      assert.deepEqual(child.panels.map(d=>d.label),expected);
      assert.ok(child.panels.at(-1).active);
      await outside(key+'-backdrop');
      assert.deepEqual((await capture(key+'-outside')).panels.map(d=>d.label),expected);
      await resize(464,414);
      const small = await capture(key+'-small');
      assert.deepEqual(small.panels.map(d=>d.label),expected);
      const top = small.panels.at(-1);
      assert.ok(top.active && top.overflow[1]>0);
      const [x,y,w] = top.rect;
      await call('Input.dispatchMouseEvent',{type:'mouseWheel',x:x+w/2,y:y+28,deltaX:0,deltaY:top.scroll ? -200 : 200});
      await until(async()=>await read(modal+'[aria-label="'+title+'"]','scrollTop')!==top.scroll,key+' scrolls in the active dialog');
      const scrolled = await capture(key+'-scrolled');
      assert.deepEqual(scrolled.scroll,small.scroll);
      assert.notEqual(scrolled.panels.at(-1).scroll,top.scroll);
      await shot('t407-'+key+'-small');
      const back = await escape(key+'-back');
      assert.deepEqual(back.panels.map(d=>d.label),[label]);
      assert.equal(back.focus,sub);
      const [fx,fy,fw,fh] = back.focusRect;
      assert.ok(fx>=0 && fy>=0 && fx+fw<=back.view[0] && fy+fh<=back.view[1]);
      await shot('t407-'+key+'-parent');
      await resize(1760,980);
      await idle();
      returned(await escape(key+'-exit'),selected);
      if (key==='font') await keyboard(label);
    }
    for (const [right,bottom] of [[false,false],[true,false],[true,true],[false,true]]) {
      await resize(644,594);
      await idle();
      const key = (bottom?'bottom':'top')+'-'+(right?'right':'left');
      await clickGlyph(p,2);
      const selected = await select(p,p,0,original.blocks[4].text.length,true);
      await evaluateUI(edgePoint,p,right,bottom,true);
      await idle();
      const point = await evaluateUI(edgePoint,p,right,bottom,false);
      assert.ok(point.hit && Math.abs(point.dx)<90 && Math.abs(point.dy)<2, JSON.stringify(point));
      evidence.push({key,point});
      await capture(key+'-before');
      await tap({x:point.x,y:point.y},'right');
      await observe(menu+'[aria-haspopup=menu]');
      const first=await capture(key+'-first');
      assert.equal(first.panels.length,1);
      const [x,y,w,h]=first.panels[0].rect;
      assert.ok(right ? x+w<=point.x+1 : x>=point.x-1);
      assert.ok(bottom ? y+h<=point.y+1 : y>=point.y-1);
      await click(menu);
      await observe(bold);
      const nested=await capture(key+'-nested');
      assert.equal(nested.focus,'加粗');
      assert.equal(nested.panels.length,2);
      assert.ok(right ? nested.panels[1].rect[0]<x : nested.panels[1].rect[0]>x);
      await shot('t407-'+key);
      await resize(604,550);
      const small=await capture(key+'-small');
      assert.equal(small.panels.length,2);
      await evaluate('document.querySelector(".document-body").scrollBy(0,28)');
      const moved=await capture(key+'-scroll');
      assert.notEqual(moved.scroll[1],small.scroll[1]);
      assert.equal(moved.panels.length,2);
      const back=await escape(key+'-back');
      assert.equal(back.panels.length,1);
      assert.equal(back.focus,'文字格式');
      if (bottom && right) {
        await click(menu);
        await observe(bold);
        await outside(key+'-backdrop');
        assert.equal((await capture(key+'-outside')).panels.length,1);
      }
      returned(await escape(key+'-exit'),selected);
    }
    const end = await status();
    for (const k of ['cursor','revision','dirty','path']) assert.equal(start[k],end[k]);
    assert.deepEqual((await word()).blocks,original.blocks);
    assert.deepEqual(await clipboard.read(),{});
    record('t407-popups',name,{evidence,revision:end.revision,cursor:end.cursor});
    passed('DOCX-T-407');
  } finally { await clipboard.dispose() }
}
