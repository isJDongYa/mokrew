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
import { localDocxDriver, paperVisualFixtures } from './check-docx-visual-desktop.mjs';
import { mixedStyleFixtures } from './check-docx-paper-drafts-desktop.mjs';
import { bidiFixtures } from './check-docx-type-metrics-desktop.mjs';

export { mixedStyleFixtures, bidiFixtures };
export const wordRangeFixtures = [paperVisualFixtures[0]];
export const wordPickFixtures = [...wordRangeFixtures,...mixedStyleFixtures];
const toolbar = '.word-selection-toolbar';
const styles = p => p.runs.flatMap(r => r.text.split('').map(letter => [
  letter, r.bold ?? false, r.italic ?? false, r.underline ?? false, r.color ?? null, r.fontSize ?? null
]));

async function rangeDriver(context, [name], id) {
  const { evaluate, call, resize, until, saveDocument, reopenSavedOffice, shot } = context;
  const d = localDocxDriver(context);
  await resize(1580, 970);
  await d.scenario(name);
  const target = d.line(id);
  const get = async () => (await d.word()).blocks.find(p => p.id === 'word:para:' + id);
  const original = await get();
  assert.ok(original);
  const idle = () => evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
  const at = offset => evaluate('(' + function(selector, index) {
    const p = document.querySelector(selector);
    p.scrollIntoView({block:'center'});
    const nodes = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
    while (nodes.nextNode()) {
      const node = nodes.currentNode;
      if (index > node.length) { index -= node.length; continue; }
      const range = new Range();
      range.setStart(node, index);
      range.collapse(true);
      const box = range.getBoundingClientRect();
      return {x:box.x, y:box.y + box.height/2};
    }
  } + ')(' + JSON.stringify(target) + ',' + offset + ')');
  const selection = () => evaluate('(' + function(selector) {
    const s = getSelection(), p = document.querySelector(selector);
    function offset(n, i) {
      if (!n || !p.contains(n)) return null;
      const r = new Range();
      r.selectNodeContents(p);
      r.setEnd(n, i);
      return r.toString().length;
    }
    return {anchor:offset(s.anchorNode,s.anchorOffset), focus:offset(s.focusNode,s.focusOffset), text:s.toString()};
  } + ')(' + JSON.stringify(target) + ')');
  const pointer = (type, position, buttons) => call('Input.dispatchMouseEvent',
    {type, ...position, button:'left', buttons, clickCount:1});
  const drag = async (start, end) => {
    const anchor = await at(start), focus = await at(end);
    await idle();
    await pointer('mousePressed', anchor, 1);
    for (let i=1; i<=5; i++) await pointer('mouseMoved',
      {x:anchor.x+(focus.x-anchor.x)*i/5, y:anchor.y+(focus.y-anchor.y)*i/5}, 1);
    await pointer('mouseReleased', focus, 0);
    await idle();
    const active = await selection();
    assert.deepEqual(active, {anchor:start,focus:end,text:original.text.slice(end,start)});
    return {anchor,focus,active};
  };
  const reopen = async (expected, label, data) => {
    await saveDocument();
    await reopenSavedOffice(name,target);
    const current = await get();
    assert.deepEqual(styles(current), styles(expected));
    await d.expect(target,expected.text);
    await shot(label+'-reopened');
    d.record(label,name,{...data, original:original.runs, reopened:current.runs});
  };
  return {...d, target, get, original, at, selection, drag, idle, reopen};
}

export async function checkReverseRuns(context) {
  const { shot, passed, until } = context;
  const { original, target, get, drag, typing, expect, history, selection, idle, reopen } =
    await rangeDriver(context,mixedStyleFixtures,'E0000003');
  const from = original.text.indexOf('Bold')+2, to = original.text.indexOf('Italic')+6;
  assert.ok(from>2 && to>from);
  const pulled = await drag(to,from);
  await shot('reverse-runs-selected');
  await typing('确认');
  const result = original.text.slice(0,from)+'确认'+original.text.slice(to);
  await expect(target,result);
  await until(async () => (await get()).text===result,'replace backward selection');
  const changed = await get();
  assert.deepEqual(styles(changed).slice(0,from),styles(original).slice(0,from));
  assert.deepEqual(styles(changed).slice(from+2),styles(original).slice(to));
  await history('撤销');
  await expect(target,original.text);
  await idle();
  assert.deepEqual(styles(await get()),styles(original));
  const restored = await selection();
  assert.deepEqual(restored,pulled.active);
  await shot('reverse-runs-restored');
  await history('重做');
  await expect(target,result);
  assert.deepEqual(styles(await get()),styles(changed));
  await reopen(changed,'reverse-runs',{pulled,restored});
  passed('UI-E029');
}

export async function checkFloatWord(context) {
  const { evaluate, shot, passed, until, mouseClick, call } = context;
  const { original, get, target, drag, observe, history, cursor, reopen, idle } =
    await rangeDriver(context,wordRangeFixtures,'00004602');
  assert.equal(original.text.slice(12,19),'charlie');
  const pulled = await drag(19,12);
  const italic = toolbar+' button[aria-label="斜体"]';
  await observe(italic);
  const rect = () => evaluate('document.querySelector('+JSON.stringify(toolbar)+')?.getBoundingClientRect().toJSON()');
  const box = await rect();
  assert.ok(box.width && box.height);
  for (const {x,y} of [pulled.anchor,pulled.focus]) {
    assert.ok(y<box.top || y>box.bottom || x<box.left || x>box.right);
  }
  await shot('float-word-selected');
  await mouseClick(italic);
  await until(async () => (await get()).runs.some(r=>r.italic),'italic at selection');
  const current = await get(), expected = styles(original);
  for (let i=12;i<19;i++) expected[i][2]=true;
  assert.deepEqual(styles(current),expected);
  const blank = await evaluate('(' + function(selector) {
    const p = document.querySelector(selector), b = p.getBoundingClientRect();
    const r = new Range();
    r.selectNodeContents(p);
    const t = r.getBoundingClientRect();
    return {x:(b.right+t.right)/2,y:t.top+t.height/2,gap:b.right-t.right};
  } + ')('+JSON.stringify(target)+')');
  assert.ok(blank.gap>10);
  const click = async (x,y) => {
    for (const type of ['mousePressed','mouseReleased']) await call('Input.dispatchMouseEvent',
      {type,x,y,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1});
    await idle();
  };
  await click(blank.x,blank.y);
  await until(async () => !(await rect())?.width,'old toolbar is gone');
  const uncovered = await evaluate('(' + function(box) {
    for (let y=box.top+2;y<box.bottom;y+=3) for (let x=box.left+2;x<box.right;x+=5) {
      const node = document.elementFromPoint(x,y)?.closest('[data-word-paper-text]');
      if (node?.textContent) return {x,y,id:node.dataset.paragraph};
    }
  } + ')('+JSON.stringify(box)+')');
  assert.ok(uncovered,'old toolbar surface must expose the document');
  await click(uncovered.x,uncovered.y);
  const placed = await cursor();
  assert.equal(placed?.id,uncovered.id);
  await shot('float-word-cleared');
  for (const [label,snapshot] of [['撤销',original],['重做',current]]) {
    await history(label);
    await until(async () => JSON.stringify(styles(await get()))===JSON.stringify(styles(snapshot)),label);
  }
  await reopen(current,'float-word',{pulled,box,blank,uncovered,placed});
  passed('UI-E038');
}

export async function checkClusterSteps(context) {
  const { probe } = await import('./check-docx-page-geometry-desktop.mjs');
  const { shot, passed, until } = context;
  const test = probe(context, mixedStyleFixtures[0]);
  const { original, get, target, press, typing, expect, history, cursor, reopen, idle, select } =
    await rangeDriver(context,mixedStyleFixtures,'E0000004');
  const pieces = ['👨‍👩‍👧‍👦','🇨🇳','👍🏽','✈️','क्षि','e\u0301'];
  const base = original.text.length, combined = original.text+pieces.join('');
  const offsets = pieces.reduce((path,s)=>[...path,path.at(-1)+s.length],[base]);
  const query = {scope:'paragraph',id:original.id};
  const verify = async text => {
    await expect(target,text);
    await until(async () => (await get()).text === text,'AST text after keyboard step');
    assert.equal((await test.read(query)).text,text);
    assert.ok(text.isWellFormed());
  };
  const log = [];
  const check = async (step,offset) => {
    await idle();
    const focus = await cursor();
    assert.equal(focus?.offset,offset,JSON.stringify({step,offset,focus,log}));
    log.push({step,offset});
  };
  await select(target,target,base,base);
  await typing(pieces.join(''));
  await verify(combined);
  await check('insert',offsets.at(-1));
  // Real DOCX runs can split one base/mark pair. Preserve that distinction
  // while disallowing a text deletion that splits the same grapheme.
  const cut = offsets.at(-1)-1;
  await test.edit({kind:'word.setRunFormat',paragraphId:original.id,startOffset:offsets[2],
    endOffset:cut,format:{bold:true}});
  await until(async () => (await get()).runs.some(r=>r.bold && r.text.endsWith('e')),'style ends between e and its accent');
  const styled = await get();
  assert.ok(!styled.runs.at(-1).bold);
  const interior = [];
  for (let n=0;n<pieces.length;n++) {
    const i=offsets[n]+[...pieces[n]][0].length;
    const before=await get();
    await assert.rejects(test.edit({kind:'word.editTextSelection',paragraphId:original.id,
      startOffset:i,endOffset:offsets[n+1],text:'x'}),/grapheme|字素|字符/u);
    assert.deepEqual(styles(await get()),styles(before));
    interior.push(i);
  }
  await select(target,target,combined.length,combined.length);
  for (const [key,code,path] of [['ArrowLeft',37,offsets.slice(0,-1).reverse()],['ArrowRight',39,offsets.slice(1)]]) {
    for (const offset of path) {
      await press(key,key,code);
      await check(key,offset);
    }
  }
  await shot('clusters-styled');
  for (let n=pieces.length;n>0;n--) {
    const value=combined.slice(0,offsets[n-1]);
    await press('Backspace','Backspace',8);
    await verify(value);
    await check('delete',offsets[n-1]);
    await history('撤销');
    await verify(combined.slice(0,offsets[n]));
    await check('undo',offsets[n]);
    await history('重做');
    await verify(value);
    await check('redo',offsets[n-1]);
  }
  for (const offset of offsets.slice(1)) {
    await history('撤销');
    await verify(combined.slice(0,offset));
  }
  assert.deepEqual(styles(await get()),styles(styled));
  const from = offsets[1], to = offsets.at(-1);
  assert.equal(await select(target,target,from,to,true),combined.slice(from,to));
  await typing('替换');
  const result=combined.slice(0,from)+'替换';
  await verify(result);
  await check('replace',result.length);
  for (const [label,value] of [['撤销',combined],['重做',result],['撤销',combined]]) {
    await history(label);
    await verify(value);
  }
  assert.deepEqual(styles(await get()),styles(styled));
  await reopen(styled,'cluster-steps',{log,interior,pieces,from,to,result});
  assert.equal((await test.read(query)).text,combined);
  passed('ED-02-clusters');
}

export async function checkGateBidi(context) {
  const { evaluate, shot, passed, until } = context;
  const { original, target, get, press, selection, typing, select, record, expect, history, idle, reopen } =
    await rangeDriver(context,bidiFixtures,'00006603');
  const gate = original.text.indexOf('Gate W42');
  assert.ok(gate>0);
  const glyphs = await evaluate('(' + function(selector) {
    const nodes=document.createTreeWalker(document.querySelector(selector),NodeFilter.SHOW_TEXT);
    const r=new Range(), boxes=[];
    while(nodes.nextNode()) {
      const node=nodes.currentNode;
      for(let i=0;i<node.length;i++) {
        r.setStart(node,i);
        r.setEnd(node,i+1);
        const {x,y,width}=r.getBoundingClientRect();
        boxes.push({letter:node.data[i],x,y,width});
      }
    }
    return boxes;
  } + ')('+JSON.stringify(target)+')');
  record('gate-glyphs',null,glyphs);
  const path = [];
  const position = async key => {
    const pos = await selection();
    const rect = await evaluate('(' + function() {
      const s=getSelection(), r=new Range();
      r.setStart(s.focusNode,s.focusOffset);
      r.collapse(true);
      const {x,y}=r.getBoundingClientRect();
      return {x,y};
    } + ')()');
    path.push({key,...pos,...rect});
    record('gate-path',null,{gate,source:original.text,path});
    return path.at(-1);
  };
  const walk = async (right, extend, count) => {
    const key = right ? 'ArrowRight' : 'ArrowLeft';
    const fixed = (await selection()).anchor;
    for (let n=0;n<count;n++) {
      const prev=path.at(-1);
      await press(key,key,right ? 39 : 37,extend ? 8 : 0);
      const at=await position((extend?'shift+':'')+key);
      assert.ok(Math.abs(at.y-prev.y)<10 && (right ? at.x>prev.x : at.x<prev.x),
        JSON.stringify({at,prev}));
      assert.equal(at.anchor,extend ? fixed : at.focus);
    }
  };
  await select(target,target,gate,gate);
  const edge = await position('leftmost');
  await press('ArrowLeft','ArrowLeft',37);
  const nextLine = await position('wrap');
  assert.ok(nextLine.y > edge.y+10 && nextLine.focus > gate+8,JSON.stringify({edge,nextLine}));
  await press('ArrowRight','ArrowRight',39);
  const back = await position('wrap-back');
  assert.equal(back.focus,gate);
  assert.equal(back.x,edge.x);
  await select(target,target,gate+8,gate+8);
  await position('gate');
  // The first visual line is RTL. Gate is at its left edge, and the
  // Arabic word preceding it in storage is on the right.
  assert.ok(glyphs[gate-3].x>glyphs[gate+7].x);
  await walk(true,false,12);
  await walk(false,false,12);
  await walk(true,true,12);
  const {anchor,focus,text} = path.at(-1);
  assert.equal(anchor,gate+8);
  assert.ok(focus<gate);
  const from=Math.min(anchor,focus),to=Math.max(anchor,focus);
  assert.equal(text,original.text.slice(from,to));
  assert.ok(text.includes('W42') && /\p{Script=Arabic}/u.test(text),text);
  const copy = await evaluate('(' + function() {
    const data = new DataTransfer();
    document.dispatchEvent(new ClipboardEvent('copy',{clipboardData:data,bubbles:true,cancelable:true}));
    return data.getData('text/plain');
  } + ')()');
  assert.equal(copy,text);
  await shot('gate-bidi-reverse');
  await typing('W4207');
  const result = original.text.slice(0,from)+'W4207'+original.text.slice(to);
  await expect(target,result);
  await until(async () => (await get()).text===result,'logical order of the replaced number');
  const changed=await get();
  await history('撤销');
  await expect(target,original.text);
  await idle();
  assert.deepEqual(styles(await get()),styles(original));
  await history('重做');
  await expect(target,result);
  assert.deepEqual(styles(await get()),styles(changed));
  await reopen(changed,'gate-bidi',{from,to,copy,path});
  passed('UI-E018');
}

export async function checkPickWords(context) {
  const { call, shot, passed, toggleMax, project } = context;
  const { readFileSync } = await import('node:fs');
  const { join } = await import('node:path');
  const log=[];
  const mouse = (type, at, buttons, clickCount) => call('Input.dispatchMouseEvent',
    {type,...at,button:'left',buttons,clickCount});
  for (const [fixture,id,words] of [
    [wordRangeFixtures,'00004602',['bravo','charlie']],
    [mixedStyleFixtures,'E0000004',['café','A\u0301']],
  ]) {
    const file = join(project,fixture[0]);
    const bytes = readFileSync(file);
    const { original, at, status, selection, idle, record } = await rangeDriver(context,fixture,id);
    const before = await status();
    const hit = async offset => {
      const a=await at(offset),b=await at(offset+1);
      return {x:a.x+(b.x-a.x)*.35, y:a.y};
    };
    const verify = async (step,expected) => {
      await idle();
      const current=await selection();
      log.push({id,step,...current});
      record('pick-words',null,log);
      assert.equal(current.text,expected,step);
      assert.equal(Math.min(current.anchor,current.focus),original.text.indexOf(expected),step);
      assert.equal(Math.abs(current.focus-current.anchor),expected.length,step);
    };
    const [first,last]=words;
    const start=original.text.indexOf(first), end=original.text.indexOf(last);
    const a=await hit(start+1),b=await hit(end);
    const down = async point => {
      await mouse('mousePressed',point,1,1);
      await mouse('mouseReleased',point,0,1);
      await mouse('mousePressed',point,1,2);
    };
    await down(a);
    await verify('word',first);
    await mouse('mouseMoved',b,1,0);
    await verify('extend',original.text.slice(start,end+last.length));
    await shot('pick-words-'+id);
    await mouse('mouseMoved',a,1,0);
    await mouse('mouseReleased',a,0,2);
    await verify('reverse',first);
    await down(b);
    await mouse('mouseReleased',b,0,2);
    await verify('last',last);
    if (first==='café') {
      for (const [label,offset,expected] of [['punctuation',start+4,','],['space',start+5,' ']]) {
        const point=await hit(offset);
        await down(point);
        await mouse('mouseReleased',point,0,2);
        await idle();
        const s=await selection();
        log.push({id,step:label,...s});
        assert.equal(s.text,expected);
        assert.equal(Math.min(s.anchor,s.focus),offset);
      }
      record('pick-words',null,log);
    } else await toggleMax(false);
    assert.equal((await status()).cursor,before.cursor);
    assert.deepEqual(readFileSync(file),bytes);
  }
  passed('UI-E026');
}

export async function checkShortLine(context) {
  const { evaluate, shot, passed, saveDocument, reopenSavedOffice, until }=context;
  const { target, original, word, record, status, clickGlyph, typing, press, idle, history }=
    await rangeDriver(context,wordRangeFixtures,'00004605');
  const name=wordRangeFixtures[0], before=await status();
  const initial=(await word()).blocks;
  assert.deepEqual(initial.slice(4,6).map(p=>p.text),['Upper transfer','Lower transfer']);
  const summary=async () => (await word()).blocks.map(p=>p.text);
  const expected=initial.map(p=>p.text);
  expected.splice(5,0,'X');
  await clickGlyph(target,original.text.length);
  await press('Enter','Enter',13);
  await until(async () => (await word()).blocks.length===initial.length+1,'short paragraph added');
  await typing('X');
  await until(async () => (await word()).blocks[5].text==='X','short paragraph ready');
  const changed=(await word()).blocks;
  assert.deepEqual(await summary(),expected);
  const log=[];
  const position=async label => {
    await idle();
    const seen=await evaluate('(' + function(){
      const s=getSelection();
      function point(node,n) {
        const p=(node instanceof Element?node:node.parentElement).closest('[data-paragraph]');
        const r=new Range();
        r.selectNodeContents(p);
        r.setEnd(node,n);
        const offset=r.toString().length;
        r.collapse(false);
        return {id:p.dataset.paragraph,offset,x:r.getBoundingClientRect().x};
      }
      return {anchor:point(s.anchorNode,s.anchorOffset),focus:point(s.focusNode,s.focusOffset),text:s.toString()};
    } + ')()');
    log.push({label,...seen});
    record('short-line',null,log);
    return seen;
  };
  const mark=(await status()).cursor;
  for (const shift of [false,true]) {
    await clickGlyph(target,12);
    const start=await position('start');
    assert.equal(start.focus.offset,12);
    const ids=[5,6,5,4];
    for(const [i,index] of ids.entries()) {
      const key=i<2?'ArrowDown':'ArrowUp';
      await press(key,key,i<2?40:38,shift?8:0);
      const p=await position((shift?'shift+':'')+key);
      assert.equal(p.focus.id,changed[index].id);
      if(index===5) assert.equal(p.focus.offset,1);
      else assert.ok(Math.abs(p.focus.x-start.focus.x)<7,JSON.stringify({start,p}));
      if(shift) assert.deepEqual(p.anchor,start.anchor);
      else assert.deepEqual(p.focus,p.anchor);
      if(index===6) await shot(shift?'short-line-extended':'short-line-crossed');
      if(index===4) assert.deepEqual(p.focus,start.focus);
    }
  }
  assert.equal((await status()).cursor,mark);
  assert.ok(mark>before.cursor);
  for(const dir of [-1,1]){
    let i=dir===-1?mark:before.cursor;
    const finish=dir===-1?before.cursor:mark;
    while(i!==finish) {
      await history(dir===-1?'撤销':'重做');
      i+=dir;
      await until(async () => (await status()).cursor===i,'replay short paragraph history');
    }
    assert.deepEqual(await summary(),dir===-1?initial.map(p=>p.text):expected);
  }
  await saveDocument();
  await reopenSavedOffice(name,target);
  assert.deepEqual(await summary(),expected);
  await shot('short-line-reopened');
  record('short-line',name,{log,expected,historySteps:mark-before.cursor});
  passed('UI-E016');
}
