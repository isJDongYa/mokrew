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
import { statSync } from 'node:fs';
import { join } from 'node:path';
import { setupWordRibbon } from './check-docx-top-desktop.mjs';

export const t101Fixtures = ['docx-01-operations-handbook.docx','docx-18-named-style-inheritance.docx'];
const home = '.document-ribbon:not([hidden])';
const trigger = home+' .word-quick-styles button[aria-label="样式图库"]';
const gallery = '.word-style-gallery[role=dialog]';
const search = gallery+' input[type=search]';
const category = gallery+' select[aria-label="段落样式分类"]';
const grid = gallery+' .word-style-gallery-tiles';
const tile = id => grid+' [data-word-paragraph-style="'+id+'"]';
const more = gallery+' .word-style-gallery-more';
const preview = '.word-font-hover-preview';
const digest = model => createHash('sha256').update(JSON.stringify(model)).digest('hex');
const keys = {Home:36,End:35,PageUp:33,PageDown:34,ArrowLeft:37,ArrowUp:38,ArrowRight:39,ArrowDown:40,Enter:13};

function inspect(selector) {
  const grid = document.querySelector(selector), panel = grid.closest('[role=dialog]');
  const items = [...grid.querySelectorAll('[role=radio]')];
  const rect = grid.getBoundingClientRect(), boxes = items.map(el=>el.getBoundingClientRect());
  const visible = boxes.map(box=>box.width>0 && box.top>=rect.top-1 && box.bottom<=rect.bottom+1);
  const ids = items.map(el=>el.dataset.wordParagraphStyle);
  const focused = items.indexOf(document.activeElement);
  const empty = panel.querySelector('[role=status]');
  const showMore = panel.querySelector('.word-style-gallery-more');
  return {
    ids, checked:items.filter(el=>el.ariaChecked==='true').map(el=>el.dataset.wordParagraphStyle),
    width:innerWidth,columns:getComputedStyle(grid).gridTemplateColumns.split(' ').length,
    firstRow:boxes.filter(box=>box.top===boxes[0]?.top).length,
    scroll:grid.scrollTop,range:grid.scrollHeight-grid.clientHeight,visible:visible.filter(Boolean).length,
    focused,focusVisible:visible[focused]??false,more:!!showMore?.offsetWidth,empty:empty?.offsetWidth?empty.textContent:'',
    category:panel.querySelector('select').value,query:panel.querySelector('input[type=search]').value,
  };
}

function paperSelection() {
  const selected = getSelection();
  const point = (node,offset) => {
    const p = (node?.nodeType===1?node:node?.parentElement)?.closest('[data-paragraph]');
    if (!p) return null;
    const range = new Range();
    range.selectNodeContents(p);
    range.setEnd(node,offset);
    return [p.dataset.paragraph,range.toString().length];
  };
  return { text:selected.toString(),anchor:point(selected.anchorNode,selected.anchorOffset),focus:point(selected.focusNode,selected.focusOffset) };
}

export async function checkDocxT101(context) {
  const { call, evaluate, mediaFixture, mousePoint, passed, project, reopenSavedOffice, saveDocument, shot, toggleMax, ui, until, valueOf } = context;
  for (const [index,name] of t101Fixtures.entries()) {
    if (index) await toggleMax(false);
    const source = join(mediaFixture,'__echoink_document_fixtures__','docx',name);
    const copy = join(project,name), src = statSync(source), dst = statSync(copy);
    assert.ok(src.dev!==dst.dev || src.ino!==dst.ino);
    const prefix = index?'t101-18':'t101-01';
    const { click, clickGlyph, exit, history, idle, observe, p, press, record, select, status, typing, word } =
      await setupWordRibbon(context,name);
    const initial = await word(), block = initial.blocks[4], label = block.text.slice(0,14);
    const definitions = initial.styleSheet.styles, styles = new Map(definitions.map(s=>[s.id,s]));
    const choices = initial.styles.filter(s=>s.type==='paragraph' && typeof s.id==='string' &&
      !styles.get(s.id)?.hidden && !styles.get(s.id)?.locked);
    const ids = ['',...choices.map(s=>s.id)];
    const custom = choices.filter(s=>styles.get(s.id)?.customStyle).map(s=>s.id);
    const normal = definitions.find(s=>s.type==='paragraph' && s.default)?.id;
    assert.equal(normal,'Normal');
    const current = block.styleId??normal;
    assert.equal(current,index?'TransferNote':'Normal');
    const inspectGrid = () => evaluate('('+inspect.toString()+')('+JSON.stringify(grid)+')');
    const selection = () => evaluate('('+paperSelection.toString()+')()');
    const absent = selector => until(()=>evaluate('!'+ui(selector)),'dismiss '+selector);
    const hover = async selector => {
      await call('Input.dispatchMouseEvent',{type:'mouseMoved',...await mousePoint(selector)});
      await idle();
    };
    const state = async () => {
      const { cursor, dirty, revision } = await status(), model = await word();
      const target = model.blocks[4];
      return {cursor,dirty,revision,ast:digest([model.blocks,model.styleSheet]),style:target.styleId??null,
        outline:target.outlineLevel??9,size:target.runs[0].fontSize};
    };
    const shots = [], steps = [];
    const snap = async phase => { shots.push(prefix+'-'+phase); await shot(prefix+'-'+phase) };
    const focusKey = async (key,expected) => {
      await press(key,key,keys[key]);
      await idle();
      const info = await inspectGrid();
      if (expected!==undefined) assert.equal(info.focused,expected,key);
      assert.ok(info.focused>=0 && info.focusVisible,key+' focuses a visible tile '+JSON.stringify(info));
      steps.push({key,index:info.focused,id:info.ids[info.focused],scroll:info.scroll});
      return info;
    };
    const open = async () => {
      await observe(home+' [data-office-tab=home][aria-selected=true]');
      await click(trigger+':enabled');
      await observe(grid+'[role=radiogroup]');
      await observe(trigger+'[aria-expanded=true]');
      await observe(category);
      return inspectGrid();
    };

    await clickGlyph(p,2);
    assert.equal(await select(p,p,0,14,true),label);
    const selected = await selection();
    assert.deepEqual(selected,{text:label,anchor:[block.id,14],focus:[block.id,0]});
    const baseline = await state();
    const first = await open();
    assert.equal(first.width,1760);
    assert.equal(first.columns,5);
    assert.equal(first.firstRow,5);
    assert.equal(first.visible,25);
    assert.ok(first.ids.length>25 && first.range>0);
    assert.deepEqual(first.ids.slice(0,5),['Normal','Heading1','Heading2','Heading3','Heading4']);
    assert.ok(first.ids.includes(''));
    assert.deepEqual(first.checked,[current]);
    assert.equal(first.more,ids.length>25);
    assert.equal(first.category,'all');
    assert.equal(first.query,'');
    assert.equal(first.scroll,0);
    await observe(tile('')+'[aria-label="默认段落样式"]:enabled');
    await snap('first');
    const point=await mousePoint(tile('Heading2'));
    const wheel=deltaY=>call('Input.dispatchMouseEvent',{type:'mouseWheel',...point,deltaX:0,deltaY});
    await wheel(270);
    await until(async()=> (await inspectGrid()).scroll>0,'scroll presets without clicking More');
    const scrolled=await inspectGrid();
    await snap('scroll');
    await wheel(-540);
    await until(async()=> (await inspectGrid()).scroll===0,'return to the first row');
    await hover(search);
    await absent(preview);
    assert.deepEqual(await state(),baseline);

    const heading = 'Heading2';
    await hover(tile(heading));
    await observe(p+' '+preview);
    const spans = await evaluate(`[...document.querySelectorAll(${JSON.stringify(p+' '+preview)})].map(node=>({
      text:node.textContent,pt:parseFloat(getComputedStyle(node).fontSize)*.75,bold:Number(getComputedStyle(node).fontWeight)>=600
    }))`);
    assert.equal(spans.map(s=>s.text).join(''),block.text);
    assert.ok(spans.every(s=>s.bold && Math.abs(s.pt-styles.get(heading).runFormat.fontSize)<.02));
    assert.deepEqual(await state(),baseline);
    await snap('hover');
    await hover(search);
    await absent(preview);
    assert.deepEqual(await state(),baseline);
    await snap('leave');
    await hover(tile(heading));
    await observe(p+' '+preview);
    await exit(gallery);
    await absent(preview);
    await observe(trigger+'[aria-expanded=false]');
    assert.deepEqual(await selection(),selected);
    assert.deepEqual(await state(),baseline);
    await snap('escape');

    await open();
    if (first.more) await click(more+':enabled');
    const expanded = await inspectGrid();
    assert.deepEqual([...expanded.ids].sort(),[...ids].sort());
    assert.deepEqual(expanded.checked,[current]);
    assert.equal(expanded.more,false);
    if (first.more) {
      assert.ok(expanded.range>0);
      assert.ok(expanded.focused>=0);
    } else await focusKey('ArrowDown',0);
    await focusKey('Home',0);
    await focusKey('ArrowRight',1);
    await focusKey('ArrowDown',6);
    await focusKey('ArrowLeft',5);
    await focusKey('ArrowUp',0);
    if (expanded.range>0) {
      const down = await focusKey('PageDown');
      assert.ok(down.focused>0 && down.scroll>0);
      await snap('page-down');
      const up = await focusKey('PageUp');
      assert.ok(up.focused<down.focused && up.scroll<down.scroll);
    }
    const last = await focusKey('End',expanded.ids.length-1);
    if (expanded.range>0) assert.ok(last.scroll>0);
    await snap('last');
    await focusKey('Home',0);
    await valueOf(category,'custom');
    await idle();
    const filtered = await inspectGrid();
    assert.deepEqual([...filtered.ids].sort(),[...custom].sort());
    if (index) assert.ok(filtered.ids.includes('TransferNote'));
    else assert.match(filtered.empty,/没有匹配样式/u);
    await snap('custom');
    await valueOf(category,'headings');
    await idle();
    const headings = await inspectGrid();
    assert.ok(headings.ids.includes(heading) && !headings.ids.includes('Normal') && !headings.ids.includes(''));
    assert.ok(headings.ids.every(id=>/^(heading|标题)\s*[1-9]$/iu.test(id) ||
      /^(heading|标题)\s*[1-9]$/iu.test(styles.get(id)?.name) || Number(styles.get(id)?.outlineLevel??styles.get(id)?.paragraphFormat?.outlineLevel)<9));
    await snap('headings');
    await click(search);
    await typing('No matching heading T101');
    const empty = await inspectGrid();
    assert.deepEqual(empty.ids,[]);
    assert.match(empty.empty,/没有匹配样式/u);
    assert.equal(empty.more,false);
    await snap('empty');
    await exit(gallery);
    await absent(preview);
    assert.deepEqual(await selection(),selected);
    assert.deepEqual(await state(),baseline);

    await open();
    const targetId = index?'':heading;
    await click(search);
    await typing(index?'默认段落样式':heading);
    const matched = await inspectGrid();
    assert.deepEqual(matched.ids,[targetId]);
    await focusKey('ArrowDown',0);
    await snap('keyboard');
    await press('Enter','Enter',13);
    await absent(gallery);
    await absent(preview);
    const verify = async (phase,committed) => {
      await until(async()=> {
        const now = await status();
        return now.cursor===baseline.cursor+Number(committed) && now.dirty===committed;
      },phase+' single history step');
      await idle();
      const actual = await state();
      if (!committed) assert.equal(actual.ast,baseline.ast);
      else {
        assert.notEqual(actual.ast,baseline.ast);
        assert.equal(actual.style,targetId||null);
        assert.equal(actual.outline,index?9:1);
      }
      await snap(phase);
      return actual;
    };
    const applied = await verify('confirmed',true);
    await history('撤销');
    const undo = await verify('undo',false);
    await history('重做');
    const redo = await verify('redo',true);
    assert.equal(redo.ast,applied.ast);
    await saveDocument();
    const saved = await state();
    assert.equal(saved.dirty,false);
    assert.equal(saved.ast,applied.ast);
    await reopenSavedOffice(name,p);
    const reopened = await state(), model = await word();
    assert.equal(reopened.dirty,false);
    assert.equal(reopened.style,applied.style);
    assert.equal(reopened.outline,applied.outline);
    assert.equal(reopened.size,applied.size);
    assert.deepEqual(model.blocks.map(b=>b.text),initial.blocks.map(b=>b.text));
    assert.deepEqual(model.blocks.map(b=>b.styleId),initial.blocks.map((b,i)=>i===4?targetId||undefined:b.styleId));
    const runStyles = paragraph => paragraph.runs.map(r=>[r.text,r.styleId]);
    assert.deepEqual(runStyles(model.blocks[4]),runStyles(block));
    if (index) assert.ok(model.blocks[4].runs.some(r=>r.styleId==='ReadingEmphasis'));
    assert.deepEqual(model.styleSheet.styles,initial.styleSheet.styles);
    if (await evaluate('Boolean('+ui('button.document-mode[aria-label="编辑"]')+')')) await click('button.document-mode[aria-label="编辑"]');
    await clickGlyph(p,2);
    const finalGrid = await open();
    assert.deepEqual(finalGrid.checked,[targetId||normal]);
    await snap('reopened');
    await exit(gallery);
    assert.equal(statSync(source).mtimeMs,src.mtimeMs);
    record(prefix,name,{selected,baseline,first,scrolled,spans,expanded,steps,filtered,headings,empty,matched,applied,undo,redo,saved,reopened,finalGrid,shots});
  }
  passed('DOCX-T-101 Home style gallery, keyboard paging, filters, transient preview and selection-safe history on 01 and 18');
}
