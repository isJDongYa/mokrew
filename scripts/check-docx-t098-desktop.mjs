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
import { strFromU8, unzipSync } from 'fflate';
import { setupWordRibbon } from './check-docx-top-desktop.mjs';
import { installMemoryClipboard } from './docx-memory-clipboard.mjs';

export const t098Fixtures = ['docx-01-operations-handbook.docx','docx-18-named-style-inheritance.docx'];
const ids = ['Normal','Heading1','Heading2','Heading3','Heading4'];
const labels = ['正文','标题 1','标题 2','标题 3','标题 4'];
const strip = '.document-ribbon:not([hidden]) .word-quick-styles';
const tile = id => strip + ' [data-word-style-tile="' + id + '"]';
const next = strip + ' button[aria-label="下一组样式"]';
const previous = strip + ' button[aria-label="上一组样式"]';
const paragraph = id => '.document-body p[data-paragraph="' + id + '"]';

function inspect(root) {
  const bar = document.querySelector(root), frame = bar.closest('.office-ribbon-body').getBoundingClientRect();
  const tiles = [...bar.querySelectorAll('[data-word-style-tile]')].map(el => {
    const rect = el.getBoundingClientRect(), style = getComputedStyle(el);
    return { id:el.dataset.wordStyleTile, label:el.ariaLabel, current:el.ariaPressed === 'true', text:el.textContent,
      kind:el.dataset.wordStyleKind, disabled:el.disabled, width:rect.width, visible:!el.closest('[inert]') && rect.width>0 && rect.right<=frame.right+1 && rect.left>=frame.left-1 &&
        el.contains(document.elementFromPoint(rect.left+rect.width/2,rect.top+rect.height/2)),
      detail:el.getAttribute('aria-description'), size:parseFloat(style.fontSize), family:style.fontFamily, bold:Number(style.fontWeight)>=600, italic:style.fontStyle==='italic',
      color:style.color, border:style.outlineWidth, clipped:el.scrollWidth>el.clientWidth };
  });
  const selected = getSelection();
  return { width:frame.width, tiles, previous:bar.querySelector('button[aria-label="上一组样式"]').disabled,
    next:bar.querySelector('button[aria-label="下一组样式"]').disabled,
    selection:[selected.toString(),selected.anchorNode?.parentElement?.closest('p')?.dataset.paragraph,selected.anchorOffset,
      selected.focusNode?.parentElement?.closest('p')?.dataset.paragraph,selected.focusOffset] };
}

// In-memory names exercise ambiguity without altering either fixture.
async function ambiguousNames() {
  const {wordStyleStrip} = await import(new URL('/_ui/document-docx/word-paragraph-layout.js',location.href).href);
  const styles = [
    {id:'duplicate',name:'标题 1',customStyle:true,outlineLevel:3,basedOn:'Normal'},
    {id:'Heading1',name:'heading 1',outlineLevel:0,link:'Heading1Char'},
    {id:'Heading1Char',name:'Heading 1 Char',type:'character',runFormat:{fontSize:19}},
    {id:'Normal',name:'Normal',runFormat:{fontSize:12}},
    {id:'custom',name:'标题附记',customStyle:true,outlineLevel:2,basedOn:'Normal'},
    {id:'local',name:'标题 2',outlineLevel:1},
  ].map(style=>({type:'paragraph',...style}));
  const tools = {label:text=>text[0]};
  const calls = [];
  const {control} = wordStyleStrip(tools,{styles,styleSheet:{styles}},'duplicate',id=>calls.push(id));
  const tiles = [...control.querySelectorAll('[data-word-style-tile]')];
  for (const t of tiles) t.click();
  return { calls, names:tiles.map(t=>t.ariaLabel), active:tiles.filter(t=>t.ariaPressed==='true').map(t=>t.dataset.wordStyleTile),
    details:tiles.map(t=>t.getAttribute('aria-description')) };
}

export async function checkDocxT098(context) {
  const { evaluate, mouseClick, passed, project, resize, reopenSavedOffice, saveDocument, shot, toggleMax, until } = context;
  const clipboard = await installMemoryClipboard(context);
  const read = () => evaluate('('+inspect.toString()+')('+JSON.stringify(strip)+')');
  try {
    for (const [index,name] of t098Fixtures.entries()) {
      if (index) await toggleMax(false);
      const { clickGlyph, cursor, exit, idle, observe, press, record, roundtrip, select, status, word } = await setupWordRibbon(context,name);
      const initial = await word();
      const prefix = index ? 't098-18' : 't098-01';
      const p = i => paragraph(initial.blocks[i].id);
      const resizeTo = async width => { await resize(width,980); await idle() };
      const steps = [], pages = [], resizing = [];
      const sizes = [11,index?14:17,13,11,11];
      const levels = [9,0,1,2,3];
      const targets = index ? [3,5,6,7,8] : [3,4,5,6,7];
      const active = async id => {
        await observe(tile(id)+'[aria-pressed=true]');
        const state = await read();
        assert.deepEqual(state.tiles.filter(t=>t.current).map(t=>t.id),[id]);
        assert.ok(state.tiles.every(t=>t.visible));
        assert.ok(parseFloat(state.tiles.find(t=>t.current).border)>=1);
        return state;
      };
      const before = unzipSync(readFileSync(join(project,name)));
      const source = await active(index ? 'TransferNote' : 'Normal');
      let names;
      if (index) {
        assert.equal(source.tiles.length,5);
        const custom = source.tiles.find(t=>t.current);
        assert.equal(custom.size,14);
        assert.equal(custom.bold,false);
        assert.match(custom.detail,/14 磅.*大纲级别 3/u);
        assert.equal(initial.blocks[4].runs[1].styleId,'ReadingEmphasis');
        names = await evaluate('('+ambiguousNames.toString()+')()');
        assert.deepEqual(names.calls.slice(0,3),['Normal','Heading1','local']);
        assert.deepEqual(Object.fromEntries(names.calls.map((id,n)=>[id,names.names[n]])),
          {Normal:'正文',Heading1:'标题 1',local:'标题 2',custom:'标题附记',duplicate:'标题 1 (duplicate)'});
        assert.deepEqual(names.active,['duplicate']);
        assert.match(names.details[names.calls.indexOf('duplicate')],/12 磅.*大纲级别 4/u);
        await shot(prefix+'-linked');
      }
      await clickGlyph(p(3),1);
      await select(p(3),p(3),0,3,true);
      const home = await active('Heading1');
      assert.deepEqual(home.tiles.map(t=>t.id),ids);
      assert.deepEqual(home.tiles.map(t=>t.label),labels);
      assert.deepEqual(home.tiles.map(t=>t.size),sizes);
      assert.ok(home.previous && !home.next);
      for (const [n,t] of home.tiles.entries()) {
        assert.equal(t.text,labels[n]);
        assert.equal(t.clipped,false);
        assert.equal(t.bold,n>0);
        assert.equal(t.italic,n===4);
        assert.ok(t.detail.includes(sizes[n]+' 磅'));
        assert.ok(t.detail.includes(n?'大纲级别 '+n:'正文文本'));
        const direct = initial.styleSheet.styles.find(s=>s.id===t.id).runFormat;
        const font = direct.eastAsiaFont || direct.fontFamily;
        if (font) assert.ok(t.family.includes(font));
        if (direct.color) {
          const rgb = direct.color.slice(1).match(/../gu).map(c=>parseInt(c,16));
          assert.equal(t.color,'rgb('+rgb.join(', ')+')');
        }
      }
      await shot(prefix+'-first');
      const history = (await status()).cursor;
      const sizesByWindow = [], returned = [], characters = [];
      const inspectWidth = async (width,count) => {
        await resizeTo(width);
        const state = await active('Normal');
        assert.equal(state.tiles.length,count,'window '+width+' / ribbon '+state.width);
        assert.deepEqual(state.tiles.map(t=>t.id),ids.slice(0,count));
        assert.equal(state.selection[0],bodyText);
        sizesByWindow.push({width,state});
        await shot('t098-01-'+width);
        return state;
      };
      const bodyText = '设备交接  接班后先核对站点';
      if (!index) {
        await clickGlyph(p(4),2);
        assert.equal(await select(p(4),p(4),0,14),bodyText);
        for (const [width,count] of [[1360,2],[1400,2],[1440,2],[1480,2],[1520,2],[1560,3],[1600,3],[1640,4],[1720,4],[1760,5],[1685,4]]) {
          await inspectWidth(width,count);
        }
      }
      const perPage = index ? 5 : 4;
      const first = index ? home : await active('Normal');
      const expected = initial.styleSheet.styles.filter(s=>!s.hidden && !s.locked && (
        s.type==='paragraph' ? !/^Heading[5-9]$/u.test(s.id) :
        s.type==='character' && (s.default || s.quickFormat) && !s.link)).map(s=>s.id);
      const flip = async (selector,selection) => {
        const prior = (await read()).tiles[0].id;
        await mouseClick(selector+':enabled');
        const state = await until(async()=>{
          const s = await read();
          return s.tiles[0].id!==prior && s;
        },'style page changes');
        assert.ok(state.tiles.every(t=>t.visible));
        if (selection) assert.deepEqual(state.selection,selection);
        return state;
      };
      pages.push(first);
      while (!pages.at(-1).next) {
        assert.ok(pages.length<Math.ceil(expected.length/perPage));
        const page = await flip(next,first.selection);
        assert.equal(page.previous,false);
        assert.equal(page.tiles.length,Math.min(perPage,expected.length-pages.length*perPage));
        assert.ok(page.tiles.every(t=>!t.current));
        if (!index) await shot('t100-01-next'+pages.length);
        pages.push(page);
      }
      assert.deepEqual(pages.flatMap(page=>page.tiles.map(t=>t.id)).sort(),expected.sort());
      if (!index) {
        assert.equal(pages.length,10);
        assert.deepEqual(pages.slice(-3).map(page=>page.tiles.map(t=>t.id)),[
          ['Emphasis','NoSpacing','ListParagraph','Quote'],
          ['IntenseQuote','SubtleEmphasis','IntenseEmphasis','SubtleReference'],
          ['IntenseReference','BookTitle','TOCHeading'],
        ]);
      } else {
        assert.ok(expected.includes('TransferNote') && expected.includes('FaultLoopA') && !expected.includes('ReadingEmphasis'));
        await shot('t100-final');
      }
      for (let i=pages.length-2;i>=0;i--) {
        const page = await flip(previous,first.selection);
        assert.equal(page.previous,i===0);
        assert.equal(page.next,false);
        assert.deepEqual(page.tiles.map(t=>[t.id,t.current]),pages[i].tiles.map(t=>[t.id,t.current]));
        returned.push(page);
        if (!index) await shot('t099-01-previous'+returned.length);
      }
      await active(index?'Heading1':'Normal');
      assert.equal((await status()).cursor,history);
      if (index) await shot('t099-return');
      if (!index) {
        await resizeTo(1760);
        await mouseClick(strip+' button[aria-label="样式图库"]');
        await observe('.word-style-gallery-more:enabled');
        await mouseClick('.word-style-gallery-more');
        for (let i=5;i<=9;i++) await observe('.word-style-gallery [data-word-paragraph-style="Heading'+i+'"]');
        await exit('.word-style-gallery');
        const locate = async id => {
          let direction = next;
          for (let n=0;n<=pages.length*2;n++) {
            const state = await read();
            if (state.tiles.some(t=>t.id===id)) return state.tiles.find(t=>t.id===id);
            if (state.next) direction = previous;
            await flip(direction);
          }
          assert.fail('missing character style '+id);
        };
        await select(p(4),p(5),1,3);
        assert.ok((await locate('Emphasis')).disabled);
        assert.equal((await status()).cursor,history);
        const character = async (i,length,id) => {
          const prior = (await word()).blocks[i];
          await clickGlyph(p(i),1);
          const selected = await select(p(i),p(i),0,length);
          const card = await locate(id);
          assert.ok(card.kind==='character' && !card.disabled);
          const beforeCursor = (await status()).cursor;
          await mouseClick(tile(id)+':enabled');
          const resets = id==='DefaultParagraphFont';
          const changed = w=>{
            const line = w.blocks[i];
            return line.text===prior.text && line.styleId===prior.styleId && (resets
              ? line.runs.every(r=>!r.styleId) : line.runs.filter(r=>r.styleId===id).map(r=>r.text).join('')===selected);
          };
          await until(async()=>changed(await word()),'applied '+id);
          await active(resets?'Normal':id);
          assert.equal((await status()).cursor,beforeCursor+1);
          assert.equal((await read()).selection[0],selected);
          const line = (await word()).blocks[i];
          if (i===4) {
            assert.ok(line.runs[0].directFormat.bold);
            assert.equal(!!line.runs[0].italic,!resets);
          }
          await shot(prefix+'-'+id);
          await roundtrip(w=>{assert.deepEqual(w.blocks[i].runs,prior.runs);return true},changed);
          characters.push({id,selected,paragraph:line.id,paragraphStyle:line.styleId,
            runs:line.runs.map(r=>({text:r.text,styleId:r.styleId,bold:r.bold,italic:r.italic}))});
        };
        await character(4,14,'Emphasis');
        await character(4,14,'DefaultParagraphFont');
        await character(1,6,'Strong');
      }
      const checkTarget = (block,n) => {
        assert.equal(block.styleId,ids[n]);
        assert.equal(block.outlineLevel ?? 9,levels[n]);
        assert.equal(block.text,initial.blocks[targets[n]].text);
        assert.equal(block.runs[0].fontSize,sizes[n]);
        assert.equal(!!block.runs[0].bold,n>0);
        assert.equal(!!block.runs[0].italic,n===4);
      };
      const paint = async (block,n) => {
        checkTarget(block,n);
        const view = await evaluate(`(()=>{
          const el = document.querySelector(${JSON.stringify(paragraph(block.id)+' .word-run')});
          const s = getComputedStyle(el);
          return {size:parseFloat(s.fontSize), family:s.fontFamily, color:s.color, italic:s.fontStyle==='italic', bold:Number(s.fontWeight)>=600};
        })()`);
        assert.ok(Math.abs(view.size*0.75-sizes[n])<0.1,JSON.stringify(view));
        assert.equal(view.bold,n>0);
        assert.equal(view.italic,n===4);
        if (block.runs[0].color) assert.equal(view.color,home.tiles[n].color);
        return view;
      };
      for (const [n,i] of targets.entries()) {
        const prior = (await word()).blocks[i];
        await clickGlyph(p(i),1);
        const selected = await select(p(i),p(i),0,3,true);
        const start = await active(prior.styleId ?? 'Normal');
        assert.equal(start.selection[0],selected);
        for (let left=pages.length; !(await read()).previous; left--) {
          assert.ok(left>0,'can return to the named headings');
          await mouseClick(previous+':enabled');
        }
        const cursorBefore = (await status()).cursor;
        await observe(tile(ids[n])+':enabled');
        await mouseClick(tile(ids[n]));
        const applied = w=>w.blocks[i].styleId===ids[n] && (w.blocks[i].outlineLevel??9)===levels[n];
        await until(async()=>applied(await word()),'apply '+ids[n]);
        assert.equal((await status()).cursor,cursorBefore+1);
        const state = await active(ids[n]);
        assert.deepEqual(state.selection,start.selection);
        if (n>=2) {
          await resizeTo(1360);
          const narrow = await active(ids[n]);
          assert.equal(narrow.tiles.length,2);
          assert.equal(narrow.previous,false);
          assert.deepEqual(narrow.selection,state.selection);
          await shot(prefix+'-'+ids[n]+'-narrow');
          await resizeTo(1760);
          const restored = await active(ids[n]);
          assert.deepEqual(restored.tiles.map(t=>t.id),ids);
          assert.equal(restored.previous,true);
          assert.deepEqual(restored.selection,state.selection);
          resizing.push({id:ids[n],narrow,restored});
        }
        await roundtrip(w=>w.blocks[i].styleId===prior.styleId && w.blocks[i].outlineLevel===prior.outlineLevel,applied);
        const block = (await word()).blocks[i], view = await paint(block,n);
        await active(ids[n]);
        steps.push({id:ids[n],paragraph:block.id,outline:block.outlineLevel??9,size:block.runs[0].fontSize,view});
        await shot(prefix+'-'+ids[n]);
      }
      const last = targets.at(-1), original = await word(), end = original.blocks[last];
      await clickGlyph(p(last),end.text.length);
      await select(p(last),p(last),end.text.length,end.text.length);
      await press('Enter','Enter',13);
      const following = w=>w.blocks.length===original.blocks.length+1 && w.blocks[last].text===end.text &&
        w.blocks[last+1].text==='' && (w.blocks[last+1].styleId??'Normal')==='Normal' && (w.blocks[last+1].outlineLevel??9)===9;
      await until(async()=>following(await word()),'new paragraph follows Heading4 nextStyle');
      const inserted = (await word()).blocks[last+1];
      await until(async()=>{ const at=await cursor(); return at?.id===inserted.id && at.offset===0 },'insert caret in next paragraph');
      await active('Normal');
      await roundtrip(w=>w.blocks.length===original.blocks.length,following);
      await shot(prefix+'-enter');
      await saveDocument();
      const saved = unzipSync(readFileSync(join(project,name)));
      assert.deepEqual(saved['word/styles.xml'],before['word/styles.xml']);
      const xml = strFromU8(saved['word/document.xml']);
      const paras = [...xml.matchAll(/<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>/gu)].map(m=>m[0]);
      for (const [n,i] of targets.entries()) assert.ok(paras[i].includes('w:pStyle w:val="'+ids[n]+'"'),paras[i].slice(0,120));
      await reopenSavedOffice(name,p(3));
      const reopened = await word();
      assert.ok(following(reopened));
      for (const [n,i] of targets.entries()) assert.deepEqual(await paint(reopened.blocks[i],n),steps[n].view);
      if (index) assert.deepEqual(reopened.blocks[4].runs,initial.blocks[4].runs);
      else {
        assert.match(xml,/<w:rStyle w:val="Strong"/u);
        assert.equal(reopened.blocks[1].runs.filter(r=>r.styleId==='Strong').map(r=>r.text).join(''),initial.blocks[1].text.slice(0,6));
        assert.equal(reopened.blocks[4].runs.some(r=>r.styleId==='Emphasis'),false);
      }
      await shot(prefix+'-reopened');
      record(prefix,name,{source,names,home,sizesByWindow,pages,returned,characters,resizing,steps,following:inserted.styleId});
    }
    assert.deepEqual(await clipboard.read(),{});
    passed('DOCX-T-098','DOCX-T-099','DOCX-T-100');
  } finally { await clipboard.dispose() }
}
