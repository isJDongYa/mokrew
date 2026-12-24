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
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { localDocxDriver } from './check-docx-visual-desktop.mjs';
import { installMemoryClipboard } from './docx-memory-clipboard.mjs';
import { useMacInput } from './check-pdf-ime-desktop.mjs';

export const t412Fixtures = ['docx-08-long-document-breaks.docx','docx-15-paragraph-pagination.docx'];
const paper = '.document-body .office-page[data-document-page]';
const ribbon = '.document-ribbon:not([hidden])';
const hash = file => createHash('sha256').update(readFileSync(file)).digest('hex');
const clean = w => w.blocks.map(b => [b.id,b.styleId,b.text]);
const margin = w => w.sections[0].pageLayout.margins.bottom;
const text = (w,id) => w.blocks.find(b=>b.id===id)?.text;
const formatted = (w,id) => w.blocks.find(b=>b.id===id).runs.map(r=>({
  text:r.text,styleId:r.styleId,bold:!!r.bold,italic:!!r.italic,fontSize:r.fontSize,color:r.color,
}));

function atBottom(paper) {
  for (const page of document.querySelectorAll(paper)) {
    const index = Number(page.dataset.documentPage);
    const box = page.getBoundingClientRect();
    const height = parseFloat(page.style.minBlockSize)*.75;
    if (height<500 && index===1) continue;
    const items = [...page.querySelectorAll('p[data-paragraph]')].filter(p=>
      !p.closest('header,footer,td,[hidden]') && p.offsetHeight && p.textContent.length>=12 && !p.dataset.wordFragmentStart);
    const p = items.at(-1);
    if (!p) continue;
    const top = (p.getBoundingClientRect().top-box.top)*height/box.height;
    if (top < height*.6) continue;
    return {id:p.dataset.paragraph,page:index,height,top,cm:Number(((height-top+6)*2.54/72).toFixed(2))};
  }
}

export function where() {
  const viewport = document.querySelector('.document-body'), area = viewport.getBoundingClientRect();
  const selection = getSelection();
  const focus = selection.focusNode;
  const p = (focus instanceof Element ? focus : focus?.parentElement)?.closest('p[data-paragraph]');
  if (!p || !selection.isCollapsed) return;
  const page = p.closest('[data-document-page]');
  const prefix = new Range();
  prefix.selectNodeContents(p);
  prefix.setEnd(focus,selection.focusOffset);
  const range = selection.getRangeAt(0).getBoundingClientRect();
  const frame = page.getBoundingClientRect();
  return {
    id:p.dataset.paragraph, offset:Number(p.dataset.wordFragmentStart||0)+prefix.toString().length,
    page:Number(page.dataset.documentPage), x:range.x,y:range.y, height:range.height,
    top:area.top, bottom:area.bottom, scrollTop:viewport.scrollTop,
    visible:range.height>0 && range.top>=area.top-1 && range.bottom<=area.bottom+1 &&
      range.left>=area.left && range.right<=area.right && range.top>=frame.top && range.bottom<=frame.bottom,
    active:viewport.contains(document.activeElement), text:p.textContent, direction:selection.direction,
  };
}

function listen() {
  const events = [];
  const types = ['compositionstart','compositionupdate','compositionend','beforeinput','input'];
  const listener = e => events.push({type:e.type,data:e.data,trusted:e.isTrusted,inputType:e.inputType});
  for (const type of types) document.addEventListener(type,listener,true);
  window.stopT412 = () => {
    for (const type of types) document.removeEventListener(type,listener,true);
    delete window.stopT412;
    return events;
  };
  return true;
}

export async function checkDocxT412(context) {
  const { resize, shot, evaluate, call, passed, until, mediaFixture, project, saveDocument, reopenSavedOffice, mouseClick, toggleMax } = context;
  const clipboard = await installMemoryClipboard(context);
  try {
    const { scenario, word, clickGlyph, line, status, observe, fill, submit, history, record, typing } = localDocxDriver(context);
    const click = async selector => { await observe(selector); await mouseClick(selector) };
    const state = () => evaluate('('+where.toString()+')()');
    const idle = () => evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
    const helper=process.env.MOKREW_TEST_DESKTOP_VISIBLE==='1' && process.env.MOKREW_DOCX_MACOS_IME_HELPER;
    if(helper)await call('Emulation.clearDeviceMetricsOverride');
    else await resize(1510,800);
    for (const name of t412Fixtures) {
      const key = 't412-' + name.slice(5,7);
      const source = join(mediaFixture,'__echoink_document_fixtures__','docx',name);
      const digest = hash(source);
      assert.equal(hash(join(project,name)),digest);
      await scenario(name);
      const initial = await word(), start = await status();
      const target = await evaluate('('+atBottom.toString()+')('+JSON.stringify(paper)+')');
      assert.ok(target);
      const { id, page, cm } = target;
      const original = text(initial,id);
      const offset = original.startsWith('INTAKE') ? 6 : 4;
      const p = line(id.split(':').at(-1));
      await clickGlyph(p,offset);
      await click(ribbon+' [data-office-tab=layout]');
      const startPosition = await state();
      assert.equal(startPosition?.id,id);
      assert.equal(startPosition.offset,offset);
      await evaluate('document.querySelector(".document-body").scrollBy(0,'+ (startPosition.y-startPosition.bottom+44) +')');
      await idle();
      const before = await state();
      assert.equal(before.page,page);
      assert.ok(before.visible);
      await shot(key+'-bottom');
      await click(ribbon+' .word-settings-launcher[aria-label="页面设置"]:enabled');
      await fill('bottom',cm);
      await submit();
      const moved = await word();
      const expectedMargin = Math.round(Math.round(cm*72/2.54*20)/2)/10;
      assert.equal(margin(moved),expectedMargin);
      assert.deepEqual(clean(moved),clean(initial));
      const check = async (stage,at) => {
        await idle();
        const row = await state();
        await shot(key+'-'+stage);
        assert.equal(row?.id,id,stage);
        assert.equal(row.offset,at,stage);
        assert.equal(row.page,page+1,stage);
        assert.ok(row.visible && row.active, stage+' caret in editable paper');
        assert.ok(row.scrollTop>before.scrollTop,stage+' follows reflow');
        return row;
      };
      const landed = await check('reflow',offset);
      await evaluate('('+listen.toString()+')()');
      const marked = helper?'中文':'复查';
      let composing='fucha',phonetic,choice;
      const inserted = value=>original.slice(0,offset)+value+original.slice(offset);
      const composition = async value => {
        await call('Input.imeSetComposition',{text:value,selectionStart:value.length,selectionEnd:value.length});
        const row = await check('marked-'+value.length,offset+value.length);
        assert.equal(row.text,inserted(value));
        assert.ok(Math.abs(row.y-landed.y)<2);
        assert.equal((await status()).cursor,start.cursor+1);
        assert.equal(text(await word(),id),original);
        return row;
      };
      if(helper){
        await call('Page.bringToFront');
        await useMacInput(helper,context.desktopPid,async send=>{
          await send('compose');
          composing=await until(async()=>/zhong ?wen/iu.exec((await state())?.text)?.[0],'macOS draws Pinyin after reflow');
          phonetic=await check('native-marked',offset+composing.length);
          assert.equal(phonetic.text,inserted(composing));
          assert.ok(Math.abs(phonetic.y-landed.y)<2);
          assert.equal((await status()).cursor,start.cursor+1);
          assert.equal(text(await word(),id),original);
          const windows=JSON.parse(await send('geometry'));
          const main=windows.filter(w=>w.target).sort((a,b)=>b.bounds.Width*b.bounds.Height-a.bounds.Width*a.bounds.Height)[0];
          const x=main.bounds.X+landed.x,y=main.bounds.Y+landed.y+await evaluate('outerHeight-innerHeight');
          const candidate=windows.find(w=>w!==main&&w.bounds.Width>100&&w.bounds.Height>10&&w.bounds.Height<200
            &&w.bounds.X<=x+phonetic.x-landed.x+32 && w.bounds.X+w.bounds.Width>=x-32
            &&Math.min(Math.abs(w.bounds.Y-y-landed.height),Math.abs(w.bounds.Y+w.bounds.Height-y))<=48);
          assert.ok(candidate,JSON.stringify({x,y,windows}));
          choice={candidate,windows,x,y};
          await send('confirmFirst');
        });
      }else{
        phonetic=await composition(composing);
        choice=await composition(marked);
        await typing(marked);
      }
      await until(async()=> (await status()).cursor===start.cursor+2, 'one committed composition');
      const events = await evaluate('window.stopT412()');
      assert.equal(events.filter(e=>e.type==='compositionstart'&&e.trusted).length,1);
      // macOS Chromium can mark the final compositionend untrusted even after trusted updates.
      assert.deepEqual(events.filter(e=>e.type==='compositionend').map(e=>e.data),[marked]);
      for (const data of [composing,marked]) assert.ok(events.some(e=>e.trusted && e.type==='compositionupdate' && e.data===data));
      assert.ok(events.some(e=>e.type==='input'&&e.trusted&&e.inputType==='insertCompositionText'&&e.data===marked));
      const finalText = inserted(marked), committed = await word();
      const runs = formatted(initial,id);
      assert.ok(runs[0].text.length>offset);
      runs[0].text = runs[0].text.slice(0,offset)+marked+runs[0].text.slice(offset);
      assert.deepEqual(formatted(committed,id),runs);
      assert.equal(text(committed,id),finalText);
      const final = await check('commit',offset+marked.length);
      assert.equal(final.text,finalText);
      const historyStep = async (action,count,expected) => {
        await history(action);
        await until(async()=> (await status()).cursor===start.cursor+count,action+' '+count);
        const current = await word();
        assert.deepEqual(clean(current),clean(expected));
        assert.deepEqual(current.sections,expected.sections);
        assert.deepEqual(formatted(current,id),formatted(expected,id));
        // The service may publish the revision while the previous page is
        // still mounted. Check the caret only on the newly painted text.
        await until(()=>evaluate('document.querySelector('+JSON.stringify(p)+')?.textContent==='+JSON.stringify(text(expected,id))),
          'paper reflects the history revision '+count);
      };
      await historyStep('撤销',1,moved);
      await historyStep('撤销',0,initial);
      await historyStep('重做',1,moved);
      await historyStep('重做',2,committed);
      const redone = await check('redo',offset+marked.length);
      await saveDocument();
      await reopenSavedOffice(name,p);
      const saved = await word();
      assert.deepEqual(clean(saved),clean(committed));
      assert.deepEqual(saved.sections,committed.sections);
      assert.deepEqual(formatted(saved,id),runs);
      const reopened = await evaluate('(()=>{const p=document.querySelector('+JSON.stringify(p)+');p.scrollIntoView({block:"center"});return {text:p.textContent,page:Number(p.closest("[data-document-page]").dataset.documentPage)}})()');
      assert.deepEqual(reopened,{text:finalText,page:page+1});
      await shot(key+'-reopened');
      assert.equal(hash(source),digest);
      record(key,name,{name,digest,target,before,landed,phonetic,choice,events,final,redone,reopened,runs,
        input:helper?'macOS Pinyin':'CDP Input.imeSetComposition',systemCandidateWindow:helper?choice.candidate:'未验证'});
      await toggleMax(false);
    }
    assert.deepEqual(await clipboard.read(),{});
    passed(helper?'UI-T412':'DOCX-T-412-reflow-CDP');
  } finally { await clipboard.dispose() }
}
