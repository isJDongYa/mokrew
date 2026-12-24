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
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {book,open,q,ribbon,sha} from './check-docx-story-paper-desktop.mjs';
import {runNativeMenu} from './check-docx-menu-pages-desktop.mjs';
import {installMemoryClipboard} from './docx-memory-clipboard.mjs';

export {book};
const paper='.document-body .office-page[data-document-page]';
const white='rgb(255, 255, 255)',warm='rgb(245, 235, 207)';
const print='dialog.word-print-preview[open]';
const printed=print+' .word-print-sheets .word-print-paper[data-word-print-page]';
const setting='文字偏好设置…';
const dialog='dialog.word-settings[open][aria-label="文字偏好设置"]';
const control=key=>dialog+' [name="'+key+'"]';
const menu='.word-file-commands [role=menuitem][aria-label="'+setting+'"]';

async function session(c,key){
  const t=await open(c,book[0],key),{d}=t;
  const status=await d.status(),file=join(c.project,book[0]);
  const shot=stage=>c.shot(key+'-'+stage);
  const clean=async(stage,reopened=false)=>{
    const current=await d.status(),disk=sha(readFileSync(file)),w=await d.word();
    t.log(stage,{id:current.id,revision:current.revision,cursor:current.cursor,dirty:current.dirty,disk});
    assert.equal(current.dirty,false);
    if(!reopened)for(const field of ['id','revision','cursor'])assert.equal(current[field],status[field]);
    assert.equal(disk,t.report.initial);
    if(reopened)assert.notEqual(current.id,status.id);
    assert.deepEqual(w.blocks,t.word.blocks);
    assert.deepEqual(w.sections,t.word.sections);
    assert.deepEqual(w.settings,t.word.settings);
  };
  return {...t,shot,clean};
}

function colors(scope){
  const pages=[...document.querySelectorAll(scope)];
  const table=pages.flatMap(n=>[...n.querySelectorAll('table td')]);
  const appearance=n=>[getComputedStyle(n).backgroundColor,getComputedStyle(n).color];
  const bar=document.querySelector('.document-ribbon:not([hidden])');
  return {paper:pages.map(p=>getComputedStyle(p).backgroundColor),
    ink:pages.map(p=>getComputedStyle(p.querySelector('p[data-paragraph]')).color),
    cells:table.map(appearance),ribbon:appearance(bar),
    mode:document.querySelector('.office-workspace').dataset.wordPaperTone,
    checked:bar.querySelector('button[aria-label="护眼模式"]')?.ariaPressed,
    status:document.querySelector('.word-status-tools [data-word-view=tone]')?.ariaPressed};
}

export async function nativeViewTone(c){
  const key='nativeViewTone';
  await runNativeMenu(c,key,async(press,rows)=>{
    const t=await session(c,key),{d}=t;
    await d.clickGlyph(d.line('E0000015'),2);
    await t.click(ribbon+' [data-office-tab=view]');
    const observe=async(label,on,preview=false)=>{
      const scope=preview?printed:paper;
      await d.observe(scope+' td');await t.idle();
      const state=await c.evaluate('('+colors+')('+q(scope)+')');
      t.log(label,{state});
      assert.equal(state.paper.length,6);
      assert.ok(state.paper.every(color=>color===(on&&!preview?warm:white)));
      assert.equal(state.mode,on?'warm':'original');
      assert.equal(state.checked,String(on));
      assert.equal(state.status,String(on));
      assert.ok(state.cells.some(([bg])=>bg==='rgb(211, 223, 238)'));
      if(preview){
        await c.evaluate('document.querySelector('+q(printed+' td')+').scrollIntoView({block:"center"})');
        await t.idle();
      }
      await t.shot(label);await t.clean(label+' document');
      return state;
    };
    const toggle=async enabled=>{
      await press('视图','护眼模式',{'护眼模式':!enabled});
      await c.until(()=>rows('视图').some(r=>r.route[1]==='护眼模式'&&r.checked===enabled),'native paper tint state');
    };
    const base=await observe('white',false);
    await toggle(true);
    const active=await observe('warm',true);
    for(const key of ['cells','ribbon','ink'])assert.deepEqual(active[key],base[key]);
    await t.click('.office-file-menu');await t.click('[role=menuitem][aria-label="打印预览"]');
    await d.observe(printed);
    const opt=print+' [data-word-print-option=background]';
    for(const on of [false,true]){
      if(await c.evaluate('document.querySelector('+q(opt)+').checked')!==on)await t.click(opt);
      const snapshot=await observe('print-'+on,true,true);
      assert.deepEqual(snapshot.cells,base.cells);
      assert.deepEqual(snapshot.ink,base.ink);
    }
    await d.press('Escape','Escape',27);
    await c.until(()=>c.evaluate('!document.querySelector('+q(print)+')'),'dismiss print preview');
    await toggle(false);
    assert.deepEqual(await observe('restored',false),base);
    c.passed('UI-N045');
  });
}

function draft(selector){
  const form=document.querySelector(selector);
  const sample=form.querySelector('.word-preference-sheet');
  return {pages:[...form.querySelectorAll('[role=tab]')].map(n=>n.ariaLabel),
    active:form.querySelector('[role=tab][aria-selected=true]').ariaLabel,
    warm:form.querySelector('[name=warm]').checked,paste:form.querySelector('[name=paste]').value,
    choices:[...form.querySelector('[name=paste]').options].map(o=>o.value),scope:form.querySelector('.muted').textContent,
    tint:getComputedStyle(sample).backgroundColor,bold:!!sample.querySelector('strong'),color:getComputedStyle(sample.firstElementChild).color};
}
async function preferences(c,t,press){
  const {d}=t,title=d.line('E0000000');
  const read=async(label,tint,paste)=>{
    await d.observe(dialog+' .word-preference-sheet');await t.idle();
    const state=await c.evaluate('('+draft+')('+q(dialog)+')');
    t.log(label,{state});
    assert.deepEqual(state.pages,['显示','编辑']);
    assert.deepEqual(state.choices,['source','destination','plain']);
    assert.match(state.scope,/本机/u);assert.match(state.scope,/不影响打印/u);
    assert.equal(state.warm,tint);assert.equal(state.tint,tint?warm:white);
    assert.equal(state.paste,paste);
    assert.equal(state.bold,paste!=='plain');
    await t.shot(label);
    return state;
  };
  const fileMenu=ribbon+' .office-file-menu';
  let launches=0;
  const launch=async()=>{
    if(press)await press('文件',setting);
    else{
      await t.click(fileMenu);await d.observe(menu);
      const last=await c.evaluate('('+function(selector){
        const n=document.querySelector(selector);
        n.scrollIntoView({block:'nearest'});
        return {last:n.closest('.word-file-row')===n.closest('.word-file-commands').lastElementChild,
          icon:n.querySelector('.icon').style.getPropertyValue('--icon')};
      }+')('+q(menu)+')');
      assert.ok(last.last);assert.match(last.icon,/settings\.svg/u);
      await t.idle();await t.shot('menu-'+ ++launches);await t.click(menu);
    }
    await d.observe(dialog);
  };
  const dismiss=async(accept=false)=>{
    if(accept)await t.click(dialog+' button[type=submit]');
    else if(press)await d.press('Escape','Escape',27);
    else await t.click(dialog+' button[aria-label="取消"]');
    await c.until(()=>c.evaluate('!document.querySelector('+q(dialog)+')'),'preferences dismissed');
    await t.idle();
  };
  const edit=()=>t.click(dialog+' [role=tab][aria-label="编辑"]');
  const paperState=()=>c.evaluate('Array.from(document.querySelectorAll('+q(paper)+'),p=>getComputedStyle(p).backgroundColor)');
  await d.clickGlyph(title,3);await t.idle();
  const first=await d.cursor(),sheets=await paperState();
  assert.equal(first?.offset,3);assert.equal(first.id,t.word.blocks[0].id);
  assert.deepEqual(sheets,Array(6).fill(white));
  const intact=async label=>{
    await t.clean(label);assert.deepEqual(await paperState(),sheets);
    assert.deepEqual(await d.cursor(),first);
  };
  if(press){
    await press('文件','页面设置…');
    const page='dialog.word-settings[open][aria-label="页面设置"]';
    await d.observe(page+' [name=scope]');
    const scope=await c.evaluate('document.querySelector('+q(page+' [name=scope]')+').value');
    t.log('document scope',{scope});assert.equal(scope,'all');
    await t.shot('document-settings');await t.click(page+' button[aria-label="取消"]');
    await c.until(()=>c.evaluate('!document.querySelector('+q(page)+')'),'document settings dismissed');
    await intact('page setup unchanged');
  }
  await launch();
  const initial=await read('initial',false,'source');
  assert.equal(initial.active,'显示');
  await t.click(control('warm'));await read('tint',true,'source');
  await edit();await d.fill('paste','plain');
  const plain=await read('plain',true,'plain');
  assert.equal(plain.active,'编辑');assert.notEqual(plain.color,initial.color);
  await dismiss();await intact('cancelled');
  await launch();
  assert.deepEqual(await read('again',false,'source'),initial);
  if(press){
    await dismiss();await intact('native return');
    c.passed('UI-N027');return;
  }
  await t.click(control('warm'));await edit();await d.fill('paste','destination');
  const destination=await read('destination',true,'destination');
  assert.notEqual(destination.color,initial.color);
  await dismiss(true);await intact('preference saved');

  // The display default affects new sessions. The existing paste menu
  // must reflect the same setting without touching the system clipboard.
  const clipboard=await installMemoryClipboard(c);
  try{
    await clipboard.write({'text/plain':'Sample','text/html':'<b>Sample</b>'});
    await t.click(ribbon+' [data-office-tab=home]');
    await t.click(ribbon+' button[aria-label="粘贴选项"]');
    const items='.overlay-layer [role=menu] ';
    await t.click(items+'button[aria-label="设置默认粘贴…"]');
    const selected=items+'[role=menuitemradio][aria-checked=true]';
    await d.observe(selected);
    const mode=await c.evaluate('document.querySelector('+q(selected)+').ariaLabel');
    assert.equal(mode,'匹配目标格式');t.log('paste menu',{mode});await t.shot('paste-menu');
    await d.press('Escape','Escape',27);await t.idle();
  }finally{await clipboard.dispose()}
  const reopen=async color=>{
    await c.reopenSavedOffice(book[0],paper);
    await c.until(async()=>(await paperState()).filter(s=>s===color).length===6,'new session paper preference');
    await t.clean('reopened '+color,true);await t.idle();
  };
  await reopen(warm);await t.shot('new-document');
  await t.click('button.document-mode[aria-label="编辑"]');
  // The reader already has the title and a hidden ribbon while edit mode loads.
  await d.observe(fileMenu);await d.observe(title);await d.clickGlyph(title,3);
  assert.deepEqual(await d.cursor(),first);
  await launch();await read('saved-defaults',true,'destination');
  await t.click(control('warm'));await edit();await d.fill('paste','source');
  await dismiss(true);
  assert.deepEqual(await paperState(),Array(6).fill(warm));
  await reopen(white);await t.shot('original-defaults');
  c.passed('UI-F067');
}
export const wordPreferences=async c=>preferences(c,await session(c,'wordPreferences'));
export const nativeFilePreferences=c=>runNativeMenu(c,'nativeFilePreferences',
  async press=>preferences(c,await session(c,'nativeFilePreferences'),press));
