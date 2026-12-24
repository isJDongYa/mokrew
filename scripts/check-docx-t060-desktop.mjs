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
import { readFileSync, copyFileSync } from 'node:fs';
import { join } from 'node:path';
import { localDocxDriver } from './check-docx-visual-desktop.mjs';
import { installMemoryClipboard } from './docx-memory-clipboard.mjs';

export const t060Fixtures = ['docx-19-operating-procedures-numbering.docx'];
const [name] = t060Fixtures;
const ribbon = '.document-ribbon:not([hidden])';
const button = label => ' button[aria-label="'+label+'"]';
const action = label => ribbon+button(label);
const menu = '.overlay-layer .word-numbering-menu';
const dialog = 'dialog.word-settings[open]';
const p = b => '.document-body .office-page p[data-paragraph="'+b.id+'"]';
const markers = w => w.blocks.slice(24,w.blocks.findIndex(b=>b.text?.startsWith('The signed checklist')));
const shape = b => ({
  text:b.text, kind:b.listType, id:b.numberingId, level:b.numberingLevel, label:b.listMarker?.text,
  font:b.listMarker?.textStyle?.fontFamily, left:b.paragraphFormat?.leftIndent,
  first:b.paragraphFormat?.firstLineIndent, hanging:b.paragraphFormat?.hangingIndent,
  runs:b.runs.map(({text,fontFamily,fontSize,bold,italic})=>({text,fontFamily,fontSize,bold,italic})),
});
const state = w => markers(w).map(shape);
const hash = file => createHash('sha256').update(readFileSync(file)).digest('hex');
const show = labels => labels.map(v=>v??null);
function paper(ids) {
  return ids.map(id=>{
    const para=document.querySelector('.document-body .office-page p[data-paragraph="'+id+'"]');
    if (!para) return;
    const mark=para.querySelector('.word-list-marker');
    return {text:para.textContent,label:mark?.dataset.listMarker??null,visible:!!mark?.getClientRects().length,
      font:mark?.style.fontFamily??'',left:para.style.marginLeft,indent:para.style.textIndent,
      before:mark ? getComputedStyle(mark,'::before').content : ''};
  });
}

function moveEdge(selector) {
  const p=document.querySelector(selector),view=p.closest('.document-body');
  const marker=p.querySelector('.word-list-marker');
  const from=view.scrollLeft;
  const to=from+marker.getBoundingClientRect().left-view.getBoundingClientRect().left-8;
  view.scrollLeft=to;
  return {from,to,actual:view.scrollLeft};
}

function markerTarget(selector) {
  const p=document.querySelector(selector),view=p?.closest('.document-body');
  const mark=p?.querySelector('.word-list-marker'),handle=document.querySelector('.word-paragraph-grip:not([hidden])');
  const dock={width:innerWidth,height:innerHeight,zoom:document.querySelector('.word-zoom-controls input[data-zoom]')?.value,
    clientWidth:view?.clientWidth,clientHeight:view?.clientHeight,scrollWidth:view?.scrollWidth,left:view?.scrollLeft,top:view?.scrollTop};
  if(!mark || !handle) return {dock,hit:false,markPresent:!!mark,handlePresent:!!handle};
  const frame=view.getBoundingClientRect();
  const hit=node=>{
    const r=node.getBoundingClientRect();
    const el=document.elementFromPoint(r.left+r.width/2,r.top+r.height/2);
    return node.contains(el) ? 'ok' : el ? el.tagName+'.'+[...el.classList].join('.') : 'outside';
  };
  const edges=node=>{
    const r=node.getBoundingClientRect();
    return {left:r.left-frame.left,right:r.right-frame.left,top:r.top-frame.top,bottom:r.bottom-frame.top};
  };
  const marker=edges(mark),grip=edges(handle);
  const bounds=handle.getBoundingClientRect(), range=new Range();
  range.selectNodeContents(p);
  const clear=![...range.getClientRects()].some(r=>r.left<bounds.right && r.right>bounds.left && r.top<bounds.bottom && r.bottom>bounds.top);
  const markerHit=hit(mark),gripHit=hit(handle);
  return {dock,markerHit,gripHit,hit:markerHit==='ok' && gripHit==='ok',marker,grip,
    clear:clear && grip.left>=0 && grip.right<=view.clientWidth && grip.top>=0 && grip.bottom<=view.clientHeight};
}

export async function checkDocxT060(context) {
  const { resize, mouseClick, evaluate, ui, shot, until, saveDocument, reopenSavedOffice, toggleMax,
    project, mediaFixture, savedChecklistSamples, passed } = context;
  const { scenario, word, clickGlyph, observe, status, cursor, select, press, typing, roundtrip,
    record, fill, submit } = localDocxDriver(context);
  const clipboard = await installMemoryClipboard(context);
  const source=join(mediaFixture,'__echoink_document_fixtures__','docx',name);
  const digest=hash(source);
  const click=async selector=>{await observe(selector);await mouseClick(selector)};
  const home=()=>click(ribbon+' [data-office-tab=home]');
  const choose=title=>click(menu+button(title));
  const enter=()=>press('Enter','Enter',13);
  const exit=async selector=>{
    await press('Escape','Escape',27);
    await until(()=>evaluate('!'+ui(selector)),'dismiss '+selector);
  };
  const rows=async (count=3)=>{
    const blocks=markers(await word()), first=p(blocks[0]), last=p(blocks[count-1]);
    await clickGlyph(first,2);
    const selection=await select(first,last,0,5,true);
    assert.ok(selection.includes(blocks[1].text));
  };
  const caret=async (index, start)=>{
    const b=markers(await word())[index], at=start??b.text.length;
    await clickGlyph(p(b),Math.min(b.text.length,2));
    await select(p(b),p(b),at,at);
    await until(async()=>{const c=await cursor();return c?.id===b.id && c.offset===at},'caret '+b.id+' '+at);
  };
  const evidence=[];
  const display=(blocks)=>evaluate('('+paper.toString()+')('+JSON.stringify(blocks.map(b=>b.id))+')');
  const labels=async(expected)=>{
    const model=await word(),group=markers(model);
    assert.deepEqual(show(group.map(b=>b.listMarker?.text)),expected);
    const list=group.filter(b=>b.listMarker);
    if (list.length) {
      assert.ok(list[0].numberingId && list.every(b=>b.numberingId===list[0].numberingId));
    }
    const painted=await until(async()=>{
      const actual=await display(group);
      return actual.every((r,i)=>r && r.text===group[i].text && r.label===expected[i]) && actual;
    },'render '+JSON.stringify(expected));
    painted.forEach((r,i)=>{
      const s=shape(group[i]);
      assert.equal(r.visible,!!s.label);
      if (s.label) {
        assert.equal(JSON.parse(r.before),s.label);
        if (s.font) assert.ok(r.font.includes(s.font),JSON.stringify(r));
        assert.equal(r.left,s.left+'pt');
        assert.equal(r.indent,-s.hanging+'pt');
      }
    });
    return painted;
  };
  const change=async(key,apply,expected)=>{
    const before=state(await word()), n=(await status()).cursor;
    await apply();
    await until(async()=>(await status()).cursor===n+1,key+' single AST command');
    const after=state(await word());
    const rendered=await labels(expected);
    assert.notDeepEqual(before,after,key);
    await shot(key);
    const same=(w,s)=>JSON.stringify(state(w))===JSON.stringify(s);
    await roundtrip(w=>same(w,before),w=>same(w,after));
    assert.deepEqual(await labels(expected),rendered);
    evidence.push({key,before,after,rendered});
    return after;
  };
  const checkMarker=async (key,narrow=false)=>{
    const block=markers(await word())[0],target=p(block);
    const probe='('+markerTarget.toString()+')('+JSON.stringify(target)+')';
    const measure=()=>evaluate('new Promise(resolve=>requestAnimationFrame(()=>resolve('+probe+')))');
    const samples=[];
    let scroll;
    const narrowReady=v=>v.dock.width===700 && v.dock.height===900 && v.dock.zoom==='100%' &&
      v.dock.clientWidth<700 && v.dock.scrollWidth>v.dock.clientWidth && v.marker &&
      Math.abs(v.marker.right-v.marker.left-24)<.5;
    const positioned=v=>v.clear && v.gripHit==='ok' && v.marker.top<v.grip.bottom && v.grip.top<v.marker.bottom;
    const aligned=v=>positioned(v) && v.hit && (!narrow || narrowReady(v) && v.marker.left>=0 &&
      v.marker.left<24 && v.grip.left>v.marker.right);
    // ResizeObserver and scroll both schedule the grip for a later animation frame.
    // Wait for the same geometry twice before moving the viewport or accepting a hit.
    const settle=async (stage,accept)=>{
      let previous;
      return until(async()=>{
        const value=await measure();
        const same=previous && JSON.stringify(previous)===JSON.stringify(value);
        if(!same) samples.push({stage,value});
        previous=value;
        return same && accept(value) && value;
      },key+' '+stage);
    };
    try {
      await clickGlyph(target,4);
      if (narrow) {
        await click('.word-zoom-controls button[aria-label="原始大小"]');
        await resize(700,900);
        await settle('narrow dock at 100%',narrowReady);
        await clickGlyph(target,4);
        await until(async()=>{const c=await cursor();return c?.id===block.id && c.offset===4},key+' target after resize');
        // clickGlyph scrolls the paragraph into view. Its hanging marker may still be
        // outside the Dock, so settle that scroll before placing the marker at 8 px.
        await settle('caret and grip after scrollIntoView',v=>narrowReady(v) && positioned(v));
        scroll=await evaluate('('+moveEdge.toString()+')('+JSON.stringify(target)+')');
      }
      const before=await settle('marker and grip accessible',aligned);
      await shot(key);
      const stable=await measure();
      assert.ok(aligned(stable),JSON.stringify(stable));
      assert.deepEqual(stable,before,'grip and marker remain stationary through capture');
      await click(target+' .word-list-marker');
      await until(async()=>{const c=await cursor();return c?.id===block.id && c.offset===0},key+' marker puts caret at start');
      evidence.push({key,...stable,scroll,samples});
      if(narrow) await resize(1860,1002);
    } catch(error) {
      const diagnostic={key,target,scroll,samples,caret:await cursor().catch(()=>null)};
      record(key+'-failure',undefined,diagnostic);
      await shot(key+'-failure').catch(()=>{});
      throw new Error(error.message+' '+JSON.stringify({...diagnostic,samples:samples.slice(-3)}),{cause:error});
    }
  };
  const reopen=async key=>{
    const original=await word(),before=state(original);
    await saveDocument();
    if(savedChecklistSamples)copyFileSync(join(project,name),join(savedChecklistSamples,key+'.docx'));
    await reopenSavedOffice(name,'.office-page');
    const reopened=await word();
    assert.deepEqual(state(reopened),before);
    assert.deepEqual(reopened.blocks.slice(0,21).map(shape),original.blocks.slice(0,21).map(shape));
    await click('button.document-mode[aria-label="编辑"]');
    await home();
    await labels(show(before.map(b=>b.label)));
    await clickGlyph(p(markers(reopened)[0]),1);
    await shot(key+'-reopened');
    assert.equal(hash(source),digest);
    record(key,name,{name,digest,reopened:before,edits:evidence.splice(0)});
  };
  const open=async (title,count=3)=>{
    await rows(count);
    await click(action(title+'选项'));
    await observe(menu);
    await until(()=>evaluate('getComputedStyle('+ui(menu)+').opacity==="1"'),'fully visible '+title);
    await observe(action(title+'选项')+'[aria-expanded=true]');
  };
  const sample=title=>evaluate('Array.from('+ui(menu+button(title))+'.querySelectorAll(".word-numbering-preview"),n=>n.textContent)');
  try {
    await resize(1860,1002);
    await scenario(name);
    await home();
    assert.equal(hash(join(project,name)),digest);
    const original=await word(),initial=markers(original);
    const outside=original.blocks[27];
    const outsideView=await display([outside]);
    assert.deepEqual(initial.map(b=>b.paragraphFormat.leftIndent),[7,undefined,undefined]);
    const bullets=['•','•','•'],none=[null,null,null];
    const run=async(title,count)=>{await rows(count);await click(action(title))};
    const dots=await change('t060-on',()=>run('项目符号'),bullets);
    assert.deepEqual(dots.map(b=>[b.left,b.first,b.hanging,b.font]),[[7,undefined,18,'Symbol'],[36,undefined,18,'Symbol'],[36,undefined,18,'Symbol']]);
    assert.deepEqual(await display([outside]),outsideView);
    await checkMarker('t060-marker');
    await checkMarker('t060-edge',true);
    await rows();
    await observe(action('项目符号')+'[aria-pressed=true]');
    const plain=await change('t060-off',()=>click(action('项目符号')),none);
    assert.deepEqual(plain,state(original));
    assert.deepEqual(await display([outside]),outsideView);
    await change('t060-again',()=>run('项目符号'),bullets);
    await caret(2);
    await change('t060-empty',enter,[...bullets,'•']);
    const blank=markers(await word())[3];
    assert.equal(blank.text,'');
    await until(async()=>(await cursor())?.id===blank.id,'empty list caret after redo');
    const demoted=await change('t060-nested',()=>press('Tab','Tab',9),[...bullets,'o']);
    assert.equal(demoted[3].level,1);
    const raised=await change('t060-promote',enter,[...bullets,'•']);
    assert.equal(raised[3].level,0);
    await until(async()=>(await cursor())?.id===blank.id,'same empty item after promoting');
    const trailing=[...bullets,null];
    await change('t060-exit',enter,trailing);
    assert.equal(markers(await word())[3].text,'');
    assert.deepEqual(await display([outside]),outsideView);
    await reopen('t060');
    passed('DOCX-T-060');

    const square=['▪','▪','▪',null];
    const current=()=>evaluate(ui(menu+' .word-list-current span')+'.textContent');
    await open('项目符号');
    assert.equal(await current(),'•');
    await observe(menu+button('项目符号')+'[aria-checked=true]');
    assert.deepEqual(await sample('方形项目符号'),square.slice(0,3));
    const snapshot=(await status()).cursor;
    await shot('t061-library');
    await press('ArrowRight','ArrowRight',39);
    await observe(menu+button('方形项目符号')+':focus');
    await exit(menu);
    assert.equal((await status()).cursor,snapshot);
    await open('项目符号');
    const squares=await change('t061-square',()=>choose('方形项目符号'),square);
    assert.ok(squares.slice(0,3).every(b=>b.font==='Arial'));
    await open('项目符号');
    assert.equal(await current(),'▪');
    await observe(menu+button('方形项目符号')+'[aria-checked=true]');
    await observe(menu+button('最近使用 · 方形项目符号'));
    await shot('t061-recent');
    const preCustom=(await status()).cursor;
    await choose('自定义列表');
    await observe(dialog+'[aria-label="自定义项目符号"]');
    const glyph=dialog+' .word-numbering-preview span';
    assert.equal(await evaluate(ui(glyph)+'.textContent'),'▪');
    await fill('pattern1','★');
    await fill('font1','Tahoma');
    await until(()=>evaluate(ui(glyph)+'.textContent==="★" && '+ui(glyph)+'.style.fontFamily==="Tahoma"'),'custom symbol and font preview');
    await shot('t061-custom-draft');
    assert.equal((await status()).cursor,preCustom);
    await exit(dialog);
    assert.equal((await status()).cursor,preCustom);
    await open('项目符号');
    await choose('自定义列表');
    await fill('pattern1','★');
    await fill('font1','Tahoma');
    const stars=await change('t061-custom',submit,['★','★','★',null]);
    assert.ok(stars.slice(0,3).every(b=>b.font==='Tahoma'));
    await reopen('t061-custom-saved');
    await open('项目符号');
    await change('t061-reapply',()=>choose('最近使用 · 方形项目符号'),square);
    await open('项目符号');
    await change('t061-none',()=>choose('无'),[...none,null]);
    assert.deepEqual(state(await word()).slice(0,3),state(original));
    await reopen('t061');
    passed('DOCX-T-061');
    await caret(1,0);
    await change('t062-body-number',()=>typing('42 '),[...none,null]);
    const numbered=['1.','2.','3.',null];
    await change('t062-on',()=>run('编号'),numbered);
    await caret(1,3);
    const split=await change('t062-insert',enter,['1.','2.','3.','4.',null]);
    const text=[initial[0].text,'42 ',initial[1].text,initial[2].text,''];
    assert.deepEqual(split.map(b=>b.text),text);
    const unlisted=await change('t062-off',()=>run('编号',4),Array(5).fill(null));
    assert.deepEqual(unlisted.map(b=>b.text),text);
    assert.deepEqual(unlisted.map(b=>b.left),[7,undefined,undefined,undefined,undefined]);
    await reopen('t062');
    passed('DOCX-T-062');

    const presets=[
      ['decimal','编号',['1.','2.','3.','4.','5.']],
      ['chinese','中文编号',['一、','二、','三、','四、','五、']],
      ['letters','字母编号',['a.','b.','c.','d.','e.']],
      ['roman','罗马数字',['I.','II.','III.','IV.','V.']],
      ['brackets','括号编号',['（1）','（2）','（3）','（4）','（5）']],
    ];
    for(const [key,title,values] of presets) {
      const id='t063-'+key;
      await open('编号',4);
      assert.deepEqual(await sample(title),values.slice(0,3));
      await shot(id+'-library');
      const group=await change(id,()=>choose(title),[...values.slice(0,4),null]);
      assert.deepEqual(group.slice(0,4).map(b=>[b.left,b.hanging]),[[7,18],[24,18],[24,18],[24,18]]);
      assert.deepEqual(group.map(b=>b.text),text);
      await caret(3);
      const next=await change(id+'-continue',enter,[...values,null]);
      assert.deepEqual(next.map(b=>b.text),[...text,'']);
      assert.deepEqual([next[4].left,next[4].hanging],[24,18]);
      await reopen(id);
      if (key!=='brackets') {
        // Rejoin the empty item to the preceding paragraph before the next preset.
        await caret(3);
        await change(id+'-join',()=>press('Delete','Delete',46),[...values.slice(0,4),null]);
      }
    }
    passed('DOCX-T-063');
    await toggleMax(false);
    assert.deepEqual(await clipboard.read(),{});
  } finally { await clipboard.dispose() }
}
