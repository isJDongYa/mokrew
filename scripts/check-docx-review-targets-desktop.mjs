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
// Focus, statistics, and command targeting on the editable paper.
import assert from 'node:assert/strict';
import {copyFileSync} from 'node:fs';
import {join} from 'node:path';
import {book,setup} from './check-docx-status-reading-desktop.mjs';
import {changes} from './check-docx-menu-views-desktop.mjs';
export {book,changes};
export const table=['docx-81-spillway-review-count-and-anchors.docx'];
export const ink=['docx-93-survey-presentation-and-ink.docx'];
export const finalDoc=['docx-05-tracked-changes-comments.docx'];
const line=p=>'.document-body .office-page p[data-paragraph="'+p.id+'"]';
const dialog='dialog.word-count-panel[open]';
export async function checkSelectedCount(c){
  const key=process.env.MOKREW_DOCX_SCENARIO;
  const [source,total]={
    countHandbook:[book[0],1079],countDesk:[table[0],33],countMarked:[changes[0],207],
  }[key];
  const t=await setup(c,source,key),{d}=t;
  const first=await t.focus();
  const status=()=>c.evaluate('document.querySelector(".word-count-status").textContent');
  const initial=await status();assert.equal(initial,'正文词数 '+total);
  await t.to('review');
  const inspect=async(label,a,b,start,end,back,words,length)=>{
    const expected=a===b?a.text.slice(start,end):a.text.slice(start)+b.text.slice(0,end);
    assert.equal((await d.select(line(a),line(b),start,end,back)).replace(/[\r\n]/gu,''),expected);
    await t.idle();const bar=await status();
    const direction=await c.evaluate('getSelection().direction');
    assert.equal(direction,back?'backward':'forward');
    await t.press('字数统计','review');await d.observe(dialog);
    const values=await c.evaluate('Object.fromEntries([...document.querySelectorAll("[data-word-count]")].map(x=>[x.dataset.wordCount,Number(x.textContent.replace(/,/gu,""))]))');
    t.log(label,{expected,bar,values,direction});
    await t.shot(label);
    assert.equal(bar,'字数 '+words+'/'+total);
    assert.equal(values.words,words);
    assert.equal(values['characters-with-spaces'],length);
    await t.click(dialog+' button[aria-label=关闭]');await t.idle();
    assert.equal(await status(),bar);
    assert.equal(await c.evaluate('getSelection().direction'),direction);
  };
  const blocks=t.word.blocks;
  if(key==='countHandbook'){
    for(const back of [false,true]){
      await inspect('single-'+back,blocks[1],blocks[1],0,14,back,14,14);
      await inspect('two-'+back,blocks[4],blocks[5],0,43,back,89,93);
    }
  }else if(key==='countDesk'){
    const cell=blocks[3].rows[1].cells[0].blocks[0];assert.equal(cell.text,'Spillway desk');
    await inspect('cell',cell,cell,0,13,false,2,13);
  }else{
    const p=blocks[4],start=p.text.indexOf('Midday window 11:45');
    assert.ok(start>0&&p.text.includes('Dawn window 06:10'));
    await inspect('deleted-and-inserted',p,p,0,p.text.length,true,12,75);
    await inspect('inserted',p,p,start,start+19,false,3,19);
  }
  await t.place(first,1);assert.equal(await status(),initial);
  assert.deepEqual((await d.word()).revisions,t.word.revisions);
  await t.finish();c.passed('UI-T238-'+key);
}

export async function checkFinalize(c){
  const t=await setup(c,finalDoc[0],'review-final'),{d}=t;
  const visible='.word-final-banner:not([hidden])',dialog='.word-final-prompt[open]';
  const main=dialog+' .primary-button',arrow='文档定稿';
  const marker=async()=>!!await c.evaluate('document.querySelector(".word-final-banner")?.hidden===false');
  const state=w=>({revisions:w.revisions,comments:w.comments,protection:w.settings?.documentProtection,
    body:w.blocks.map(p=>p.text)});
  const snapshot=state(t.word);
  const check=async(label,marked)=>{
    await c.until(async()=>await marker()===marked,label);
    await t.idle();
    const editable=await c.evaluate('!!document.querySelector(".document-body[data-word-paper-editor]")');
    t.log(label,{editable,marked,status:await d.status()});
    assert.deepEqual(state(await d.word()),snapshot);
    if(marked)assert.ok(!editable);
  };
  const history=async(name,after)=>{
    await t.round(async(step,redo)=>check(name+' '+step,redo?after:!after));
  };
  const activate=async()=>{
    await t.press(arrow,'review');
    const pick=label=>'[role=menuitem][aria-label="'+label+'"]';
    await d.observe(pick('标记为定稿'));
    assert.equal(await t.property(pick('继续编辑'),'disabled'),true);
    await t.shot('choices');await t.click(pick('标记为定稿'));
    await d.observe(dialog);
  };
  await t.focus();await activate();
  assert.match(await t.property(dialog,'innerText'),/有编辑权限的人都可以移除/u);
  await t.shot('prompt');await t.click(main);await t.wait(1);
  await check('final',true);await history('mark',true);
  const archived=await t.cold('marked',state);
  copyFileSync(join(c.project,finalDoc[0]),join(c.savedChecklistSamples,'marked-'+finalDoc[0]));
  assert.match(new TextDecoder().decode(archived.zip['docProps/custom.xml']),/_MarkAsFinal[^>]*><vt:bool>true/u);
  await check('reopened',true);
  await t.click(visible+' button');await d.observe(dialog);
  assert.match(await t.property(dialog,'innerText'),/密码和限制编辑设置继续有效/u);
  await t.shot('continue');await d.press('Escape','Escape',27);await t.idle();
  await check('cancel continue',true);assert.equal((await d.status()).dirty,false);
  await t.click(visible+' button');await t.click(main);
  await c.until(async()=>!await marker(),'clear final mark');
  await history('continue',false);await check('editable again',false);
  const saved=await t.cold('cleared',state);
  assert.doesNotMatch(new TextDecoder().decode(saved.zip['docProps/custom.xml']),/_MarkAsFinal/u);
  assert.ok(!await marker());c.passed('UI-T266');
}

export async function checkInk(c){
  const t=await setup(c,ink[0],'review-ink'),{d}=t;
  const p=t.word.blocks[4],editor='.document-body';
  const state=w=>({text:w.blocks.map(b=>b.text),drawings:w.blocks.filter(b=>b.ink).map(b=>b.ink)});
  const load=async label=>{
    await t.idle();const cursor=await d.cursor(),top=await t.property(editor,'scrollTop');
    t.log(label,{cursor,top});return {id:cursor?.id,offset:cursor?.offset,top};
  };
  await t.to('review');await t.place(p,4);
  await c.evaluate('document.querySelector(".document-body").scrollTop=88');
  const before=await load('before drawing');assert.ok(before.top>0);
  await t.press('画笔','review');
  await d.observe(editor+'[data-word-pen]');
  const active=await c.evaluate('document.querySelector(".document-ribbon [data-office-tab=draw]").ariaSelected');
  assert.equal(active,'true');
  const xy=await c.evaluate('(()=>{const n=document.querySelector('+JSON.stringify(line(p))+'),r=n.getBoundingClientRect();return {x:r.left+64,y:r.top+3,page:n.closest(".office-page").dataset.documentPage}})()');
  const event=(type,x,y)=>c.call('Input.dispatchMouseEvent',{type,x:xy.x+x,y:xy.y+y,button:'left',buttons:type==='mouseReleased'?0:1,clickCount:1});
  const draw=async()=>{
    await event('mousePressed',0,0);await event('mouseMoved',35,12);
    await d.observe('.word-live-ink polyline[points]');await t.shot('live');
    await event('mouseMoved',50,0);await event('mouseReleased',74,7);
  };
  const updated=await t.step('one stroke',draw,state);
  assert.equal(state(updated).drawings.length,state(t.word).drawings.length+1);
  await d.history('撤销');await t.wait(0);
  await t.press('关闭画笔','draw');
  await c.until(()=>c.evaluate('!document.querySelector(".document-body[data-word-pen]")'),'exit pen tool');
  assert.deepEqual(await load('after drawing'),before);
  await t.shot('closed');await d.history('重做');await t.wait(1);
  assert.deepEqual(state(await d.word()),state(updated));await t.cold('saved',state);
  c.passed('UI-T259');
}

export const proofing=['docx-64-cedar-well-proofreading.docx'];
export async function checkCorrection(c){
  const t=await setup(c,proofing[0],'review-correct'),{d}=t;
  const english=t.word.blocks[2],mistake=t.word.blocks[1];
  const details=w=>({
    protection:w.settings?.documentProtection?.enforcement?w.settings.documentProtection.edit:null,
    text:w.blocks.map(b=>b.text),
    first:w.blocks[1].runs.map(r=>[r.text,r.bold,r.color,r.language]),
  });
  const form='.form-popover form',submit=form+' button[type=submit]';
  const dialog='.word-spelling-dialog';
  await t.to('review');await t.place(mistake,1);
  await t.press('拼写检查','review');await d.observe(dialog+' mark');
  await c.until(async()=>(await t.property(dialog+' mark','textContent'))==='speling','first misspelling');
  await c.valueOf(dialog+' select[aria-label="更改建议"]','spelling');
  const result=await t.step('first correction',()=>t.click(dialog+' button[aria-label="更改"]'),details);
  const paragraph=result.blocks[1];
  assert.equal(paragraph.text,mistake.text.replace('speling','spelling'));
  assert.ok(paragraph.runs[0].bold);assert.equal(paragraph.runs[0].text,'spelling');
  assert.deepEqual(paragraph.runs[0].color,mistake.runs[0].color);
  assert.equal(paragraph.text.endsWith('second speling in the raw import.'),true);
  await t.shot('first-only');
  await t.place(english,3);await t.press('自动更正','review');
  await t.click('[role=menuitem][aria-label="添加规则"]');
  await c.valueOf(form+' [aria-label="原词"]','cedrr');
  await c.valueOf(form+' [aria-label="更正为"]','cedar');
  await t.click(submit);
  let text=english.text;
  for(const [word,replace] of [['Cedrr','Cedrr'],['cedrr','cedar']]){
    await t.place(english,text.length);
    const raw=await t.step('type '+word,()=>d.typing(word),details);
    assert.equal(raw.blocks[2].text,text+word);
    await t.place(raw.blocks[2],text.length+word.length);
    const corrected=await t.step('trigger '+word,()=>d.typing(' '),details);
    text+=replace+' ';assert.equal(corrected.blocks[2].text,text);
  }
  await t.press('设置保护','review');await d.observe(form+' select');
  await c.valueOf(form+' select','readOnly');
  const protectedWord=await t.step('protect',()=>t.click(submit),details);
  assert.equal(details(protectedWord).protection,'readOnly');
  await t.shot('protected');
  const before=await d.status();
  const target=line(english);
  await d.clickGlyph(target,text.length);await t.idle();
  await d.typing('cedrr');await t.idle();await d.typing(' ');await t.idle();
  await d.press('F7','F7',118);await t.idle();
  assert.ok(!await c.evaluate('!!document.querySelector(".word-spelling-dialog")'));
  assert.deepEqual(details(await d.word()),details(protectedWord));
  assert.equal((await d.status()).revision,before.revision);
  t.log('read only',{revision:before.revision,text});
  await t.cold('corrected',details);
  c.passed('UI-T240');
}

// D139 is a single page. Break before the second heading on the isolated copy.
export async function checkInkPages(c){
  const marker='<w:outlineLvl w:val="0"/></w:pPr><w:r><w:t>Signal handover';
  const t=await setup(c,ink[0],'ink-pages',xml=>{
    assert.ok(xml.includes(marker));return xml.replace(marker,'<w:pageBreakBefore/>'+marker);
  }),{d}=t;
  const state=w=>({
    paragraphs:w.blocks.filter(b=>b.type==='paragraph').map(b=>b.text),
    strokes:w.blocks.filter(b=>b.ink).map(b=>({anchor:b.anchor,ink:b.ink})),
  });
  const targets=[t.block('North embankment'),t.block('Release approved')];
  assert.equal(state(t.word).strokes.length,0);
  await t.place(targets[0],3);await t.press('画笔','review');
  await d.observe('.document-body[data-word-pen]');
  const coords=[];
  for(const [i,p] of targets.entries()){
    const width=[4,6][i],color=['#8C2345','#135997'][i];
    await c.valueOf('.document-ribbon select[aria-label="笔宽"]',String(width));
    await c.evaluate(`(()=>{const field=document.querySelector('.document-ribbon input[aria-label="画笔颜色"]');
      field.value="${color}";field.dispatchEvent(new Event("input",{bubbles:true}))})()`);
    await t.show(line(p));
    const xy=await c.evaluate(`(()=>{
      const n=document.querySelector(${JSON.stringify(line(p))}),paper=n.closest('.office-page'),r=n.getBoundingClientRect(),box=paper.getBoundingClientRect();
      const x=Math.round(r.left+220+${i}*100),y=Math.round(r.top+7+${i}*28);
      return {x,y,page:paper.dataset.documentPage,left:(x-box.left)*paper.offsetWidth*.75/box.width,top:(y-box.top)*paper.offsetHeight*.75/box.height};
    })()`);
    t.log('target '+i,{xy,width,color});coords.push(xy);
    const point=(type,x,y)=>c.call('Input.dispatchMouseEvent',{type,x:xy.x+x,y:xy.y+y,button:'left',buttons:type==='mouseReleased'?0:1,clickCount:1});
    const changed=await t.step('stroke '+i,async()=>{
      await point('mousePressed',0,0);await point('mouseMoved',24,20);
      const live=await c.evaluate('document.querySelector(".word-live-ink polyline")?.getAttribute("points")');
      assert.ok(live);t.log('live '+i,{live});
      await point('mouseMoved',51,4);await point('mouseReleased',82,10);
    },state);
    await t.shot('released-'+i);
    const strokes=state(changed).strokes;assert.equal(strokes.length,i+1);
    const {ink,anchor}=strokes[i];
    assert.ok(ink.brushes.some(b=>b.color===color&&b.width===width));
    assert.equal(anchor.horizontal.relativeFrom,'page');assert.equal(anchor.vertical.relativeFrom,'page');
    assert.ok(Math.abs(anchor.horizontal.offset+2*width-xy.left)<1.5);
    assert.ok(Math.abs(anchor.vertical.offset+2*width-xy.top)<1.5);
  }
  assert.equal(new Set(coords.map(s=>s.page)).size,2);
  await t.press('关闭画笔','draw');
  assert.equal(await t.property('.document-body','hasAttribute("data-word-pen")'),false);
  const select=async(i,phase)=>{
    const target='.office-page[data-document-page="'+coords[i].page+'"] [data-word-ink]';
    await t.show(target);await t.click(target);
    const active=await c.evaluate(`Array.from(document.querySelectorAll('[data-word-graphic][data-selected]'),n=>({
      id:n.dataset.wordGraphic,stroke:n.dataset.wordInk,page:n.closest('.office-page').dataset.documentPage,outline:getComputedStyle(n).outlineStyle}))`);
    t.log(phase+' selected '+i,{active});
    assert.equal(active.length,1);assert.ok(active[0].stroke);
    assert.equal(active[0].id,active[0].stroke);assert.equal(active[0].page,coords[i].page);
    assert.equal(active[0].outline,'solid');await t.shot(phase+'-selected-'+i);
  };
  await select(1,'edit');await select(0,'edit');
  const p=t.block('Confidential draft');await t.place(p,1);
  const w=await t.step('type on paper',()=>d.typing('纸面'),state);
  assert.equal(state(w).strokes.length,2);
  assert.equal(state(w).paragraphs[0],'C纸面onfidential draft outside selection');
  await t.cold('both',state);await t.resume();await select(0,'reopened');await select(1,'reopened');
  assert.ok(!(await d.status()).dirty);c.passed('UI-T403');
}
