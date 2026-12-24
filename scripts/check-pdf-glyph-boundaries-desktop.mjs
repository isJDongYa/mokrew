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
import { benchTab, hash, prepare, press } from './pdf-desktop-workbench.mjs';
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {action,stage,page,reader,doubleClick} from './check-pdf-core-metrics-desktop.mjs';
import {glyph,gesture,key,openText,historyStep} from './check-pdf-local-desktop.mjs';
import {glyphHitFixture,width,height,expectedHits} from './pdf-glyph-hit-fixture.mjs';

export const affineFixtures=[glyphHitFixture];
export const clusterFixtures=['pdf-ui-native-caret-mixed-direction-20261211.pdf'];
export const missingFixtures=['pdf-core-mokrew-k086-font-boundaries-20261214-cd72.pdf'];
export const returnedFixtures=['pdf-ui-visual-native-backgrounds-20261210.pdf'];
const input='.pdf-inline-text-input';
const selection='.pdf-inline-selection polygon';
const context='.pdf-context:not([hidden]) ';
const checkText=(ctx,query)=>ctx.evaluate('(()=>{const n='+ctx.ui(input)+';return n && ('+query+')})()');
const selected=ctx=>checkText(ctx,'n.value.slice(n.selectionStart,n.selectionEnd)');
const area=async(ctx,n,x,y,w,h)=>{
  const {ui,evaluate,until}=ctx;
  return until(()=>evaluate(`(()=>{
    const b=${ui(stage(n)+' .pdf-surface')}?.getBoundingClientRect();if(!b?.width)return;
    const x=b.left+b.width*${x/w},y=b.bottom-b.height*${y/h};
    if(document.elementFromPoint(x,y)?.closest('.pdf-stage')?.dataset.page==='${n}')return {x,y};
  })()`),'hit the visible page '+n);
};
const choose=async(ctx,start,end)=>{
  await ctx.evaluate(ctx.ui(input)+'.setSelectionRange('+start+','+end+')');
  await ctx.until(()=>ctx.evaluate('!!'+ctx.ui(selection)),'project the native range');
};
const apply=async ctx=>press(ctx,context+action('应用改字')+':enabled');
const escape=async ctx=>{
  await key(ctx,'Escape',27);
  await ctx.until(()=>ctx.evaluate('!'+ctx.ui(input)),'leave inline draft');
};
async function affine(ctx,compact){
  const {ui,evaluate,until}=ctx;
  const {query,status,path,source,record}=await prepare(ctx,compact,glyphHitFixture);
  const text=await query('text',{page:1,glyphDetails:true,order:'drawing'});
  const row=text.items[0];assert.equal(row.text,'AB');
  const {x,y}=expectedHits[0],at=await area(ctx,1,x,y,width,height);
  await record('skew-before',at);
  await doubleClick(ctx,at);
  await until(()=>checkText(ctx,'n.value==="AB"'),'activate the skewed source through its painted glyph');
  await choose(ctx,0,1);
  const projected=await until(()=>evaluate(`(()=>{
    const p=${ui(selection)},n=${ui(input)};
    if(!p||!n.closest('[data-pdf-projected-selection]'))return;
    return {range:[n.selectionStart,n.selectionEnd],quads:document.querySelectorAll('.pdf-inline-selection polygon').length,
      points:p.getAttribute('points').split(/[ ,]/).map(Number),fill:getComputedStyle(p).fill,
      native:getComputedStyle(n,'::selection').backgroundColor,selected:getSelection().toString()};
  })()`),'show one projected selection');
  assert.equal(projected.quads,1);
  assert.equal(projected.native,'rgba(0, 0, 0, 0)');
  assert.deepEqual(projected.range,[0,1]);assert.equal(projected.points.length,8);
  const [x0,y0,x1,y1,x2,y2,x3,y3]=projected.points;
  const slope=(xa,ya,xb,yb)=>(yb-ya)/(xb-xa);
  const [a,b,c,d]=row.transform;
  assert.ok(Math.abs(slope(x0,y0,x1,y1)+b/a)<.001,JSON.stringify(projected));
  assert.ok(Math.abs(slope(x0,y0,x3,y3)+d/c)<.001,JSON.stringify(projected));
  assert.ok(Math.abs(slope(x3,y3,x2,y2)+b/a)<.001,JSON.stringify(projected));
  await record('skew-selection',at,{projected,transform:row.transform});
  await escape(ctx);
  assert.equal(await evaluate('!!'+ui(selection)),false);
  assert.equal((await status()).cursor,0);
  assert.equal(hash(readFileSync(path)),source);
  await record('skew-exit',at);
}
async function cluster(ctx,compact){
  const {ui,evaluate,until}=ctx;
  const {query,status,persist,record}=await prepare(ctx,compact,clusterFixtures[0]);
  const read=async()=> (await query('text',{page:1,order:'drawing'})).items.map(x=>x.text);
  const before=await read(),original=before.find(x=>x.startsWith('Accent'));
  const accent='A\u0301',index=original.indexOf(accent),expected=original.replace(accent,'');
  assert.ok(index>0);
  const at=await glyph(ctx,original,index);
  await record('compound-before',at,{original,index});
  await doubleClick(ctx,at);
  await until(()=>checkText(ctx,'n.value==='+JSON.stringify(original)),'enter combined letter line');
  const offset=await checkText(ctx,'[n.selectionStart,n.selectionEnd]');
  assert.ok(offset.every(x=>x!==index+1),JSON.stringify(offset));
  await evaluate(ui(input)+'.setSelectionRange('+(index+2)+','+(index+2)+')');
  await key(ctx,'ArrowLeft',37,8);
  assert.equal(await selected(ctx),accent);
  await record('compound-selected',at,{offset,range:await checkText(ctx,'[n.selectionStart,n.selectionEnd]')});
  await key(ctx,'Backspace',8);
  await until(()=>checkText(ctx,'n.value==='+JSON.stringify(expected)),'delete exactly the whole accent cluster');
  await record('compound-deleted');
  await apply(ctx);
  await until(async()=> (await status()).cursor===1,'apply the cluster edit');
  const after=before.map(x=>x===original?expected:x);
  assert.deepEqual(await read(),after);
  await historyStep(ctx,'撤销',0);assert.deepEqual(await read(),before);
  await historyStep(ctx,'重做',1);assert.deepEqual(await read(),after);
  await persist('compound');
  assert.deepEqual(await read(),after);
  await record('compound-reopened',undefined,{after});
}
async function missing(ctx,compact){
  const {ui,evaluate,until,call}=ctx;
  const {query,status,record,path,source}=await prepare(ctx,compact,missingFixtures[0],3);
  const read=async()=>query('text',{page:3,glyphDetails:true,fontDiagnostics:true});
  const before=await read(),prior=await status(),phrase=before.items[0].text;
  const at=await glyph(ctx,phrase,1);
  await record('subset-before',at,{phrase,source});
  await doubleClick(ctx,at);
  await until(()=>checkText(ctx,'n.value==='+JSON.stringify(phrase)),'select the embedded subset');
  await choose(ctx,0,2);
  await call('Input.insertText',{text:'上海'});
  const feedback=await until(()=>evaluate(ui('.pdf-inline-text-error:not([hidden])')+'?.textContent'),'show both missing glyph positions');
  assert.match(feedback,/offset 0 .*U\+4E0A.*offset 1 .*U\+6D77/u);
  await record('subset-blocked',undefined,{feedback});
  assert.deepEqual(await status(),prior);
  assert.deepEqual(await read(),before);
  await escape(ctx);
  assert.deepEqual(await read(),before);
  await ctx.hit('read original after discard','button.document-mode[aria-label="只读"]');
  await until(()=>evaluate('!!'+ui(reader)+'?.offsetWidth'),'show the reader controls');
  await ctx.valueOf(reader+' input[type=number]','3');
  await ctx.hit('restore third page fit',reader+' '+action('适应整页'));
  const selector=stage(3)+' .pdf-text span';
  await until(()=>evaluate('!!'+ui(selector)),'restore original text under reader');
  await record('subset-readable');
  const ends=await until(()=>evaluate(`(()=>{
    const n=[...document.querySelectorAll(${JSON.stringify(selector)})].find(n=>n.textContent===${JSON.stringify(phrase)});
    if(!n)return;
    const r=n.getBoundingClientRect(),points=[.02,.99].map(t=>({x:r.left+r.width*t,y:r.top+r.height/2}));
    if(points.every(p=>document.elementFromPoint(p.x,p.y)===n))return points;
  })()`),'select original line');
  await gesture(ctx,ends[0],ends[1],true);
  await evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
  await record('subset-selected',ends[0],{ends});
  const copied=await evaluate(`(()=>{
    const d=new DataTransfer();document.dispatchEvent(new ClipboardEvent('copy',{bubbles:true,cancelable:true,clipboardData:d}));
    return {selection:getSelection().toString(),copied:d.getData('text/plain')};
  })()`);
  assert.equal(copied.selection,phrase);assert.equal(copied.copied,phrase);
  assert.equal((await status()).cursor,0);
  assert.equal(hash(readFileSync(path)),source);
  await record('subset-original-recovered',ends[0],copied);
}
export const skewWide=ctx=>affine(ctx,false);
export const skewCompact=ctx=>affine(ctx,true);
export const clusterWide=ctx=>cluster(ctx,false);
export const clusterCompact=ctx=>cluster(ctx,true);
export const missingWide=ctx=>missing(ctx,false);
export const missingCompact=ctx=>missing(ctx,true);

async function returned(ctx,compact){
  const {evaluate,ui,until,call,hit}=ctx;
  const {query,persist,record,status}=await prepare(ctx,compact,returnedFixtures[0]);
  const text=async()=>(await query('text',{page:1,order:'drawing'})).items;
  const raw=async()=>(await text()).map(x=>x.text).join('');
  const before=await raw();
  await openText(ctx,'BOLD ',1);
  await choose(ctx,6,10);
  await call('Input.insertText',{text:'RED'});
  await until(()=>evaluate('!!'+ui('.pdf-inline-page-preview')),'render the changed three letters');
  await apply(ctx);
  await until(async()=> (await status()).cursor===1,'commit one returned text operation');
  const after=before.replace('BOLD','RED');
  assert.equal(await raw(),after);
  await historyStep(ctx,'撤销',0);assert.equal(await raw(),before);
  await historyStep(ctx,'重做',1);assert.equal(await raw(),after);
  const digest=await persist('returned-red');
  assert.equal(await raw(),after);
  const line=(await text()).find(x=>x.text.startsWith('RED')).text;
  const bounds=async(toolbar,selected)=>{
    const b=await until(()=>evaluate(`(()=>{
      const strip=${ui(toolbar)},r=strip?.getBoundingClientRect(),s=${selected},paper=${ui('.pdf-document')}.getBoundingClientRect();
      if(!r?.width || !s?.width)return;
      return {strip:r.toJSON(),word:s.toJSON(),view:paper.toJSON()};
    })()`),'place '+toolbar+' by selected word').catch(async error=>{
      console.log('missing toolbar',await evaluate(`[getSelection().toString(),${ui(input)}?.value,${ui(input)}?.selectionStart,
        ${ui(input)}?.selectionEnd,${ui('.pdf-context-range')}?.textContent,${ui('.pdf-context select[aria-label="文字排法"]')}?.hidden]`));
      await ctx.shot('pdf-tools-red-missing');throw error;
    });
    const {strip:r,word:s,view:v}=b;
    assert.ok(r.right<=s.left||r.left>=s.right||r.bottom<=s.top||r.top>=s.bottom,JSON.stringify(b));
    assert.ok(r.left>=v.left && r.right<=v.right && r.top>=v.top && r.bottom<=v.bottom);
    return b;
  };
  const point=await glyph(ctx,line,1,stage(1)+' .pdf-text span');
  await record('red-read-original',point,{line,digest});
  await doubleClick(ctx,point);
  await until(()=>evaluate('getSelection().toString()==="RED"'),'select RED in reading mode');
  const readBox=await bounds('.pdf-reading-selection-tools','getSelection().rangeCount&&getSelection().getRangeAt(0).getBoundingClientRect()');
  await record('red-read-tools',point,readBox);
  await gesture(ctx,point);
  await hit('switch to content editing after reopening','button.document-mode[aria-label="编辑"]');
  await benchTab(ctx,'编辑');
  const at=await glyph(ctx,line,1);
  await record('red-edit-before',at);
  await doubleClick(ctx,at);
  await until(()=>checkText(ctx,'n.value.includes("RED")'),'enter returned RED');
  const strip='.pdf-inline-selection-tools';
  const box=await bounds(strip,ui(selection)+'?.getBoundingClientRect()');
  assert.equal(await selected(ctx),'RED');
  await record('red-edit-tools',at,box);
  const beforeStatus=await status();
  for(const [label,value] of [['保留邻字位置','preserve-position'],['整行续排','inline']]){
    const selector=strip+' '+action(label);
    const pt=await press(ctx,selector);
    await until(()=>evaluate(ui(selector)+'?.getAttribute("aria-pressed")==="true" && '+
      ui(context+'select[aria-label="文字排法"]')+'?.value==="'+value+'"'),'sync '+value+' without losing the range');
    assert.equal(await selected(ctx),'RED');
    assert.equal(await evaluate('document.activeElement==='+ui(input)),true);
    await record('red-edit-'+value,pt,await bounds(strip,ui(selection)+'?.getBoundingClientRect()'));
  }
  await escape(ctx);
  await until(()=>evaluate('!'+ui(strip)),'retire the temporary range controls');
  assert.deepEqual(await status(),beforeStatus);
  assert.equal(await raw(),after);
  await record('red-edit-exit',at);
}
export const redWide=ctx=>returned(ctx,false);
export const redCompact=ctx=>returned(ctx,true);

export const linkedFixtures=['pdf-ui-65-combining-affine-20261218-e8c16372.pdf'];
async function linked(ctx,compact){
  const {evaluate,ui,until,hit}=ctx;
  const {query,status,record,path,source}=await prepare(ctx,compact,linkedFixtures[0]);
  const read=async()=> (await query('text',{page:1,glyphDetails:true,order:'drawing'})).items;
  const initial=await read(),row=initial[0],cluster=row.clusters[0];
  assert.equal(row.text,'A\u0301B');
  assert.equal(row.reason,'ligature');
  assert.deepEqual([cluster.start,cluster.end,cluster.glyphStart,cluster.glyphEnd],[0,2,0,1]);
  const {x,y}=expectedHits[0],at=await area(ctx,1,x,y,width,height);
  await record('shared-advance',at,{source,cluster});
  await doubleClick(ctx,at);
  assert.ok(!await evaluate('!!'+ui(input)));
  const span=stage(1)+' [data-pdf-search-run="0"]';
  assert.ok(!await evaluate(ui(span)+'?.hasAttribute("data-pdf-inline-text-target")'));
  await key(ctx,'Backspace',8);
  assert.deepEqual(await read(),initial);
  assert.equal((await status()).cursor,0);
  await record('shared-backspace',at);
  await hit('read the compound glyph','button.document-mode[aria-label="只读"]');
  await until(()=>evaluate('!!'+ui(reader)+'?.offsetWidth && !!'+ui(span)+'?.firstChild'),'expose combined text');
  const copied=await evaluate(`(()=>{
    const n=${ui(span)}.firstChild,s=getSelection();
    const values=[[0,1],[1,2],[0,2]].map(([a,b])=>{
      s.setBaseAndExtent(n,a,n,b);
      const d=new DataTransfer();document.dispatchEvent(new ClipboardEvent('copy',{bubbles:true,cancelable:true,clipboardData:d}));
      return d.getData('text/plain');
    });
    s.removeAllRanges();return values;
  })()`);
  assert.deepEqual(copied,Array(3).fill(cluster.text));
  assert.equal(hash(readFileSync(path)),source);
  await record('shared-full-copy',undefined,{copied});
}
export const linkedWide=ctx=>linked(ctx,false);
export const linkedCompact=ctx=>linked(ctx,true);
