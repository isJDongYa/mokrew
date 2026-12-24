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
import { localDocxDriver, paperListFixtures } from './check-docx-visual-desktop.mjs';
import { lineSeamFixtures } from './check-docx-paper-drafts-desktop.mjs';
import { probe } from './check-docx-page-geometry-desktop.mjs';

export const longFixtures = lineSeamFixtures;
export const numberFixtures = paperListFixtures;
const body='.document-body[data-word-paper-editor]';
const target=id=>body+' p[data-paragraph='+JSON.stringify(id)+']';
const action=name=>'.document-ribbon:not([hidden]) button[aria-label="'+name+'"]';
const xml=bytes=>strFromU8(bytes['word/document.xml']);
const texts=doc=>doc.blocks.map(p=>p.text);
const pause='new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))';
const structure=doc=>doc.blocks.map(p=>[p.text,p.numberingId??null,p.numberingLevel??null,
  p.runs?.map(r=>[r.text,r.bold??false,r.italic??false,r.color??null,r.break?.kind??null])]);
export async function setup(context,[name],label) {
  const { resize, project, evaluate, until, shot, saveDocument, reopenSavedOffice }=context;
  const d=localDocxDriver(context);
  const source=()=>unzipSync(readFileSync(join(project,name)));
  const before=source();
  await resize(1530,965);
  await d.scenario(name);
  const baseline=(await d.status()).cursor;
  const original=await d.word();
  const { read }=probe(context,name);
  const log=[];
  const idle=()=>evaluate(pause);
  const capture=async (step,extra={})=>{
    await idle();
    const w=await d.word();
    const point=await d.cursor();
    const snapshot=await d.status();
    const active=point?.id && w.blocks.find(p=>p.id===point.id);
    if (active) assert.equal((await read({scope:'paragraph',id:active.id})).text,active.text);
    log.push({step,point,history:snapshot.cursor-baseline,text:active?.text,...extra});
    d.record(label,null,log);
    return w;
  };
  const replay=async (direction,expected)=>{
    const from=(await d.status()).cursor;
    await d.history(direction);
    await until(async ()=>(await d.status()).cursor===from+(direction==='撤销'?-1:1),direction);
    const result=await capture(direction);
    assert.deepEqual(structure(result),structure(expected));
  };
  const reopen=async (expected,selector,compare=['word/styles.xml','word/numbering.xml'],snapshot='reopened')=>{
    await saveDocument();
    const saved=source();
    for (const key of compare) assert.deepEqual(saved[key],before[key],key);
    // Reopen in the reader and verify the same paragraph, independently
    // of the editor-only input surface used for the original selection.
    await reopenSavedOffice(name,selector.replace('.document-body[data-word-paper-editor]', '.document-body'));
    const restored=await capture('reopen');
    assert.deepEqual(structure(restored),structure(expected));
    await shot(label+'-'+snapshot);
    d.record(label,name,log);
    return saved;
  };
  return {...d,baseline,original,read,log,idle,capture,replay,reopen,before};
}

export async function checkManualBoundary(context) {
  const { evaluate, until, shot, mouseClick, passed }=context;
  const { baseline, original, clickGlyph, press, status, observe, cursor, capture, replay, reopen, before }=
    await setup(context,longFixtures,'manual-boundary');
  const index=original.blocks.findIndex(p=>p.text?.includes('MANUAL BREAK BEFORE'));
  assert.ok(index>0);
  const p=original.blocks[index], at=p.text.indexOf('\n');
  assert.equal(p.text.slice(at+1),'手工断页之后  MANUAL BREAK AFTER');
  const outer=target(p.id);
  const following=outer+'[data-word-hard-break-before=page][data-word-hard-break-ordinal]';
  const count=async()=>evaluate('document.querySelectorAll("button[data-word-format-mark=page][data-word-format-break]").length');
  const breaks=doc=>doc.blocks.flatMap(b=>b.runs.filter(r=>r.break?.kind==='page'));
  assert.equal(breaks(original).length,1);
  await mouseClick('[role=tab][aria-label="视图"]');
  if (await evaluate('document.querySelector('+JSON.stringify(action('显示格式标记'))+').getAttribute("aria-pressed")!=="true"')) {
    await mouseClick(action('显示格式标记'));
  }
  await observe('.word-format-marks');
  await observe(following);
  await clickGlyph(following,0);
  const placed=await cursor();
  assert.equal(placed.id,p.id);
  assert.equal(placed.offset,at+1);
  await until(async()=>await count()===1,'only the manual page break has a handle');
  const pages=await evaluate('document.querySelectorAll(".office-page[data-document-page]").length');
  assert.ok(pages>2);
  await capture('before',{pages,markers:await count(),source:p.text,at});
  await shot('manual-boundary-before');
  await press('Backspace','Backspace',8);
  await until(async()=> (await status()).cursor>baseline,'delete page break');
  const changed=await capture('removed',{markers:await count()});
  const expected=texts(original);
  expected[index]=p.text.slice(0,at)+p.text.slice(at+1);
  assert.deepEqual(texts(changed),expected);
  assert.equal((await cursor()).offset,at);
  assert.equal(changed.blocks[index].id,p.id);
  assert.equal(breaks(changed).length,0);
  assert.equal(await count(),0);
  await shot('manual-boundary-deleted');
  await replay('撤销',original);
  await observe(following);
  assert.equal(await count(),1);
  await shot('manual-boundary-undo');
  await replay('重做',changed);
  const saved=await reopen(changed,body+' p[data-paragraph]');
  const manual=/<w:br\b[^>]*w:type="page"/u;
  assert.match(xml(before),manual);
  assert.doesNotMatch(xml(saved),manual);
  passed('UI-E021');
}

export async function checkListReturn(context) {
  const { evaluate, until, mouseClick, shot, passed }=context;
  const { original, baseline, word, clickGlyph, press, typing, status, cursor, capture, replay, reopen, idle, before }=
    await setup(context,numberFixtures,'list-return');
  const index=original.blocks.findIndex(p=>p.text==='Verify the isolation log.');
  assert.ok(index>0);
  const start=original.blocks[index];
  const get=async i=>(await word()).blocks[index+i];
  const levels=async()=>evaluate('('+function(){
    const lines=[...document.querySelectorAll('.document-body .office-page p[data-paragraph]')];
    const i=lines.findIndex(p=>p.textContent==='Verify the isolation log.');
    return lines.slice(i,i+10).map(p=>{
      const marker=p.querySelector('.word-list-marker');
      const s=getComputedStyle(p);
      return {text:p.textContent,label:marker?.dataset.listMarker??null,left:p.style.marginLeft,
        indent:s.textIndent,position:marker?.getBoundingClientRect().left,markSize:marker?.style.width};
    });
  }+')()');
  const states=[original];
  const commit=async (label,act)=>{
    const n=(await status()).cursor;
    await act();
    await until(async()=>(await status()).cursor===n+1,label+' is one transaction');
    const w=await word();
    await until(async()=>{
      const layout=await levels();
      return layout.length===10 && layout.every((p,i)=>p.text===w.blocks[index+i].text);
    },label+' shown on paper');
    await idle();
    const layout=await levels();
    await capture(label,{layout,ast:w.blocks.slice(index,index+4).map(p=>[p.id,p.text,p.numberingId,p.numberingLevel])});
    states.push(w);
    return layout;
  };
  const enter=()=>press('Enter','Enter',13);
  const tab=()=>press('Tab','Tab',9);
  const initial=await levels();
  assert.equal(initial[0].label,'1.');
  assert.equal(initial[1].label,'1.A)');
  await clickGlyph(target(start.id),start.text.length);
  assert.equal((await cursor()).offset,start.text.length);
  const added=await commit('new item',enter);
  assert.equal(added[1].label,'2.');
  assert.equal(added[2].label,'2.A)');
  await commit('type',()=>typing('Rotor check'));
  await commit('tab within text',tab);
  const typed=await commit('text after tab',()=>typing('R'));
  assert.equal((await get(1)).text,'Rotor check\tR');
  assert.equal(typed[1].label,'2.');
  const id=(await get(1)).id;
  await mouseClick(target(id)+' .word-list-marker');
  assert.equal((await cursor()).offset,0);
  const lower=await commit('down one level',tab);
  assert.equal(lower[1].label,'1.A)');
  assert.equal(lower[2].label,'1.B)');
  assert.equal(lower[1].left,initial[1].left);
  assert.equal(lower[1].indent,initial[1].indent);
  assert.equal(lower[1].position,initial[1].position);
  await shot('list-return-lower');
  const higher=await commit('up one level',()=>press('Tab','Tab',9,8));
  assert.equal(higher[1].label,'2.');
  assert.equal(higher[2].label,'2.A)');
  for (const name of ['indent','left','position']) assert.equal(higher[1][name],initial[0][name],name);
  await press('End','End',35);
  await until(async()=> (await cursor())?.offset==='Rotor check\tR'.length,'end of item');
  const empty=await commit('empty numbered item',enter);
  assert.equal(empty[2].label,'3.');
  assert.equal(empty[3].label,'3.A)');
  await shot('list-return-empty');
  const exit=await commit('return exits list',enter);
  assert.equal(exit[2].label,null);
  assert.equal(exit[3].label,'2.A)');
  assert.ok(!(await get(2)).numberingId);
  const final=await commit('plain text',()=>typing('Plain line'));
  assert.equal(final[2].text,'Plain line');
  assert.ok(!parseFloat(final[2].left) && !parseFloat(final[2].indent));
  assert.equal(final.find(p=>p.text.startsWith('Run the monitored')).label,'3.');
  assert.equal((await status()).cursor,baseline+states.length-1);
  await shot('list-return-plain');
  for (const item of states.slice(0,-1).reverse()) await replay('撤销',item);
  assert.deepEqual(await levels(),initial);
  for (const item of states.slice(1)) await replay('重做',item);
  const saved=await reopen(states.at(-1),target(start.id),
    ['word/styles.xml','word/numbering.xml','word/_rels/numbering.xml.rels']);
  assert.deepEqual(await levels(),final);
  assert.equal(xml(saved).match(/<w:tab\s*\/>/gu)?.length??0,(xml(before).match(/<w:tab\s*\/>/gu)?.length??0)+1);
  passed('UI-E023');
}

export async function checkDelayedLanding(context) {
  const { evaluate, until, shot, passed }=context;
  const { original,baseline,word,clickGlyph,typing,status,cursor,capture,history,reopen,idle }=
    await setup(context,longFixtures,'delayed-landing');
  const rows=await evaluate('('+function(){
    return [1,2].map(page=>Array.from(document.querySelectorAll(
      '.document-body .office-page[data-document-page="'+page+'"] p[data-word-paper-text]'))
      .filter(p=>!p.closest('.word-page-story,.word-page-notes') && p.textContent.length>8)
      .map(p=>({id:p.dataset.paragraph,start:Number(p.dataset.wordFragmentStart??0),size:p.textContent.length})));
  }+')()');
  const a=rows[0].at(-1),b=rows[1].find(r=>r.id!==a.id);
  const blocks=original.blocks;
  const i=blocks.findIndex(p=>p.id===a.id),j=blocks.findIndex(p=>p.id===b.id);
  assert.ok(i>=0 && j>i);
  const first=a.start+a.size-4,second=b.start+3;
  await clickGlyph('.office-page[data-document-page="1"] p[data-paragraph='+JSON.stringify(a.id)+']',a.size-4);
  assert.equal((await cursor())?.offset,first);
  await capture('before',{a,b,i,j,first,second});
  await evaluate('('+function(){
    const request=window.fetch;
    const barrier=new Promise(resolve=>{window.returnDocxResponse=resolve});
    window.fetch=async(url,options)=>{
      if(typeof options?.body!=='string'||!options.body.includes('"action":"document.command"')) return request(url,options);
      window.fetch=request;
      const result=await request(url,options);
      window.firstWriteFinished=true;
      await barrier;
      return result;
    };
  }+')()');
  try {
    await typing('甲');
    await until(()=>evaluate('window.firstWriteFinished'),'old reply held');
    assert.equal((await status()).cursor,baseline+1);
    await clickGlyph('.office-page[data-document-page="2"] p[data-paragraph='+JSON.stringify(b.id)+']',3);
    const focus=await cursor();
    assert.equal(focus.id,b.id);
    assert.equal(focus.offset,second);
    assert.equal(focus.page,2);
    await typing('乙');
    await shot('delayed-landing-held');
  } finally {
    await evaluate('window.returnDocxResponse()');
  }
  const expected=texts(original);
  const put=(k,offset,value)=>{expected[k]=expected[k].slice(0,offset)+value+expected[k].slice(offset)};
  const verify=async (step,offset,delta)=>{
    await until(async()=> (await status()).cursor===baseline+delta,'both page edits published once');
    await until(async()=> (await cursor())?.id===b.id && (await cursor())?.offset===offset,'new caret after old response');
    await idle();
    const w=await capture(step,{first:expected[i],second:expected[j]});
    assert.deepEqual(texts(w),expected);
    assert.equal((await cursor()).id,b.id);
    assert.ok((await cursor()).visible);
    return w;
  };
  put(i,first,'甲');
  const one=expected.slice();
  put(j,second,'乙');
  const two=expected.slice();
  await verify('late reply',second+1,2);
  const prior=(await status()).revision;
  await typing('丙');
  put(j,second+1,'丙');
  await until(async()=> (await status()).revision!==prior &&
    (await word()).blocks[j].text===expected[j],'third character is in the second paragraph');
  // Adjacent typing in the second paragraph may be one undo group. The
  // first paragraph must always be a separate transaction.
  const count=(await status()).cursor-baseline;
  assert.ok(count===2 || count===3);
  const changed=await verify('continued',second+2,count);
  await shot('delayed-landing-both');
  const middle=count===3?[two]:[];
  for(const [dir,states] of [['撤销',[...middle,one,texts(original)]],['重做',[one,...middle,expected]]]) {
    for(const value of states) {
      await history(dir);
      await until(async()=> (await word()).blocks[i].text===value[i] && (await word()).blocks[j].text===value[j],dir);
      assert.deepEqual(texts(await capture(dir)),value);
    }
  }
  await reopen(changed,body+' p[data-paragraph]');
  passed('UI-E090');
}

async function copyRange({ evaluate }) {
  return evaluate('('+function(){
    const data=new DataTransfer();
    document.dispatchEvent(new ClipboardEvent('copy',{clipboardData:data,bubbles:true,cancelable:true}));
    return data.getData('text/plain').replace(/\r\n?/gu,'\n');
  }+')()');
}
async function selected({ evaluate }) {
  return evaluate('('+function(){
    const s=getSelection();
    const edge=(node,offset)=>{
      const owner=(node instanceof Element?node:node?.parentElement)?.closest('[data-paragraph]');
      if (!owner) return null;
      const r=new Range();
      r.selectNodeContents(owner);
      r.setEnd(node,offset);
      return {id:owner.dataset.paragraph,offset:Number(owner.dataset.wordFragmentStart??0)+r.toString().length};
    };
    return {anchor:edge(s.anchorNode,s.anchorOffset),focus:edge(s.focusNode,s.focusOffset),text:s.toString()};
  }+')()');
}
export async function checkSelectionReturn(context) {
  const { evaluate, until, shot, passed }=context;
  const { original, baseline, status, select, typing, capture, replay, reopen, idle, cursor }=
    await setup(context,longFixtures,'selection-return');
  const i=original.blocks.findIndex(p=>p.text==='批次 01')+1;
  assert.ok(i>0);
  const [a,b]=original.blocks.slice(i,i+2);
  const from=6,to=12;
  const text=a.text.slice(from)+'\n'+b.text.slice(0,to);
  await select(target(a.id),target(b.id),from,to,true);
  const pair=await selected(context);
  assert.deepEqual(pair.anchor,{id:b.id,offset:to});
  assert.deepEqual(pair.focus,{id:a.id,offset:from});
  const before=await status();
  const scroll=async bottom=>{
    await evaluate('('+function(selector,bottom){
      const surface=document.querySelector(selector);
      surface.scrollTop=bottom ? surface.scrollHeight : 0;
    }+')('+JSON.stringify(body)+','+bottom+')');
    await until(()=>evaluate('('+function(selector,bottom){
      const root=document.querySelector(selector), viewport=root.getBoundingClientRect();
      const pages=root.querySelectorAll('.office-page[data-document-page]');
      const page=pages[bottom?pages.length-1:0];
      const rect=page.getBoundingClientRect();
      const visible=rect.top<viewport.bottom && rect.bottom>viewport.top;
      return visible && (bottom ? root.scrollTop>0 : root.scrollTop===0);
    }+')('+JSON.stringify(body)+','+bottom+')'),'scroll to '+(bottom?'last':'first')+' page');
    await idle();
  };
  for(const step of ['selected','last','returned']){
    if(step!=='selected') await scroll(step==='last');
    const active=await selected(context);
    const copied=await copyRange(context);
    const snapshot=await status();
    await capture(step,{active,copied,expected:text});
    assert.deepEqual(active,pair);
    assert.equal(copied,text);
    for(const key of ['cursor','revision','dirty']) assert.equal(snapshot[key],before[key]);
    await shot('selection-return-'+step);
  }
  await typing('回到首段');
  const expected=texts(original);
  const merged=a.text.slice(0,from)+'回到首段'+b.text.slice(to);
  expected.splice(i,2,merged);
  await until(async()=> (await status()).cursor===baseline+1,'replace returned selection');
  await until(async()=> (await cursor())?.offset===from+4,'collapsed to replacement');
  const changed=await capture('replaced');
  assert.deepEqual(texts(changed),expected);
  await replay('撤销',original);
  await replay('重做',changed);
  await reopen(changed,body+' p[data-paragraph]');
  passed('UI-E031');
}

export const themeFocusFixtures=['docx-42-northbank-inspection-reader.docx'];
// Sample the composited color of CSS variables (including color-mix) using
// the same browser as the editor. This measures the overlay, not DOCX ink.
function appearance(selector) {
  const node=document.querySelector(selector), s=getComputedStyle(node);
  const page=node.closest('.word-print-paper')??node.closest('.office-page');
  const canvas=document.createElement('canvas');
  canvas.width=canvas.height=1;
  const ctx=canvas.getContext('2d',{willReadFrequently:true});
  const color=(...layers)=>{
    ctx.clearRect(0,0,1,1);
    for (const layer of layers) {
      ctx.fillStyle=layer;
      ctx.fillRect(0,0,1,1);
    }
    return Array.from(ctx.getImageData(0,0,1,1).data).slice(0,3);
  };
  const luminance=v=>v.reduce((y,c,i)=>{
    c/=255;
    return y+[.2126,.7152,.0722][i]*(c<=.04045?c/12.92:((c+.055)/1.055)**2.4);
  },0);
  const contrast=(a,b)=>{
    const x=luminance(a),y=luminance(b);
    return (Math.max(x,y)+.05)/(Math.min(x,y)+.05);
  };
  const pageColor=getComputedStyle(page).backgroundColor;
  const shade=s.backgroundColor;
  const paper=color('white',pageColor,shade);
  const run=node.querySelector('.word-run');
  const bar=document.querySelector('.word-selection-toolbar');
  const button=bar?.querySelector('button[aria-label="斜体"]');
  const b=bar&&getComputedStyle(bar), h=button&&getComputedStyle(button);
  const bg=b?.backgroundColor;
  const fill=bg&&color(bg,h.backgroundColor);
  return {page:pageColor,shade,ink:getComputedStyle(run??node).color,caret:s.caretColor,
    caretRatio:contrast(paper,color('white',pageColor,shade,s.caretColor)),
    toolbar:bg,border:b?.borderColor,hover:h?.backgroundColor,fill,
    iconRatio:bg&&contrast(fill,color(bg,h.backgroundColor,h.color)),
    hoverActive:button?.matches(':hover')};
}

export async function checkThemeFocus(context) {
  const { chooseWorkbenchTheme }=await import('./check-docx-visual-desktop.mjs');
  const { evaluate, mousePoint, mouseClick, call, shot, until, passed }=context;
  const { original, word, observe, capture, idle, select, status, press, record, replay, reopen }=
    await setup(context,themeFocusFixtures,'theme-shading');
  const id='word:para:00004206',p=target(id);
  const { edit }=probe(context,themeFocusFixtures[0]);
  const paint=selector=>evaluate('('+appearance+')('+JSON.stringify(selector)+')');
  const command={kind:'word.setParagraphFormat',paragraphId:id,paragraphFormat:{shading:{pattern:'clear',fill:'#FCF2D5'}}};
  await edit(command);
  await until(async()=> (await paint(p)).shade==='rgb(252, 242, 213)','authored shading');
  const changed=await word();
  const before=await status();
  const fixed=await select(p,p,0,8,true);
  assert.equal(fixed,'Selected');
  const initial=await selected(context);
  const samples=[];
  const italic='.word-selection-toolbar button[aria-label="斜体"]';
  for(const theme of ['dark','light']) {
    if(theme==='light') await chooseWorkbenchTheme(context,theme);
    await idle();
    assert.deepEqual(await selected(context),initial);
    const restored=await evaluate('!!document.querySelector(".word-selection-toolbar")?.offsetWidth');
    if (!restored) await select(p,p,0,8,true);
    await observe(italic);
    const bold='.word-selection-toolbar button[aria-label="加粗"]';
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...await mousePoint(bold)});
    const settled=async()=>{
      await idle();
      await evaluate('Promise.all(document.querySelector('+JSON.stringify(italic)+').getAnimations().map(a=>a.finished.catch(()=>{})))');
    };
    await settled();
    const normal=await paint(p);
    assert.equal(normal.hoverActive,false);
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...await mousePoint(italic)});
    await until(async()=> (await paint(p)).hoverActive,'hover italic');
    await settled();
    const hover=await paint(p);
    samples.push({theme,restored,normal,hover});
    record('theme-focus',null,samples);
    assert.equal(hover.page,'rgb(247, 249, 243)');
    assert.equal(hover.shade,'rgb(252, 242, 213)');
    assert.notDeepEqual(normal.fill,hover.fill);
    assert.ok(hover.iconRatio>=3 && normal.iconRatio>=3 && normal.caretRatio>=3,JSON.stringify(samples));
    assert.equal((await status()).revision,before.revision);
    assert.deepEqual(await selected(context),initial);
    await shot('theme-focus-'+theme);
  }
  const [dark,light]=samples.map(s=>s.hover);
  for(const key of ['page','shade','ink']) assert.equal(dark[key],light[key]);
  for(const key of ['hover','toolbar','caret','border']) assert.notEqual(dark[key],light[key]);
  const print='.word-print-preview[open]';
  await mouseClick(action('打印预览'));
  await observe(print+' .word-print-paper');
  const bg=print+' input[data-word-print-option="background"]';
  if(!await evaluate('document.querySelector('+JSON.stringify(bg)+').checked')) await mouseClick(bg);
  const printed=print+' .word-print-paper p[data-paragraph="'+id+'"]';
  await observe(printed);
  await idle();
  record('theme-preview',null,await paint(printed));
  const printSample=await until(async()=>{
    const s=await paint(printed);
    return s.page===dark.page && s.shade===dark.shade && s;
  },'print preserves authored page and paragraph shading');
  assert.equal(printSample.ink,dark.ink);
  const controls=await evaluate('Array.from(document.querySelectorAll(".word-print-preview .word-print-paper"),p=>p.querySelectorAll(".word-selection-toolbar,.word-picture-handles,.word-paragraph-grip,.word-table-handles,.word-find-outline,.word-format-marks,[data-word-selected]").length)');
  assert.ok(controls.length>0 && controls.every(n=>n===0));
  await shot('theme-focus-print');
  await press('Escape','Escape',27);
  await until(()=>evaluate('!document.querySelector(".word-print-preview[open]")'),'close print');
  await capture('same document',{samples,printSample,controls});
  assert.equal((await status()).revision,before.revision);
  await replay('撤销',original);
  await until(async()=> (await paint(p)).shade!==dark.shade,'undo has repainted the original paragraph background');
  await replay('重做',changed);
  await until(async()=> (await paint(p)).shade===dark.shade,'redo has repainted the authored shading');
  const saved=await reopen(changed,p);
  assert.match(xml(saved),/<w:shd\b[^>]*w:fill="FCF2D5"/u);
  const cold='.office-page p[data-paragraph="'+id+'"]';
  await observe(cold);
  assert.equal((await paint(cold)).shade,dark.shade);
  passed('UI-E043');
}

export const transferFixtures=['docx-46-cedar-well-input-clipboard.docx'];

const mouse=({call},type,point,buttons,modifiers=0)=>call('Input.dispatchMouseEvent',{
  type,x:point.x,y:point.y,button:'left',buttons,modifiers,...(type==='mouseMoved'?{}:{clickCount:1})});
function glyph(context,selector,offset) {
  return context.evaluate('('+function(selector,at){
    const p=document.querySelector(selector),nodes=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);
    const range=new Range();
    while(nodes.nextNode()){
      const n=nodes.currentNode;
      if (at>n.length) {at-=n.length;continue;}
      range.setStart(n,at);
      range.collapse(true);
      const b=range.getBoundingClientRect();
      return {x:b.x+.2,y:b.y+b.height/2};
    }
    throw new Error('Missing position in '+selector);
  }+')('+JSON.stringify(selector)+','+offset+')');
}
export async function checkTransferDrag(context) {
  const { until, evaluate, shot, passed }=context;
  const { original, word, select, status, capture, replay, reopen, idle }=
    await setup(context,transferFixtures,'transfer-drag');
  const index=original.blocks.findIndex(p=>p.text==='Upper transfer');
  const source=original.blocks[index],dest=original.blocks[index+1];
  assert.equal(dest.text,'Lower transfer');
  const style=p=>p.runs.flatMap(r=>r.text.split('').map(c=>[c,!!r.bold,!!r.italic,r.color??null]));
  assert.ok(style(source).every(t=>t[2]));
  const from=target(source.id),to=target(dest.id);
  const originalTexts=texts(original),insertAt=6;
  const expected=style(dest);
  expected.splice(insertAt,0,...style(source));
  for (const copy of [false,true]) {
    const effect=copy?'copy':'move';
    const prior=(await status()).cursor;
    const mods=copy?(process.platform==='darwin'?1:2):0;
    assert.equal(await select(from,from,0,source.text.length),source.text);
    const start=await glyph(context,from,4),end=await glyph(context,to,insertAt);
    await mouse(context,'mouseMoved',start,0);
    await mouse(context,'mousePressed',start,1,mods);
    await mouse(context,'mouseMoved',{x:start.x,y:start.y+10},1,mods);
    await mouse(context,'mouseMoved',end,1,mods);
    await until(()=>evaluate('document.querySelector(".document-body").dataset.wordTextDragging==='+JSON.stringify(effect)),effect);
    await shot('transfer-drag-'+effect);
    await mouse(context,'mouseReleased',end,0,mods);
    await until(async()=> (await status()).cursor===prior+1 && (await word()).blocks[index+1].text.includes(source.text),effect+' published');
    await idle();
    const changed=await capture(effect,{start,end,mods});
    const all=originalTexts.slice();
    if(!copy) all[index]='';
    all[index+1]=dest.text.slice(0,insertAt)+source.text+dest.text.slice(insertAt);
    assert.deepEqual(texts(changed),all);
    assert.deepEqual(style(changed.blocks[index+1]),expected);
    assert.deepEqual(style(changed.blocks[index]),copy?style(source):[]);
    assert.ok(await evaluate('!document.querySelector(".word-text-drop-caret")'));
    await replay('撤销',original);
    await replay('重做',changed);
    if(!copy) await replay('撤销',original);
    else {
      await reopen(changed,to);
      assert.deepEqual(style((await word()).blocks[index+1]),expected);
    }
  }
  passed('UI-E032');
}

export async function checkCrossGap(context) {
  const { evaluate, until, shot, passed, project }=context;
  const { original, status, idle, record }=await setup(context,longFixtures,'cross-gap');
  const originalBytes=readFileSync(join(project,longFixtures[0]));
  const baseline=await status();
  const frame=async n=>evaluate('new Promise(resolve=>{let count='+n+';const step=()=>--count?requestAnimationFrame(step):resolve(true);requestAnimationFrame(step)})');
  const info=await evaluate('('+function(selector){
    const surface=document.querySelector(selector), first=surface.querySelector('.office-page[data-document-page="1"]');
    const second=surface.querySelector('.office-page[data-document-page="2"]');
    const rows=p=>[...p.querySelectorAll('p[data-word-paper-text]')].filter(n=>!n.closest('.word-page-story,.word-page-notes')&&n.textContent.length>12);
    const b=surface.getBoundingClientRect();
    surface.scrollTop+=first.getBoundingClientRect().bottom-b.top-surface.clientHeight*.39;
    const ids=page=>rows(page).map(p=>p.dataset.paragraph);
    return {a:ids(first).at(-2),b:ids(second)[1],c:ids(second)[3],top:b.top,bottom:b.top+surface.clientHeight,
      gap:(first.getBoundingClientRect().bottom+second.getBoundingClientRect().top)/2};
  }+')('+JSON.stringify(body)+')');
  await idle();
  const start=await glyph(context,target(info.a),6);
  const stop=await glyph(context,target(info.b),8);
  assert.ok(start.y<info.gap && info.gap<stop.y && stop.y<info.bottom);
  const top=()=>evaluate('document.querySelector('+JSON.stringify(body)+').scrollTop');
  const log=[];
  const check=async step=>{
    const selection=await selected(context);
    const snap={step,selection,top:await top()};
    log.push(snap);
    record('cross-gap',null,{info,start,stop,log});
    return snap;
  };
  await mouse(context,'mouseMoved',start,0);
  await mouse(context,'mousePressed',start,1);
  const move=async point=>mouse(context,'mouseMoved',point,1);
  await move({x:start.x+19,y:start.y});
  await move({x:stop.x,y:info.gap});
  await move(stop);
  await idle();
  const across=await check('across');
  assert.deepEqual(across.selection.anchor,{id:info.a,offset:6});
  assert.deepEqual(across.selection.focus,{id:info.b,offset:8});
  const edge={x:stop.x,y:info.bottom-2};
  await move(edge);
  await frame(4);
  const hold=await check('hold');
  await frame(4);
  const advanced=await check('advance');
  assert.ok(hold.top>across.top && advanced.top>hold.top,JSON.stringify({across:across.top,hold:hold.top,end:advanced.top}));
  // Stop the physical edge scroll before recording a screenshot. Capturing
  // a frame can otherwise move the target out of view on slower desktops.
  await move({x:stop.x,y:info.bottom-85});
  await idle();
  await shot('cross-gap-scrolling');
  const back=await glyph(context,target(info.c),9);
  assert.ok(back.y>info.top+30 && back.y<info.bottom-95,JSON.stringify({info,back,top:advanced.top}));
  await move(back);
  await frame(3);
  const reverse=await check('back');
  await mouse(context,'mouseReleased',back,0);
  await idle();
  const end=await check('released');
  // A background Electron surface can throttle frames once the pointer is
  // released. Check elapsed time as well as two subsequent paints.
  await new Promise(resolve=>setTimeout(resolve,400));
  assert.equal(await top(),end.top);
  await idle();
  assert.equal(await top(),end.top);
  assert.equal(reverse.top,end.top);
  assert.deepEqual(end.selection.anchor,{id:info.a,offset:6});
  assert.deepEqual(end.selection.focus,{id:info.c,offset:9});
  const from=original.blocks.findIndex(p=>p.id===info.a),to=original.blocks.findIndex(p=>p.id===info.c);
  assert.ok(from>=0 && to>from);
  const paragraphs=texts(original).slice(from,to+1);
  paragraphs[0]=paragraphs[0].slice(6);
  paragraphs[paragraphs.length-1]=paragraphs.at(-1).slice(0,9);
  const copied=await copyRange(context);
  record('cross-gap',null,{info,start,stop,log,copied,paragraphs});
  assert.equal(copied,paragraphs.join('\n'));
  const after=await status();
  for(const key of ['revision','cursor','dirty']) assert.equal(after[key],baseline[key]);
  assert.deepEqual(readFileSync(join(project,longFixtures[0])),originalBytes);
  await shot('cross-gap-reversed');
  passed('UI-E030');
}

export const keepFixtures=['docx-15-paragraph-pagination.docx'];
export async function checkKeepLineLanding(context) {
  const { evaluate, resize, passed, until, shot }=context;
  const { original, cursor, idle, clickGlyph, typing, capture, record, word, replay, reopen }=
    await setup(context,keepFixtures,'keep-caret');
  const { edit }=probe(context,keepFixtures[0]);
  const index=original.blocks.findIndex(p=>p.text?.startsWith('WIDOW TAIL LINE'));
  assert.ok(index>0);
  const p=original.blocks[index],above=original.blocks[index-1];
  const offset=8,marker='设备交接前核对日期和编号。'.repeat(6);
  const line=target(p.id);
  const read=()=>evaluate('('+function(rootSelector,selector){
    const root=document.querySelector(rootSelector),frame=root.getBoundingClientRect(),s=getSelection();
    const chunks=Array.from(document.querySelectorAll(selector),p=>({
      page:Number(p.closest('[data-document-page]').dataset.documentPage),start:Number(p.dataset.wordFragmentStart??0),
      lines:p.innerText.match(/LINE \d+/g)??[],text:p.textContent
    }));
    const r=s?.rangeCount?s.getRangeAt(0).getClientRects()[0]:null;
    const out={chunks,scroll:root.scrollTop,height:frame.height,top:frame.top,bottom:frame.bottom};
    if (!r) return out;
    const x=r.left+.4,y=r.y+r.height/2;
    const pos=document.caretRangeFromPoint(x,y);
    const node=pos?.startContainer.parentElement.closest('[data-paragraph]');
    if(!node) return {...out,x,y};
    const range=new Range();
    range.selectNodeContents(node);
    range.setEnd(pos.startContainer,pos.startOffset);
    return {...out,x,y,hit:{id:node.dataset.paragraph,offset:Number(node.dataset.wordFragmentStart??0)+range.toString().length}};
  }+')('+JSON.stringify(body)+','+JSON.stringify(line)+')');
  const checkpoints=[];
  const checkpoint=async(label,expected,page)=>{
    await idle();
    const location=await read(),focus=await cursor();
    checkpoints.push({label,location,focus});
    record('keep-positions',null,checkpoints);
    assert.equal(focus?.id,p.id,label);
    assert.equal(focus.offset,expected,label);
    assert.equal(focus.page,page,label);
    assert.ok(location.y>location.top && location.y<location.bottom,label+' visible');
    assert.deepEqual(location.hit,{id:p.id,offset:expected},label);
    return capture(label,location);
  };
  await clickGlyph(line,offset);
  const home=(await cursor()).page;
  await checkpoint('initial',offset,home);
  assert.equal(checkpoints[0].location.chunks.length,2);
  await edit({kind:'word.editTextSelection',paragraphId:above.id,startOffset:6,endOffset:6,text:marker,expectedText:''});
  await until(async()=> (await cursor())?.page!==home,'widow paragraph moves to another page');
  const pushed=await checkpoint('pushed',offset,home+1);
  assert.equal(pushed.blocks[index-1].text,above.text.slice(0,6)+marker+above.text.slice(6));
  await resize(868,730);
  await checkpoint('narrow',offset,home+1);
  await shot('keep-caret-narrow');
  await typing('续');
  await until(async()=> (await word()).blocks[index].text===p.text.slice(0,offset)+'续'+p.text.slice(offset),'continued on the same line');
  const changed=await checkpoint('continued',offset+1,home+1);
  await replay('撤销',pushed);
  await checkpoint('undo typing',offset,home+1);
  await replay('撤销',original);
  await until(async()=> (await cursor())?.page===home,'undo returns to original page');
  await checkpoint('undo reflow',offset,home);
  await shot('keep-caret-origin');
  await replay('重做',pushed);
  await replay('重做',changed);
  await checkpoint('redo',offset+1,home+1);
  await reopen(changed,line);
  passed('UI-E024');
}

export const columnFixtures=['docx-10-section-columns-and-breaks.docx'];
export const sectionFixtures=['docx-11-section-caret.docx'];

export async function checkColumnSteps(context) {
  const { evaluate, shot, passed, project }=context;
  const { original, status, clickGlyph, press, idle, record }=await setup(context,columnFixtures,'column-steps');
  const path=join(project,columnFixtures[0]),bytes=readFileSync(path);
  const before=await status();
  const [start,separator,end]=original.blocks.slice(5,8);
  assert.match(start.text,/Inspect the power/u);
  assert.equal(separator.text,'\n');
  assert.match(end.text,/Column B/u);
  const points=[];
  const sample=async label=>{
    await idle();
    const active=await selected(context);
    const box=await evaluate('('+function(){
      const s=getSelection();
      const n=s.focusNode instanceof Element?s.focusNode:s.focusNode.parentElement;
      const c=n.closest('.word-column');
      const p=n.closest('[data-paragraph]');
      return {page:+p.closest('.office-page').dataset.documentPage,
        start:Number(p.dataset.wordFragmentStart??0),column:c?[...c.parentElement.children].filter(v=>v.matches('.word-column')).indexOf(c):-1,
        x:c?.getBoundingClientRect().x};
    }+')()');
    const point={label,...active,...box};
    points.push(point);
    record('column-steps',null,points);
    return point;
  };
  for(const extend of [false,true]) {
    await clickGlyph(target(start.id),start.text.length-1);
    const initial=await sample('first');
    assert.equal(initial.column,0);
    const walk=async(right,id,offset)=>{
      for(let j=0;j<9;j++) {
        const key=right?'ArrowRight':'ArrowLeft';
        await press(key,key,right?39:37,extend?8:0);
        const now=await sample((extend?'shift+':'')+key);
        if (extend) assert.deepEqual(now.anchor,initial.anchor);
        assert.ok([start.id,separator.id,end.id].includes(now.focus?.id));
        if(now.focus.id===id && now.focus.offset===offset) return now;
      }
      assert.fail('Did not cross column break');
    };
    const other=await walk(true,end.id,1);
    assert.equal(other.column,1);
    assert.equal(other.page,initial.page);
    assert.ok(other.x>initial.x);
    if(extend) assert.ok(other.text.includes(start.text.at(-1))&&other.text.includes(end.text[0]));
    await shot(extend?'column-steps-range':'column-steps-next');
    const home=await walk(false,start.id,start.text.length-1);
    assert.equal(home.column,0);
    assert.equal(home.text,'');
  }
  const after=await status();
  for(const key of ['cursor','revision','dirty']) assert.equal(after[key],before[key]);
  assert.deepEqual(readFileSync(path),bytes);
  passed('UI-E022-columns');
}

export async function checkSectionSteps(context) {
  const { evaluate, mouseClick, until, shot, passed }=context;
  const { original, word, clickGlyph, typing, status, cursor, capture, replay, reopen, idle, before }=
    await setup(context,sectionFixtures,'section-steps');
  const {edit}=probe(context,sectionFixtures[0]);
  const handle='.word-ruler-x:not([hidden]) [data-word-ruler-margin=left]:not([hidden])';
  const field='.word-centimeters input[aria-label="左（厘米）"]';
  const cm=pt=>Number((pt*2.54/72).toFixed(2));
  assert.equal(original.sections.length,2);
  const base=original.sections[0].pageLayout.margins.left;
  await mouseClick('[role=tab][data-office-tab=view]');
  if(!await evaluate('!!document.querySelector('+JSON.stringify(handle)+')')) await mouseClick(action('标尺'));
  await mouseClick('[role=tab][data-office-tab=layout]');
  // The fixture's two margins start out equal. Change only the second one
  // so that a stale ruler or a stale page settings field is detectable.
  await edit({kind:'word.setSectionLayout',sectionId:original.sections[1].id,margins:{left:90}});
  await until(async()=> (await word()).sections[1].pageLayout.margins.left===90,'differentiate sections');
  const adjusted=await word();
  const expected=texts(original);
  const steps=[];
  for(const [index,offset,value,margin] of [[4,original.blocks[4].text.length,'甲',base],[5,0,'乙',90]]){
    const p=original.blocks[index];
    const selector=target(p.id);
    await clickGlyph(selector,offset);
    assert.equal((await cursor()).offset,offset);
    const readUI=()=>evaluate('('+function(selector,handle,field){
      const node=document.querySelector(selector).closest('.office-page');
      return {left:parseFloat(getComputedStyle(node).paddingLeft),page:node.dataset.documentPage,section:node.dataset.section,
        pt:Number(document.querySelector(handle)?.ariaValueNow),cm:document.querySelector(field)?.valueAsNumber};
    }+')('+[selector,handle,field].map(t=>JSON.stringify(t)).join(',')+')');
    const matches=s=>s.pt===margin && s.cm===cm(margin) && Math.abs(s.left-margin*4/3)<.2;
    await idle();
    await capture('before '+value,{geometry:await readUI(),margin});
    await until(async()=>matches(await readUI()),'ruler and margin field for '+value);
    const prior=(await status()).cursor;
    await typing(value);
    expected[index]=expected[index].slice(0,offset)+value+expected[index].slice(offset);
    await until(async()=> (await status()).cursor===prior+1 && (await cursor())?.offset===offset+1,'single insertion at boundary');
    const bounds=await readUI();
    const changed=await capture('after '+value,{geometry:bounds,margin});
    assert.deepEqual(texts(changed),expected);
    assert.equal(changed.sections.length,2);
    assert.ok(matches(bounds));
    await shot('section-steps-'+index);
    steps.push(changed);
  }
  const earlier=await capture('same boundaries');
  for(const w of [steps[0],adjusted,original]) await replay('撤销',w);
  assert.equal((await word()).sections[1].pageLayout.margins.left,original.sections[1].pageLayout.margins.left);
  for(const w of [adjusted,...steps]) await replay('重做',w);
  const saved=await reopen(earlier,'.office-page p[data-paragraph]');
  for(const pattern of [/<w:sectPr\b/gu,/<w:br\b/gu]) assert.equal(xml(saved).match(pattern)?.length,xml(before).match(pattern)?.length);
  const cold=await word();
  assert.deepEqual(cold.sections.map(s=>s.pageLayout.margins.left),[base,90]);
  passed('UI-E022-sections');
}

export async function checkCancelDrag(context) {
  const {until,evaluate,shot,passed}=context;
  const d=await setup(context,transferFixtures,'drag-cancel');
  const source=d.original.blocks.find(p=>p.text==='Upper transfer');
  const other=d.original.blocks.find(p=>p.text==='Lower transfer');
  const sel=target(source.id);
  const before=await d.status();
  const drag=()=>evaluate('('+function(selector) {
    const root=document.querySelector(selector);
    return {kind:root.dataset.wordTextDragging??'',guides:root.querySelectorAll('.word-text-drop-caret').length,
      top:root.scrollTop,bottom:root.getBoundingClientRect().bottom,selected:getSelection().toString()};
  }+')('+JSON.stringify(body)+')');
  const released=async label=>{
    await d.idle();
    const stop=await drag();
    assert.equal(stop.kind,'');
    assert.equal(stop.guides,0);
    await evaluate('new Promise(r=>setTimeout(r,220))');
    assert.equal((await drag()).top,stop.top);
    const current=await d.status();
    assert.equal(current.revision,before.revision);
    assert.equal(current.cursor,before.cursor);
    assert.equal(current.dirty,false);
    assert.deepEqual(structure(await d.capture(label,stop)),structure(d.original));
  };
  for(const mode of ['inside','escape','edge']) {
    assert.equal(await d.select(sel,sel,0,source.text.length),source.text);
    const from=await glyph(context,sel,4);
    const to=await glyph(context,target(other.id),6);
    await mouse(context,'mouseMoved',from,0);
    await mouse(context,'mousePressed',from,1);
    let release=to;
    try {
      await mouse(context,'mouseMoved',{x:from.x+2,y:from.y+12},1);
      await mouse(context,'mouseMoved',to,1);
      await until(async()=>{const s=await drag();return s.kind==='move'&&s.guides===1},'one move guide in the destination line');
      await d.capture(mode+'-move',await drag());
      if(mode==='inside') {
        release=await glyph(context,sel,10);
        await mouse(context,'mouseMoved',release,1);
        await until(async()=>{const s=await drag();return s.kind==='invalid'&&s.guides===0},'self drop is unavailable');
        await shot('drag-cancel-self');
      } else {
        if(mode==='edge') {
          const state=await drag();
          release={x:to.x,y:state.bottom-3};
          await mouse(context,'mouseMoved',release,1);
          await until(async()=>(await drag()).top>state.top,'edge starts autoscroll');
        }
        await d.capture(mode+'-before-cancel',await drag());
        await d.press('Escape','Escape',27);
        await released(mode+'-still-held');
        await shot('drag-cancel-'+mode);
      }
    } finally {
      await mouse(context,'mouseReleased',release,0);
    }
    await released(mode+'-released');
  }
  passed('UI-E033');
}
