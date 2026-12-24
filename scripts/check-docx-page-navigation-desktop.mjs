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
// Check reading controls against the physical pages, the actual DOM selection
// and a separate full print preview. Neither view setting should dirty the AST.
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';
import {mixed,sha,q,values} from './check-docx-story-paper-desktop.mjs';
import {facing,longBook} from './check-docx-view-ribbon-desktop.mjs';
export const labelled=[...mixed,...facing],edges=[...longBook,...mixed];
const bar='.document-reading-controls:not([hidden])';
const page='.office-center .document-body .office-page[data-document-page]';
const controls=bar+' .page-controls:has(> .pdf-total)';
const field=controls+' > input[type=number]';
const target=selector=>'document.querySelector('+q(selector)+')';
async function readOnly(c,name,key){
  const d=localDocxDriver(c),file=join(c.project,name);
  const digest=sha(readFileSync(file)),source=join(c.mediaFixture,'__echoink_document_fixtures__','docx',name);
  assert.equal(digest,sha(readFileSync(source)));
  const report={key,name,digest,events:[]};
  const log=(stage,info)=>{report.events.push({stage,...info});d.record(key,null,report)};
  await c.resize(1670,1000);await c.openOffice(name,page);await d.observe(field);
  const idle=()=>c.evaluate('document.fonts.ready.then(()=>new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(()=>r(true)))))');
  await idle();
  const status=await d.status(),word=await d.word();
  const shot=stage=>c.shot(key+'-'+stage);
  const check=async()=>{
    assert.deepEqual(values(await d.word()),values(word));
    const end=await d.status();
    assert.equal(status.revision,end.revision);assert.equal(status.cursor,end.cursor);assert.ok(!end.dirty);
    assert.equal(sha(readFileSync(file)),digest);assert.equal(sha(readFileSync(source)),digest);
    log('unchanged',{revision:end.revision,digest,cursor:end.cursor});
  };
  return {d,log,idle,shot,check,word};
}
export async function turnSheets(c){
  for(const [i,name] of labelled.entries()){
    if(i)await c.toggleMax(false);
    const t=await readOnly(c,name,'turn-'+i);
    const labels=await c.evaluate('Array.from(document.querySelectorAll('+q(page)+'),p=>p.dataset.pageLabel)');
    const count=labels.length;assert.ok(count>=3);
    const previous=controls+' > button:first-child',next=controls+' > .pdf-total + button';
    const state=async(expected,stage)=>{
      await t.idle();
      const current=await c.evaluate('('+function(controls){
        const root=document.querySelector(controls),box=root.querySelector('input'),span=root.querySelector('.word-page-label');
        return {previous:root.querySelector('button:first-child').disabled,next:root.querySelector('.pdf-total + button').disabled,
          number:box.valueAsNumber,max:+box.max,hint:box.getAttribute('aria-description'),label:span.hidden?'':span.textContent};
      }+')('+q(controls)+')');
      t.log(stage,{expected,current,labels});
      assert.equal(current.number,expected);assert.equal(current.max,count);
      assert.equal(current.previous,expected===1);assert.equal(current.next,expected===count);
      const value=labels[expected-1];
      assert.equal(current.label,value===String(expected)?'':value);
      assert.ok(current.hint.includes('实际页序 '+expected+' / '+count));
      if(current.label)assert.ok(current.hint.includes('文档页码 '+value));
      return current;
    };
    await state(1,'initial');
    for(let n=2;n<=count;n++){
      await c.mouseClick(next);await state(n,'next '+n);await t.shot('page-'+n);
    }
    for(let n=count-1;n>=1;n--){await c.mouseClick(previous);await state(n,'back '+n)}
    const enter=async raw=>{
      await c.mouseClick(field);await c.evaluate(target(field)+'.select()');
      await t.d.typing(String(raw));await t.d.press('Enter','Enter',13);
    };
    for(const [raw,n] of [[count+10,count],[-2,1],[2,2]]){
      await enter(raw);await state(n,'enter '+raw);
    }
    if(i){
      for(const label of ['xix','XXXI']){
        const n=labels.indexOf(label)+1;assert.ok(n>1);
        await enter(n);await state(n,'restart '+label);await t.shot('restart-'+label);
      }
    }
    await t.check();
  }
  c.passed('UI-T291');
}

const stack='.document-pages[data-word-pages]';
const fold=bar+' button[aria-label="折叠页间白边"]';
async function boundary(c,t,stage){
  const state=await c.evaluate('('+function(query){
    const [a,b]=document.querySelectorAll(query),pane=a.closest('.document-body');
    const compact=!!a.closest('[data-word-trim-whitespace]');
    const bottom=n=>{
      const box=n.getBoundingClientRect();
      return box.bottom-(compact?Math.max(0,parseFloat(getComputedStyle(n).paddingBottom)-4)*box.width/n.offsetWidth:0);
    };
    pane.scrollTop+=bottom(a)-pane.getBoundingClientRect().top-pane.clientHeight*.72;
    const x=a.getBoundingClientRect().left+12,y=bottom(a)-2;
    const inspect=(root,last)=>{
      const candidates=[...root.querySelectorAll('p[data-paragraph]')].filter(p=>p.textContent.trim()&&!p.closest('header,footer'));
      const p=last?candidates.at(-1):candidates[0];
      const walk=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);
      let text=walk.nextNode();while(text&&!text.data.trim())text=walk.nextNode();
      const r=document.createRange(),offset=last?0:Math.min(3,text.length-1);
      r.setStart(text,offset);r.setEnd(text,offset+1);
      const box=r.getBoundingClientRect();
      return {x:box.left+.25,y:box.top+box.height*.5,id:p.dataset.paragraph,word:text.data.slice(offset,offset+3)};
    };
    const stories=Array.from(document.querySelectorAll(query),p=>[p.querySelector('header')?.textContent,p.querySelector('footer')?.textContent]);
    return {x,y,compact,stories,scroll:pane.scrollHeight,first:inspect(a,true),last:inspect(b,false)};
  }+')('+q(page)+')');
  await t.idle();t.log(stage,{state});return state;
}
async function dragAcross(c,t,stage,point){
  const {first,last}=point;
  const press=(type,p,buttons=1)=>c.call('Input.dispatchMouseEvent',{type,button:'left',x:p.x,y:p.y,buttons,clickCount:1});
  await press('mousePressed',first);
  for(let i=1;i<=8;i++)await press('mouseMoved',{x:first.x+(last.x-first.x)*i/8,y:first.y+(last.y-first.y)*i/8});
  await press('mouseReleased',last,0);await t.idle();
  const state=await c.evaluate(`(()=>{
    const s=getSelection(),owner=n=>{
      const e=n instanceof Element?n:n.parentElement;
      return [e.closest('[data-document-page]')?.dataset.documentPage,e.closest('[data-paragraph]')?.dataset.paragraph];
    };
    return {start:owner(s.anchorNode),end:owner(s.focusNode),text:s.toString()};
  })()`);
  t.log(stage,{state});assert.deepEqual(state.start,['1',first.id]);assert.deepEqual(state.end,['2',last.id]);
  assert.ok(state.text.trim().length>3);await t.shot(stage);return state;
}
async function preview(c,t,stage){
  await c.mouseClick(bar+' button[aria-label="打印预览"]');
  const selector='.word-print-preview[open] .word-print-paper';
  await t.d.observe(selector);await t.idle();
  const report=await c.evaluate('('+function(query){
    return Array.from(document.querySelectorAll(query),paper=>({
      width:paper.offsetWidth,height:paper.offsetHeight,body:paper.textContent,
      headers:Array.from(paper.querySelectorAll('header,footer'),n=>n.textContent),
    }));
  }+')('+q(selector)+')');
  assert.ok(report.length&&report[0].body.length>20&&report[0].width>0);
  t.log(stage,{report});await t.shot(stage);await t.d.press('Escape','Escape',27);await t.idle();
  return report;
}
async function edgeDouble(c,t,point){
  const {x,y}=point;
  await c.call('Input.dispatchMouseEvent',{type:'mouseMoved',x,y});
  await c.until(()=>c.evaluate(target(stack)+'.hasAttribute("data-word-whitespace-edge")'),'page edge hit');
  for(const clickCount of [1,2])for(const type of ['mousePressed','mouseReleased']){
    await c.call('Input.dispatchMouseEvent',{type,x,y,button:'left',buttons:type==='mousePressed'?1:0,clickCount});
  }
  await t.idle();
}
export async function paperEdges(c){
  for(const [i,name] of edges.entries()){
    if(i)await c.toggleMax(false);
    const t=await readOnly(c,name,'edges-'+i);
    const initial=await boundary(c,t,'full');assert.ok(!initial.compact&&initial.stories[0][1]?.trim());
    if(i)assert.ok(initial.stories.some(row=>row[0]?.trim()));
    const range=await dragAcross(c,t,'full-range',initial);
    const printed=await preview(c,t,'full-print');
    await edgeDouble(c,t,await boundary(c,t,'before fold'));
    const shortened=await boundary(c,t,'folded');
    assert.ok(shortened.compact&&shortened.scroll<initial.scroll);
    assert.deepEqual(await dragAcross(c,t,'folded-range',shortened),range);
    assert.deepEqual(await preview(c,t,'folded-print'),printed);
    await edgeDouble(c,t,await boundary(c,t,'before unfold'));
    const restored=await boundary(c,t,'restored');assert.deepEqual(restored,initial);
    await t.shot('restored');
    for(const on of [true,false]){
      await c.mouseClick(fold);await t.idle();
      assert.equal((await boundary(c,t,'button '+on)).compact,on);
    }
    await t.check();
  }
  c.passed('UI-T292');
}
