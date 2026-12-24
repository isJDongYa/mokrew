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
import {createHash} from 'node:crypto';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync,strFromU8} from 'fflate';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';
import {probe} from './check-docx-page-geometry-desktop.mjs';

export const book=['docx-01-operations-handbook.docx'];
export const mixed=['docx-02-mixed-sections.docx'];
export const tidal=['docx-69-tidal-intake-headers.docx'];
const page=i=>'.document-body .office-page[data-document-page="'+i+'"]';
const area=(i,side)=>page(i)+' > '+side+'[data-word-story]';
const field=i=>area(i,'footer')+' [data-word-page-field="PAGE"]';
const active='[data-word-story-active]';
const ribbon='.document-ribbon:not([hidden])';
const action=name=>ribbon+' button[aria-label="'+name+'"]';
const float='.word-page-number-actions:not([hidden])';
const floating=name=>float+' button[aria-label="'+name+'"]';
const sha=b=>createHash('sha256').update(b).digest('hex');
const q=JSON.stringify;
const values=w=>w.blocks.map(({type,text,styleId})=>[type,text,styleId]);
const sectionText=(section,side,type='default')=>section[side+'s']?.find(b=>b.type===type)?.blocks.map(p=>p.text).join('\n')??'';
export {open,page,area,field,active,ribbon,action,float,floating,sha,q,values,sectionText,measure};
async function open(context,name,key,prepare){
  const {evaluate,resize,project,mouseClick,until,call,mediaFixture}=context;
  const d=localDocxDriver(context),test=probe(context,name);
  const file=join(project,name);
  const source=join(mediaFixture,'__echoink_document_fixtures__','docx',name);
  const hash=sha(readFileSync(source));
  assert.equal(sha(readFileSync(file)),hash);
  if(prepare)test.prepare(prepare);
  const initial=readFileSync(file);
  const report={name,source:hash,initial:sha(initial),events:[]};
  const log=(label,data)=>{report.events.push({stage:label,...data});d.record(key,null,report)};
  // macOS can suspend display links for offscreen Electron windows. Allow
  // layout to settle without waiting two seconds for each background frame.
  // Each scenario still observes its target and verifies the resulting state.
  const idle=()=>evaluate(`document.fonts.ready.then(()=>new Promise(resolve=>{
    let frame,timer;
    const finish=()=>{
      clearTimeout(timer);cancelAnimationFrame(frame);
      document.body.getBoundingClientRect();resolve(true);
    };
    frame=requestAnimationFrame(()=>{frame=requestAnimationFrame(finish)});
    if(document.hidden||${process.env.MOKREW_TEST_DESKTOP_VISIBLE==='0'})timer=setTimeout(finish,220);
  }))`);
  const click=async query=>{await d.observe(query);await mouseClick(query);await idle()};
  const button=label=>click(action(label)+':enabled');
  const double=async selector=>{
    const point=await evaluate('(()=>{const n=document.querySelector('+q(selector)+');n.scrollIntoView({block:"center",behavior:"instant"});return true})()');
    assert.ok(point);
    await idle();
    const pos=await evaluate('(()=>{const r=document.querySelector('+q(selector)+').getBoundingClientRect();return {x:r.x+r.width*.5,y:r.y+r.height*.5}})()');
    for(const clickCount of [1,2])for(const type of ['mousePressed','mouseReleased'])
      await call('Input.dispatchMouseEvent',{type,button:'left',buttons:type==='mousePressed'?1:0,...pos,clickCount});
    await idle();
  };
  const enter=async(i,side,selector=area(i,side))=>{
    await double(selector);
    await d.observe(area(i,side)+active);
    await d.observe(ribbon+' [data-office-tab="story"][aria-selected="true"]');
    await idle();
  };
  const wait=async cursor=>{await until(async()=>(await d.status()).cursor===cursor,'history position '+cursor);await idle()};
  const edit=async run=>{
    const index=(await d.status()).cursor;
    await run();await wait(index+1);
  };
  const round=async(check,index=1)=>{
    const cursor=(await d.status()).cursor;
    await d.history('撤销');await wait(cursor-1);await check('undo',index-1);
    await d.history('重做');await wait(cursor);await check('redo',index);
  };
  const save=async()=>{
    const status=await d.status();
    assert.ok(status.dirty);assert.equal(sha(readFileSync(file)),report.initial);
    await test.reopen();await idle();
    const now=await d.status();
    assert.notEqual(status.id,now.id);assert.ok(!now.dirty);
    assert.equal(sha(readFileSync(source)),hash);
    const after=readFileSync(file),a=unzipSync(initial),b=unzipSync(after);
    const changed=[...new Set([...Object.keys(a),...Object.keys(b)])].filter(k=>!a[k]||!b[k]||sha(a[k])!==sha(b[k])).sort();
    report.saved=sha(after);report.changed=changed;
    log('save and reopen',{cursor:status.cursor,revision:status.revision,dirty:now.dirty});
    return {a,b,changed};
  };
  await resize(1790,1020);await d.scenario(name);
  await d.observe(page(1)+' p[data-word-paper-text]');await idle();
  const word=await d.word();
  return {d,report,word,log,idle,click,button,double,enter,edit,round,wait,save,test};
}

export const lifecycleMixed=context=>lifecycle(context,mixed[0]);
export async function lifecycle(context,fixture=book[0]){
  const single=fixture===book[0];
  const {evaluate,until,shot,passed,call}=context;
  const {d,word,log,enter,button,idle,double,edit,round,save}=await open(context,fixture,'story-session');
  const body=d.line('E0000001'),original=word.blocks.find(b=>b.id==='word:para:E0000001').text;
  const look=()=>evaluate('('+function(){
    const pages=[...document.querySelectorAll('.document-body .office-page[data-document-page]')];
    const body=pages[0].querySelector(':scope>p[data-paragraph]');
    const region=pages.flatMap(p=>[...p.querySelectorAll(':scope>.word-page-story')]);
    const editing=document.querySelector('[data-word-story-active]');
    const label=editing?.querySelector('.word-story-editor-label')?.textContent;
    const box=editing?.querySelector('.word-page-number-actions:not([hidden])');
    const field=editing?.querySelector('[data-word-page-field="PAGE"]');
    const a=field?.getBoundingClientRect(),b=box?.getBoundingClientRect();
    return {pages:pages.length,editing:editing?.dataset.wordStory,label,
      dim:Number(getComputedStyle(body).opacity),color:getComputedStyle(body).color,
      labels:region.map(r=>getComputedStyle(r,'::before').content),
      outlines:region.map(r=>getComputedStyle(r).outlineStyle),
      numbers:pages.map(p=>p.querySelector('footer [data-word-page-field="PAGE"]')?.textContent),
      activeTab:document.querySelector('.document-ribbon:not([hidden]) [role="tab"][aria-selected="true"]')?.dataset.officeTab,
      visible:!!box,tools:document.querySelectorAll('.word-story-editor-controls,.word-page-number-actions').length,
      commands:box&&[...box.querySelectorAll('button')].map(n=>n.getAttribute('aria-label')),
      anchored:b&&a&&b.bottom<=a.top+1&&a.top-b.bottom<60&&b.right>=a.left-35&&b.left<=a.right+35};
  }.toString()+')()');
  const originalHeader=sectionText(word.sections[0],'header');
  const headers=()=>evaluate('Array.from(document.querySelectorAll(".document-body .office-page[data-document-page]"),p=>({id:p.dataset.wordSection,text:p.querySelector(":scope > header p")?.textContent??""}))');
  const base=await headers();
  const start=await look();
  if(single)assert.deepEqual(start.numbers,['1','2','3','4','5','6']);
  log('baseline',start);
  const inspect=async(label,side)=>{
    const snapshot=await look(),caret=await d.cursor();
    log(label,{...snapshot,caret});
    assert.equal(snapshot.color,start.color);
    assert.deepEqual(snapshot.numbers,start.numbers);
    if(side){
      assert.equal(snapshot.activeTab,'story');
      assert.equal(snapshot.editing,side);assert.match(snapshot.label,side==='header'?/页眉/u:/页脚/u);
      assert.ok(caret?.id.includes('/'+side+'/'));
      assert.ok(snapshot.dim<.8 && snapshot.dim>0);
      assert.equal(snapshot.labels.length,start.pages*2);
      assert.ok(snapshot.labels.every(s=>s.includes('页眉')||s.includes('页脚')));
      assert.ok(snapshot.outlines.every(s=>s==='dashed'));
    }else{
      assert.equal(snapshot.dim,1);assert.equal(snapshot.tools,0);assert.equal(snapshot.editing,undefined);
      assert.ok(snapshot.labels.every(s=>s==='none'||s==='normal'));
      assert.notEqual(snapshot.activeTab,'story');
      assert.equal(await evaluate('!!document.querySelector(".document-body[data-word-story-editing]")'),false);
    }
    return snapshot;
  };
  await d.clickGlyph(body,3);
  if(single){
  const selected=await d.select(body,body,1,6,true);
  await enter(3,'footer',field(3));
  const number=await inspect('page 3 number','footer');
  assert.deepEqual(number.commands,['重新编号','页码设置','删除页码']);
  assert.ok(number.anchored);
  await shot('story-page-3-actions');
  await button('转到页眉');
  const hdr=await inspect('header on same sheet','header');
  assert.equal(hdr.visible,false);assert.equal((await d.cursor()).page,3);
  await shot('story-header-boundaries');
  await button('返回正文');
  await inspect('return to selected text');
  assert.deepEqual(await evaluate('[getSelection().direction,getSelection().toString()]'),['backward',selected]);
  }
  for(const [exit,offset] of [['button',2],['Escape',4],['body',6]]){
    await d.clickGlyph(body,offset);
    await enter(1,'header');
    await inspect('entered for '+exit,'header');
    if(exit==='button')await button('返回正文');
    if(exit==='Escape'){
      await call('Input.dispatchMouseEvent',{type:'mouseMoved',x:820,y:610});
      await d.press('Escape','Escape',27);
    }
    if(exit==='body')await double(page(1)+' > p[data-paragraph]');
    await until(()=>evaluate('!document.querySelector("[data-word-story-active]")'),'leave story via '+exit);
    await idle();
    await inspect(exit);
    const pos=await d.cursor();
    assert.equal(pos?.id,'word:para:E0000001');assert.equal(pos.offset,offset);
    await edit(()=>d.typing('甲'));
    const changed=original.slice(0,offset)+'甲'+original.slice(offset);
    await d.expect(body,changed);
    assert.equal(sectionText((await d.word()).sections[0],'header'),originalHeader);
    await d.history('撤销');await d.expect(body,original);
    await d.history('重做');await d.expect(body,changed);
    await d.history('撤销');await d.expect(body,original);
  }
  await shot('story-restored');
  await enter(1,'header');
  if(originalHeader)await d.clickGlyph(area(1,'header')+' p',0);
  const where=await d.cursor();
  assert.equal(where.offset,0);
  await edit(()=>d.typing('北湾'));
  const check=async(label,n)=>{
    const w=await d.word();
    assert.deepEqual(values(w),values(word));
    const expected=(n?'北湾':'')+originalHeader;
    assert.equal(sectionText(w.sections[0],'header'),expected);
    const heads=await headers();
    assert.deepEqual(heads,base.map(h=>h.id===base[0].id?{...h,text:expected}:h));
    const snap=await look();assert.deepEqual(snap.numbers,start.numbers);
    log(label,{heads,numbers:snap.numbers});
  };
  await check('inserted',1);await round(check);
  await shot('story-header-edited');
  const {a,b}=await save();await check('cold',1);
  assert.deepEqual(a['word/footer1.xml'],b['word/footer1.xml']);
  assert.match(strFromU8(b['word/header1.xml']),/北湾/u);
  await shot('story-header-reopened');
  if(single)passed('UI-T193','UI-T201','UI-T205');
  passed('UI-S017','UI-S031');
}

const topControl=ribbon+' input[aria-label="页眉距顶端（厘米）"]';
const bottomControl=ribbon+' input[aria-label="页脚距底端（厘米）"]';
const toCm=points=>Number((points*2.54/72).toFixed(2));
const closeTo=(actual,expected,tolerance=.22)=>assert.ok(Math.abs(actual-expected)<tolerance,actual+' vs '+expected);
const measure=({evaluate})=>evaluate('('+function(){
  return [...document.querySelectorAll('.document-body .office-page[data-document-page]')].map(p=>{
    const a=p.getBoundingClientRect(),scale=a.width/p.offsetWidth;
    const h=p.querySelector(':scope > header')?.getBoundingClientRect();
    const f=p.querySelector(':scope > footer')?.getBoundingClientRect();
    const body=p.querySelector(':scope > p,:scope > table,:scope > .word-section-flow')?.getBoundingClientRect();
    const num=p.querySelector('footer [data-word-page-field="PAGE"]');
    const point=v=>Math.round(v/scale*100)/100;
    return {section:p.dataset.wordSection,variant:p.dataset.wordStoryType,
      top:h&&point(h.top-a.top),headerEnd:h&&point(h.bottom-a.top),
      bottom:f&&point(a.bottom-f.bottom),line:num&&point(a.bottom-num.getBoundingClientRect().bottom),
      body:body&&point(body.top-a.top),number:num?.textContent,
      header:p.querySelector(':scope > header p')?.textContent,footer:p.querySelector(':scope > footer p')?.textContent};
  });
}.toString()+')()');
export const offsetsMixed=context=>offsets(context,mixed[0]);
export async function offsets(context,fixture=book[0]){
  const {evaluate,shot,valueOf,passed}=context;
  const {d,word,log,enter,idle,edit,round,save}=await open(context,fixture,'story-distances');
  await d.clickGlyph(d.line('E0000001'),2);
  await enter(1,'header');
  if(!sectionText(word.sections[0],'header')){
    await edit(()=>d.typing('北湾'));
    await context.until(async()=>(await measure(context)).every(p=>p.header==='北湾'),'synchronized header');
  }
  const current=await d.word(),layout=current.sections[0].pageLayout;
  const base=await measure(context);
  const steps=[[.94,.81],[1.2,.81],[1.3,.81],[1.3,1.1],[1.3,1.2],[2.2,1.2],[1.3,1.2]];
  const read=()=>evaluate('['+[topControl,bottomControl].map(s=>'document.querySelector('+q(s)+')?.valueAsNumber').join(',')+']');
  const check=async(stage,n)=>{
    const [top,bottom]=steps[n];
    const now=await d.word(),l=now.sections[0].pageLayout;
    if(stage!=='cold')await context.until(async()=>{
      const [h,f]=await read(),first=(await measure(context))[0];
      return h===top&&f===bottom&&first&&Math.abs(first.top-l.headerDistance*4/3)<.22
        &&Math.abs(first.bottom-l.footerDistance*4/3)<.22;
    },'both the paper and ribbon to reflect step '+n);
    await idle();
    const pages=await measure(context),controls=await read();
    log(stage,{step:n,controls,top:l.headerDistance,bottom:l.footerDistance,margins:l.margins,pages});
    assert.equal(toCm(l.headerDistance),top);assert.equal(toCm(l.footerDistance),bottom);
    if(stage!=='cold')assert.deepEqual(controls,[top,bottom]);
    assert.deepEqual(values(now),values(current));assert.deepEqual(l.margins,layout.margins);
    assert.deepEqual(now.sections.slice(1).map(s=>s.pageLayout),current.sections.slice(1).map(s=>s.pageLayout));
    assert.equal(pages.length,base.length);
    for(const [i,p] of pages.entries()){
      const b=base[i];
      assert.equal(p.section,b.section);assert.equal(p.footer,b.footer);assert.equal(p.header,b.header);
      assert.equal(p.number,b.number);
      if(p.section!==base[0].section)continue;
      closeTo(p.top-b.top,(l.headerDistance-layout.headerDistance)*4/3);
      closeTo(p.bottom-b.bottom,(l.footerDistance-layout.footerDistance)*4/3);
      closeTo(p.line-b.line,p.bottom-b.bottom);
      if(p.body!==undefined){
        assert.ok(p.body>=p.headerEnd-.1);
        closeTo(p.body,Math.max(b.body,Math.ceil(p.headerEnd)));
        if(n===5)assert.ok(p.body>b.body);
      }
    }
  };
  const step=async selector=>{
    await evaluate('document.querySelector('+q(selector)+').focus()');
    await d.press('ArrowUp','ArrowUp',38);
  };
  await check('baseline',0);
  for(const [index,change] of [
    ()=>valueOf(topControl,'1.20'),()=>step(topControl),
    ()=>valueOf(bottomControl,'1.10'),()=>step(bottomControl),
    ()=>valueOf(topControl,'2.20'),()=>valueOf(topControl,'1.30')
  ].entries()){
    await edit(change);await check('write',index+1);
    if(index===2||index===4)await shot('story-spacing-'+index);
    await round(check,index+1);
  }
  const before=await d.status();
  await valueOf(bottomControl,'400');await idle();
  assert.equal((await d.status()).cursor,before.cursor);await check('rejected 400 cm',6);
  const {a,b}=await save();await check('cold',6);
  for(const k of Object.keys(a).filter(k=>/^word\/(header|footer)\d+\.xml$/.test(k)))assert.deepEqual(a[k],b[k]);
  const xml=strFromU8(b['word/document.xml']).match(/<w:pgMar\b[^>]*>/u)[0];
  assert.match(xml,/w:header="737"/u);assert.match(xml,/w:footer="680"/u);
  await shot('story-spacing-reopened');
  if(fixture===book[0])passed('UI-T197','UI-T198');
  passed('UI-S027','UI-S028');
}

const addPages=xml=>xml.replace(/(<w:body>[\s\S]*?<\/w:p>)/u,'$1'+[2,3,4,5].map(n=>
  '<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>观测页 '+n+'</w:t></w:r></w:p>').join(''));
export const optionsMixed=context=>options(context,mixed[0]);
export async function options(context,fixture=book[0]){
  const {evaluate,until,shot,passed}=context;
  const {d,word,log,enter,button,edit,round,save,idle}=await open(context,fixture,'story-variants',fixture===mixed[0]?addPages:undefined);
  const original=sectionText(word.sections[0],'header');
  const first='首页不同',even='奇偶页不同';
  const baseline=await measure(context);
  assert.ok(baseline.filter(b=>b.section===baseline[0].section).length>=5);
  await d.clickGlyph(d.line('E0000001'),2);
  await enter(1,'header');
  const state=async()=>{
    const [location,kind,a,b]=await evaluate('['+
      'Number(document.querySelector("[data-word-story-active]")?.closest("[data-document-page]")?.dataset.documentPage),'+
      'document.querySelector("[data-word-story-active]")?.dataset.wordStoryType,'+
      [first,even].map(k=>'document.querySelector('+q(action(k))+')?.getAttribute("aria-pressed")==="true"').join(',')+']');
    return {location,kind,first:a,even:b,caret:await d.cursor()};
  };
  const verify=async(stage,n,where)=>{
    const firstOn=n>0&&n!==3,evenOn=n>=5;
    const label=n>=2?'封面':'';
    const evenText=n>=6?'偶':'';
    const oddText=(n>=7?'奇':'')+original;
    const target=p=>p===1&&firstOn?'first':evenOn&&p%2===0?'even':'default';
    const entry=v=>v==='first'?label:v==='even'?evenText:oddText;
    const snap=await d.word(),sections=snap.sections;
    assert.equal(!!sections[0].differentFirstPage,firstOn);
    assert.equal(!!snap.evenAndOddHeaders,evenOn);
    assert.deepEqual(values(snap),values(word));
    if(stage!=='cold'){
      await until(async()=>{
        const s=await state(),head=(await measure(context))[where-1];
        return s.first===firstOn&&s.even===evenOn&&head?.variant===target(where)&&(head?.header??'')===entry(target(where));
      },'paint headers after '+stage+' '+n);
      await idle();
    }
    const pages=await measure(context),s=await state();
    log(stage,{n,...s,pages});
    assert.equal(pages.length,baseline.length);
    if(stage!=='cold'){
      assert.equal(s.location,where,'keep active page after '+stage+' '+n);
      assert.equal(s.kind,target(where));
      assert.equal(s.caret?.page,where);
      assert.equal(s.caret.id,sections[0].id+'/header/'+target(where)+'/0');
    }
    for(const [i,p] of pages.entries()){
      if(p.section!==sections[0].id)continue;
      assert.equal(p.variant,target(i+1));
      assert.equal(p.header??'',entry(p.variant));
      if(p.variant==='default')assert.equal(p.footer,baseline[i].footer);
    }
    assert.equal(sectionText(sections[0],'header'),oddText);
    assert.equal(sectionText(sections[0],'header','even'),evenText);
    assert.equal(sectionText(sections[0],'header','first'),label);
    for(let i=1;i<sections.length;i++)for(const type of ['default','first','even']){
      const owned=word.sections[i].headers?.some(h=>h.type===type&&!h.inherited);
      if(!owned&&sectionText(sections[i],'header',type))assert.ok(sections[i].headers.find(h=>h.type===type).inherited);
      assert.equal(sectionText(sections[i],'header',type),sectionText(owned?word.sections[i]:sections[i-1],'header',type));
    }
  };
  await verify('initial',0,1);
  const act=async(n,where,run)=>{
    await edit(run);
    const check=(stage,j)=>verify(stage,j,where);
    await check('write',n);await round(check,n);
  };
  await act(1,1,()=>button(first));
  await act(2,1,()=>d.typing('封面'));
  await shot('story-cover');
  await act(3,1,()=>button(first));
  await shot('story-cover-off');
  await act(4,1,()=>button(first));
  await enter(2,'header');
  await act(5,2,()=>button(even));
  await act(6,2,()=>d.typing('偶'));
  await shot('story-even');
  await enter(3,'header');
  if(original)await d.clickGlyph(area(3,'header')+' p',0);
  await act(7,3,()=>d.typing('奇'));
  await shot('story-odd');
  const {b}=await save();await verify('cold',7);
  assert.match(strFromU8(b['word/settings.xml']),/w:evenAndOddHeaders/u);
  assert.match(strFromU8(b['word/document.xml']),/w:titlePg/u);
  await shot('story-variants-reopened');
  passed('UI-S024','UI-S025');
}

export async function restart(context){
  const {d,word,enter,button,idle,log,click,edit,round,save}=await open(context,mixed[0],'story-restart');
  const {evaluate,shot,passed,until}=context;
  await d.clickGlyph(d.line('E0000001'),2);
  const view=()=>evaluate('('+function(){
    return [...document.querySelectorAll('.document-body .office-page[data-document-page]')].map(p=>({
      physical:Number(p.dataset.documentPage),section:p.dataset.wordSection,
      total:p.querySelector('footer [data-word-page-field="NUMPAGES"]')?.textContent,
      number:p.querySelector('footer [data-word-page-field="PAGE"]')?.textContent,
      text:p.querySelector('footer p')?.textContent,
    }));
  }.toString()+')()');
  const initial=await view();
  assert.equal(initial.length,3);
  assert.deepEqual(initial.map(p=>p.number),['1',undefined,'3']);
  log('baseline',{initial});
  await enter(2,'footer');
  const commands=['首页不同','插入总页数','20','','12'];
  const check=async(stage,n)=>{
    const w=await d.word(),start=n===3?20:n===5?12:undefined;
    const numbers=['1',n?String(start??2):undefined,String((start??2)+1)];
    const section=w.sections[1];
    assert.deepEqual(values(w),values(word));
    assert.equal(section.pageLayout.pageNumberStart,start);
    assert.equal(w.sections[0].pageLayout.pageNumberStart,undefined);
    assert.equal(w.sections[2].pageLayout.pageNumberStart,undefined);
    assert.equal(!!section.differentFirstPage,!n);
    const match=async()=>{
      const p=await view();
      return p.length===3&&p.every((item,i)=>item.number===numbers[i]&&item.total===(n>1?'3':undefined));
    };
    try{await until(match,'field calculation '+stage+' '+n)}
    finally{log(stage,{n,start,pages:await view()})}
    await idle();
    const pages=await view();
    assert.deepEqual(pages.map(p=>p.physical),[1,2,3]);
    assert.deepEqual(pages.map(p=>p.section),initial.map(p=>p.section));
    for(const [i,p] of pages.entries())if(n||i!==1)assert.ok(p.text.includes('Echo Ink QA'));
  };
  const number=async start=>{
    const selector='.form-popover input[type=number]';
    if(!(await evaluate('!!document.querySelector('+q(float)+')')))await click(field(2));
    await click(floating('重新编号'));
    await d.observe(selector);
    await evaluate('(()=>{const f=document.querySelector('+q(selector)+');f.value='+q(start)+';f.dispatchEvent(new Event("input",{bubbles:true}));f.form.requestSubmit()})()');
  };
  for(const [i,label] of commands.entries()){
    await edit(()=>i<2?button(label):number(label));
    await check('write',i+1);await round(check,i+1);
    if(i===2||i===3)await shot(i===2?'story-number-20':'story-number-continue');
  }
  const {a,b}=await save();await check('cold',5);
  assert.doesNotMatch(strFromU8(a['word/footer1.xml']),/NUMPAGES/u);
  assert.match(strFromU8(b['word/footer1.xml']),/NUMPAGES/u);
  const sections=strFromU8(b['word/document.xml']).match(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/gu);
  assert.equal(sections.length,3);assert.match(sections[1],/w:pgNumType\b[^>]*w:start="12"/u);
  assert.doesNotMatch(sections[0]+sections[2],/w:pgNumType\b[^>]*w:start=/u);
  await shot('story-number-cold');
  passed('UI-T202');
}

export const paperMenuMixed=context=>paperMenu(context,mixed[0]);
export async function paperMenu(context,fixture=book[0]){
  const {d,word,enter,button,idle,log,click,edit,round,save}=await open(context,fixture,'story-paper-menu');
  const {evaluate,shot,passed,until,call}=context;
  const margin=active+' .word-story-margin';
  const layout=margin+' button[aria-label="段落布局"]';
  const arrow=margin+' button[aria-label="段落布局菜单"]';
  const insert=active+' .word-paper-number-trigger';
  const dialog='.word-paper-numbers',styles='.word-paper-number-styles';
  const pop='.menu[role="menu"]:has([aria-label="隐藏段落布局按钮"])';
  const selected=ribbon+' [role=tab][aria-selected=true]';
  const exists=query=>evaluate('!!document.querySelector('+q(query)+')');
  const escape=async query=>{
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',x:1500,y:320});
    await d.press('Escape','Escape',27);await until(async()=>!await exists(query),'dismiss '+query);await idle();
  };
  const region=area(1,'header');
  const original=sectionText(word.sections[0],'header');
  await d.clickGlyph(d.line('E0000001'),3);await enter(1,'header');
  if(original)await d.clickGlyph(region+' p',3);
  const before=await d.status(),pos=await d.cursor();
  assert.ok(pos?.id.endsWith('/header/default/0'));
  const rect=selector=>evaluate('(()=>{const a=document.querySelector('+q(selector)+').getBoundingClientRect();return {x:a.x,y:a.y,w:a.width,h:a.height}})()');
  const caret=await evaluate('(()=>{let r=getSelection().getRangeAt(0).getBoundingClientRect();if(!r.height)r=document.querySelector("[data-word-story-active] p").getBoundingClientRect();return {x:r.left,y:r.top,w:1,h:r.height}})()');
  const panel=async(selector,label)=>{
    await d.observe(selector);await idle();
    const box=await rect(selector);
    const overlap=box.x<caret.x+caret.w&&box.x+box.w>caret.x&&box.y<caret.y+caret.h&&box.y+box.h>caret.y;
    log(label,{caret,box,overlap,owner:await d.cursor()});assert.ok(!overlap);
  };
  const points=[await rect(layout),await rect(arrow),await rect(insert)];
  await click(arrow);await panel(pop,'layout menu');
  assert.ok(await exists(pop+' [aria-label="清除段落布局"]'));
  await shot('story-paper-margin');
  await escape(pop);
  await click(layout);await d.observe(selected+'[data-office-tab="paragraph-layout"]');
  await d.observe('.word-paragraph-overlay:not([hidden]) [data-word-layout-handle="leftIndent"]:not([hidden])');
  await shot('story-paper-layout');
  await escape('.word-paragraph-overlay:not([hidden]) [data-word-layout-handle="leftIndent"]:not([hidden])');
  const story=ribbon+' [role=tab][data-office-tab="story"]';
  if(!await exists(story+'[aria-selected=true]'))await click(story);
  await click(insert);await panel(dialog,'numbers');
  assert.equal(await evaluate('document.querySelectorAll(".word-paper-numbers [data-position]").length'),5);
  assert.deepEqual(await evaluate('Array.from(document.querySelectorAll(".word-paper-numbers input"),n=>n.value)'),['document','following','section']);
  await click(dialog+' button[aria-label="页码样式"]');
  await panel(styles,'styles');await shot('story-paper-numbers');
  await escape(styles);assert.ok(await exists(dialog));
  await escape(dialog);assert.ok(await exists(region+active));
  assert.deepEqual(await d.cursor(),pos);
  assert.equal((await d.status()).revision,before.revision);
  await button('返回正文');await idle();
  assert.equal(await exists('.word-story-margin,.word-paper-number-trigger,.word-paper-numbers,.word-paper-number-styles'),false);
  log('exit',{points,caret:await d.cursor()});
  for(const p of points){
    for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',
      {type,button:'left',buttons:type==='mousePressed'?1:0,x:p.x+p.w/2,y:p.y+p.h/2,clickCount:1});
    await idle();
    assert.equal(await exists(active+',.word-paper-numbers,.word-story-margin,.word-paper-number-trigger,'+pop),false);
  }
  assert.equal((await d.status()).cursor,before.cursor);
  await d.clickGlyph(d.line('E0000001'),2);await enter(1,'header');
  await click(insert);await d.observe(dialog);
  await click(dialog+' [data-position="right"]');
  await click(dialog+' input[aria-label="本节"]');
  await edit(()=>click(dialog+' button[aria-label="确定"]'));
  const check=async(stage,n)=>{
    const snapshot=await d.word();
    const numbers=()=>evaluate('Array.from(document.querySelectorAll(".document-body .office-page[data-document-page]"),p=>p.querySelector("header [data-word-page-field=PAGE]")?.textContent??"")');
    const expected=fixture===book[0]?Array.from({length:6},(_,i)=>n?String(i+1):''):[n?'1':'','',''];
    await until(async()=>q(await numbers())===q(expected),'new header page numbers '+stage);
    const numbersByPage=await numbers();
    log(stage,{numbersByPage,headers:snapshot.sections.map(s=>sectionText(s,'header'))});
    assert.deepEqual(values(snapshot),values(word));
    for(const [index,s] of snapshot.sections.entries()){
      assert.equal(sectionText(s,'footer'),sectionText(word.sections[index],'footer'));
      if(index)assert.equal(sectionText(s,'header'),sectionText(word.sections[index],'header'));
      else assert.ok(sectionText(s,'header').startsWith(original));
    }
  };
  await check('insert',1);await round(check);
  await shot('story-paper-number-confirm');
  const {a,b}=await save();await check('cold',1);
  assert.deepEqual(a['word/footer1.xml'],b['word/footer1.xml']);
  assert.match(strFromU8(b['word/header1.xml']),/w:jc\b[^>]*w:val="right"/u);
  passed('UI-S018');
}

export async function paperSpan(context){
  const {d,word,enter,idle,log,click,edit,round,save}=await open(context,book[0],'story-following');
  const {evaluate,shot,passed,until}=context;
  await d.clickGlyph(d.line('E0000001'),2);await enter(2,'header');
  const papers=()=>evaluate('Array.from(document.querySelectorAll(".document-body .office-page[data-document-page]"),p=>[p.dataset.section,p.querySelector("header [data-word-page-field=PAGE]")?.textContent??"",p.querySelector("footer [data-word-page-field=PAGE]")?.textContent,p.querySelector(":scope>p[data-paragraph]")?.textContent??p.querySelector(":scope>p")?.textContent])');
  const original=await papers();log('initial',{original});
  await click(active+' .word-paper-number-trigger');
  const menu='.word-paper-numbers ';
  await click(menu+'input[aria-label="本页及之后"]:enabled');
  await click(menu+'[data-position="left"]');
  await shot('story-paper-following');
  await edit(()=>click(menu+'button[aria-label="确定"]'));
  const check=async(stage,n)=>{
    const w=await d.word();
    const text=w=>values(w).filter(([,t])=>t?.trim());
    try{await until(async()=>((await papers()).some(p=>p[1]))===!!n,'paint following pages')}
    finally{log(stage,{pages:await papers(),sections:w.sections.length,count:w.blocks.length})}
    await idle();
    assert.equal(w.sections.length,n+1);
    assert.deepEqual(text(w),text(word));
    const pages=await papers();
    assert.equal(pages.length,original.length);
    for(const [i,p] of pages.entries()){
      assert.equal(p[0],'word:section:'+Number(i>0&&!!n));
      assert.equal(p[1],i>0&&n?String(i+1):'');assert.equal(p[2],String(i+1));
      assert.equal(p[3],original[i][3]);
    }
  };
  await check('insert',1);await round(check);
  await shot('story-paper-after');
  const {a,b}=await save();await check('cold',1);
  assert.deepEqual(a['word/footer1.xml'],b['word/footer1.xml']);
  passed('story-page-forward');
}

export async function paperLayout(context){
  const {d,word,enter,button,idle,log,click,edit,round,save}=await open(context,mixed[0],'story-label-layout');
  const {evaluate,shot,passed,until,valueOf}=context;
  await d.clickGlyph(d.line('E0000001'),2);await enter(1,'header');
  const margin=active+' .word-story-margin ';
  const layout=margin+'button[aria-label="段落布局"]',arrow=margin+'button[aria-label="段落布局菜单"]';
  const owner=area(1,'header')+' p';
  const x=()=>evaluate('document.querySelector('+q(page(1)+' > header p')+').getBoundingClientRect().left');
  await d.clickGlyph(owner,5);
  const initial=await x(),title=sectionText(word.sections[0],'header');
  await click(layout);
  const input=ribbon+' input[aria-label="整体左缩进 (pt)"]';
  await d.observe(input);
  const check=async(stage,n)=>{
    const w=await d.word(),p=w.sections[0].headers.find(h=>h.type==='default').blocks[0];
    const indent=n===1?12:n===3?18:0;
    assert.deepEqual(values(w),values(word));assert.equal(p.text,title);
    const view=async()=>({x:await x(),indent:p.paragraphFormat?.leftIndent,caret:await d.cursor()});
    try{await until(async()=>Math.abs((await x())-initial-indent*4/3)<.5,'paper left indent '+indent)}
    finally{log(stage,{n,...await view()})}
    assert.equal(p.paragraphFormat?.leftIndent??0,indent);
  };
  await edit(()=>valueOf(input,'12'));await check('indent',1);await round(check);
  await shot('story-margin-indent');
  const openTab=async()=>{
    const tab=ribbon+' [data-office-tab="story"]';
    if(!await evaluate('!!document.querySelector('+q(tab+'[aria-selected=true]')+')'))await click(tab);
    await d.observe(arrow);
  };
  await openTab();
  await click(arrow);
  await edit(()=>click('.menu button[aria-label="清除段落布局"]:enabled'));await check('cleared',2);await round(check,2);
  await click(layout);await d.observe(input);await edit(()=>valueOf(input,'18'));await check('again',3);await round(check,3);
  await openTab();
  const revision=(await d.status()).revision;
  await click(arrow);await click('.menu button[aria-label="隐藏段落布局按钮"]');
  assert.equal(await evaluate('!!document.querySelector('+q(margin.trim())+')'),false);
  await button('返回正文');await idle();await enter(1,'header');await d.observe(arrow);
  assert.equal((await d.status()).revision,revision);
  const {a,b}=await save();await check('cold',3);
  for(const k of ['word/document.xml','word/footer1.xml','word/header2.xml','word/header3.xml','word/header4.xml'])assert.deepEqual(a[k],b[k]);
  assert.match(strFromU8(b['word/header1.xml']),/w:left="360"/u);
  passed('story-paragraph-layout');
}
