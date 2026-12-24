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
import {strFromU8,unzipSync} from 'fflate';
import {useMacInput} from './check-pdf-ime-desktop.mjs';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';

export const bodyFiles=['docx-46-cedar-well-input-clipboard.docx'];
export const regionFiles=['docx-21-valve-handover-table-layout.docx','docx-39-west-reach-calibration-release.docx','docx-71-spillway-textbox-dispatch.docx'];
const paper='.document-body[data-word-paper-editor]';
const paragraph=id=>'.document-body p[data-paragraph="word:para:000046'+id+'"]';
const body=paragraph('02'),rich=paragraph('03');
const q=JSON.stringify;
async function setup(c,file) {
  const {evaluate,call,until,shot,desktopPid,project,mediaFixture}=c;
  const d=localDocxDriver(c);
  const helper=process.env.MOKREW_DOCX_MACOS_IME_HELPER;
  assert.ok(helper && process.platform==='darwin' && process.env.MOKREW_TEST_DESKTOP_VISIBLE==='1');
  await call('Emulation.clearDeviceMetricsOverride');
  await d.scenario(file);
  await call('Page.bringToFront');
  const bytes=()=>readFileSync(join(project,file));
  const original=readFileSync(join(mediaFixture,'__echoink_document_fixtures__','docx',file));
  assert.deepEqual(bytes(),original);
  const trace=()=>evaluate('window.testWordInput');
  const records=[];
  const native=async run=>useMacInput(helper,desktopPid,run);
  const probe=async(send,sel,tag,spell='compose')=>{
    await until(()=>evaluate('document.hasFocus() && document.activeElement.matches('+q(paper)+') && document.querySelector('+q(sel)+').contains(getSelection().focusNode)'),'focused '+tag);
    const before=await d.status();
    const initial=await evaluate('(()=>{window.testWordInput=[];window.paperEvents?.abort();window.paperEvents=new AbortController();'+
      'for(const type of ["compositionstart","compositionend","compositionupdate","keydown","beforeinput","input","focusout"])document.querySelector('+q(paper)+')'+
      '.addEventListener(type,e=>testWordInput.push({type,data:e.data,key:e.key,isTrusted:e.isTrusted,inputType:e.inputType}),{capture:true,signal:paperEvents.signal});'+
      'const s=getSelection();return {selection:s.toString(),direction:s.direction}})()');
    const previous=await d.text(sel);
    const rec={tag,spell,previous,initial,revision:before.revision,cursor:before.cursor};
    records.push(rec);
    await send(spell);
    const marked=await until(async()=>(await trace()).findLast(e=>e.type==='compositionupdate' && e.isTrusted && e.data?.replace(/\s/g,'')===(spell==='compose'?'zhongwen':spell))?.data,'native marked text '+tag);
    assert.equal((await d.status()).cursor,before.cursor);
    assert.equal((await d.status()).revision,before.revision);
    const ink=await evaluate('(()=>{const p=document.querySelector('+q(sel)+'),w=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);'+
      'const value='+q(marked)+';while(w.nextNode()){const n=w.currentNode,i=n.data.indexOf(value);if(i<0)continue;const r=new Range();'+
      'r.setStart(n,i);r.setEnd(n,i+value.length);const css=getComputedStyle(n.parentElement);return {rect:r.getBoundingClientRect().toJSON(),'+
      'color:css.color,weight:css.fontWeight,screenX,screenY,innerHeight,outerHeight,page:p.closest("[data-document-page]").dataset.documentPage,scroll:p.closest(".document-body").scrollTop}}})()');
    assert.ok(ink,tag);
    const windows=JSON.parse(await send('geometry'));
    const main=windows.filter(w=>w.target).sort((a,b)=>b.bounds.Width*b.bounds.Height-a.bounds.Width*a.bounds.Height)[0];
    const x=main.bounds.X+ink.rect.x, y=main.bounds.Y+ink.outerHeight-ink.innerHeight+ink.rect.y;
    const candidate=windows.find(w=>{
      const b=w.bounds;
      return w!==main && b.Width>100 && b.Height>10 && b.Height<200 &&
        b.X<=x+ink.rect.width+32 && b.X+b.Width>=x-32 &&
        Math.min(Math.abs(b.Y-y-ink.rect.height),Math.abs(b.Y+b.Height-y))<=48;
    });
    Object.assign(rec,{marked,ink,windows,x,y,candidate});
    assert.ok(candidate,q({x,y,windows}));
    await shot(tag+'-marked');
    return rec;
  };
  async function end(send,sel,rec,key) {
    await send(key);
    const e=await until(async()=>(await trace()).find(e=>e.type==='compositionend'),'end '+key);
    rec.confirm=key;rec.committed=e.data;rec.trace=await trace();
    assert.equal(rec.trace.filter(e=>e.type==='compositionend').length,1);
    if(key==='cancel') {
      await d.expect(sel,rec.previous);
      await until(()=>evaluate('getSelection().toString()==='+q(rec.initial.selection)+'&&getSelection().direction==='+q(rec.initial.direction)+'&&document.activeElement.matches('+q(paper)+')'),'restore selection and focus');
      assert.equal((await d.status()).revision,rec.revision);
    } else {
      assert.ok(e.data);
      await until(async()=>(await d.status()).cursor===rec.cursor+1,'exactly one transaction');
    }
    await shot(rec.tag+'-end');
    return e.data;
  }
  async function history(sel,before,after){
    await d.expect(sel,after);
    await d.history('撤销');await d.expect(sel,before);
    await d.history('重做');await d.expect(sel,after);
  }
  const save=async(sel,tag)=>{
    assert.deepEqual(bytes(),original);
    await c.saveDocument();
    const parts=unzipSync(bytes()),old=unzipSync(original);
    for(const k of ['word/styles.xml','word/_rels/document.xml.rels'])assert.deepEqual(parts[k],old[k]);
    await c.reopenSavedOffice(file,sel);
    await c.shot(tag+'-reopened');
    assert.deepEqual(readFileSync(join(mediaFixture,'__echoink_document_fixtures__','docx',file)),original);
    d.record(tag,file,records);
    return strFromU8(parts['word/document.xml']);
  };
  return {...d,native,probe,end,trace,historyOnly:d.history,history,save,records};
}

export async function checkModeReturn(c){
  const d=await setup(c,bodyFiles[0]);
  const before=await d.text(body);
  const control=mode=>'button.document-mode[aria-label="'+mode+'"]';
  await d.clickGlyph(body,8);
  const start=await d.cursor();
  await d.native(async send=>{
    const rec=await d.probe(send,body,'e011-exit');
    await c.evaluate('(()=>{for(const type of ["mousemove","pointerdown","mousedown","click"]) document.addEventListener(type,e=>testWordInput.push({type,at:performance.now(),target:e.target.closest("button")?.ariaLabel}),{signal:paperEvents.signal,capture:true});})()');
    const changeMode=async name=>{
      if(process.env.MOKREW_DOCX_NATIVE_POINTER!=='1')return c.mouseClick(control(name));
      const {x,y}=await c.mousePoint(control(name));
      const frame=rec.windows.filter(w=>w.target).sort((a,b)=>b.bounds.Height-a.bounds.Height)[0].bounds;
      await send('click:'+Math.round(frame.X+x)+':'+Math.round(frame.Y+rec.ink.outerHeight-rec.ink.innerHeight+y));
    };
    await changeMode('只读');
    await d.observe('.document-reading-controls:not([hidden])');
    d.record('e011-dispatch',null,{before,text:await d.text(body),events:await d.trace(),after:await d.status().then(s=>[s.cursor,s.revision,s.dirty])});
    await d.expect(body,before);
    rec.trace=await d.trace();
    for (let i=0;i<15;i++){
      rec.reader=JSON.parse(await send('geometry'));
      if(!rec.reader.some(w=>w.bounds.Width>100&&w.bounds.Height>10&&w.bounds.Height<200))break;
      await new Promise(done=>setTimeout(done,90));
    }
    d.record('e011-reading',null,rec);
    assert.ok(!rec.reader.some(w=>w.bounds.Width>100&&w.bounds.Height>10&&w.bounds.Height<200),q(rec.reader));
    assert.equal((await d.status()).cursor,rec.cursor);
    await c.shot('e011-reader');
    await changeMode('编辑');await d.observe(paper);
    await c.until(async()=>{const cur=await d.cursor();return cur?.id===start.id && cur.offset===start.offset},'same insertion point');
    // Do not click again or introduce a pause. The restored caret must work
    // on the first keyboard event after the mode change.
    const second=await d.probe(send,body,'e011-resume');
    assert.equal(await d.end(send,body,second,'confirmFirst'),'中文');
    assert.equal(second.trace.find(e=>e.type==='compositionupdate'&&e.isTrusted)?.data,'z');
    assert.equal(second.cursor,rec.cursor);
    assert.equal(second.previous,before);
    second.restored=start;
  });
  const after=before.slice(0,start.offset)+'中文'+before.slice(start.offset);
  await d.history(body,before,after);
  await d.save(body,'e011');
  await d.expect(body,after);
  c.passed('UI-E011');
}

export async function checkReplacement(c){
  const d=await setup(c,bodyFiles[0]);
  const before=await d.text(body), original=await d.word();
  const at=before.indexOf('bravo');
  assert.ok(at>0);
  await d.clickGlyph(body,at+1);
  const choose=async()=>{assert.equal(await d.select(body,body,at,at+5,true),'bravo')};
  await choose();
  let after;
  await d.native(async send=>{
    const rec=await d.probe(send,body,'e002-reverse','jiaojie');
    assert.equal(rec.initial.direction,'backward');
    await send('candidateDown');await send('candidateUp');
    assert.equal((await d.status()).cursor,rec.cursor);
    await d.end(send,body,rec,'cancel');
    for(const key of ['confirm','confirmFirst','confirmReturn']){
      const item=await d.probe(send,body,'e003-'+key);
      assert.equal(item.initial.selection,'bravo');
      const value=await d.end(send,body,item,key);
      if(key==='confirmReturn')assert.match(value,/^(中文|zhong ?wen)$/u);
      else assert.equal(value,'中文');
      after=before.replace('bravo',value);
      await d.history(body,before,after);
      assert.equal((await d.word()).blocks.length,original.blocks.length);
      if(key!=='confirmReturn'){
        await d.historyOnly('撤销');
        await d.expect(body,before);
        await choose();
      }
    }
  });
  await d.save(body,'e002-003');
  await d.expect(body,after);
  assert.equal((await d.word()).blocks.length,original.blocks.length);
  c.passed('UI-E002','UI-E003');
}
export async function checkStyled(c){
  const d=await setup(c,bodyFiles[0]);
  const before=await d.text(rich);
  const at=before.indexOf('keep')+4;
  assert.ok(at>4);
  const styles=()=>c.evaluate('(()=>{const w=document.createTreeWalker(document.querySelector('+q(rich)+'),NodeFilter.SHOW_TEXT);'+
    'const result=[];while(w.nextNode()){const s=getComputedStyle(w.currentNode.parentElement);'+
    'for(const ch of w.currentNode.data)result.push([ch,s.color,s.fontWeight])}return result})()');
  const prior=await styles();
  assert.equal(prior[at-1][2],'700');
  assert.notEqual(prior[0][2],'700');
  await d.clickGlyph(rich,at);
  await d.native(async send=>{
    const rec=await d.probe(send,rich,'e005-styled','jiaodui');
    assert.deepEqual([rec.ink.color,rec.ink.weight],prior[at-1].slice(1));
    const key=process.env.MOKREW_DOCX_TEST_JIAODUI_KEY||'confirmFirst';
    assert.ok(['confirmFirst','candidateSecond','candidateThird'].includes(key));
    assert.equal(await d.end(send,rich,rec,key),'校对');
  });
  const after=before.slice(0,at)+'校对'+before.slice(at);
  const expected=[...prior.slice(0,at),...Array.from('校对',v=>[v,...prior[at-1].slice(1)]),...prior.slice(at)];
  await d.expect(rich,after);
  assert.deepEqual(await styles(),expected);
  await d.historyOnly('撤销');await d.expect(rich,before);assert.deepEqual(await styles(),prior);
  await d.historyOnly('重做');await d.expect(rich,after);assert.deepEqual(await styles(),expected);
  d.records.push({prior,expected});
  await d.save(rich,'e005');
  await d.expect(rich,after);
  assert.deepEqual(await styles(),expected);
  c.passed('UI-E005');
}

export async function checkRegions(c){
  for (const [i,name] of regionFiles.entries()) {
    if (i) await c.toggleMax(false);
    const d=await setup(c,name);
    const tag=['e006','e007','e008'][i];
    const first='.document-body [data-text-box-story="7"][data-text-box-sequence="0"]';
    const second='.document-body [data-text-box-story="7"][data-text-box-sequence="1"]';
    const watcher='.document-body [data-word-text-box="73"] .word-text-box-paragraph';
    const id=await c.evaluate(i===0?
      '[...document.querySelectorAll(".document-body [data-word-cell] p[data-paragraph]")].find(p=>p.textContent.includes("Inspection stage"))?.dataset.paragraph':
      i===1?'document.querySelector(\'.document-body [data-word-fill-control][aria-label="Operator instructions"]\')?.dataset.wordControlId':
      '[...document.querySelectorAll('+q(second+' [data-paragraph]')+')].find(p=>p.textContent.startsWith("Archive prior"))?.dataset.paragraph');
    assert.ok(id,tag);
    const cell='.document-body [data-word-cell] p[data-paragraph='+q(id)+']';
    const page=i===0?await c.evaluate(c.ui(cell)+'.closest("[data-document-page]").dataset.documentPage'):null;
    const sel=i===0?'.document-body [data-document-page="'+page+'"] [data-word-cell] p[data-paragraph='+q(id)+']':i===1?
      '.document-body [data-word-control-id='+q(id)+']':second+' [data-paragraph='+q(id)+']';
    // Repeated table headings move between pages on reflow. Compare the
    // source of every other cell once, independently of its page occurrences.
    const siblingText=async()=>!i?(await d.word()).blocks.filter(b=>b.type==='table').flatMap(b=>b.rows.flatMap(row=>row.cells.flatMap(cell=>
      cell.blocks.filter(p=>p.id!==id).map(p=>[p.id,p.text,p.styleId])))):
      c.evaluate('(()=>{const active=document.querySelector('+q(sel)+');return [...document.querySelectorAll('+
      q(i===1?'.document-body [data-word-control-id],.document-body p[data-paragraph]':first+','+watcher)+
      ')].filter(p=>!p.contains(active)&&!active.contains(p)&&(!active.dataset.paragraph||p.dataset.paragraph!==active.dataset.paragraph)).map(p=>p.textContent)})()');
    const neighbors=await siblingText();
    assert.ok(neighbors.length && (i!==2||neighbors.some(s=>s.includes('Watcher'))));
    const original=await d.text(sel), at=[2,4,6][i];
    const control='.document-body [data-word-fill-control][aria-label="Operator instructions"]';
    await d.clickGlyph(i===1?control:sel,at);
    const caret=await d.cursor();
    assert.equal(caret.offset,at);
    await d.native(async send=>{
      const rec=await d.probe(send,sel,tag+'-cancel');
      await d.end(send,sel,rec,'cancel');
      const pick=await d.probe(send,sel,tag+'-accept');
      assert.equal(await d.end(send,sel,pick,'confirmFirst'),'中文');
    });
    const edited=original.slice(0,at)+'中文'+original.slice(at);
    d.record(tag+'-commit',null,{original,edited,actual:await d.text(sel),caret,after:await d.cursor()});
    await d.expect(sel,edited);
    const point=await d.cursor();
    assert.equal(point.id,caret.id);assert.equal(point.offset,at+2);
    if(i===1)await d.press('ArrowRight','ArrowRight',39);
    const where=at+2+Number(i===1);
    const fresh=edited.slice(0,where)+'OK'+edited.slice(where);
    await d.typing('OK');
    await d.expect(sel,fresh);
    const end=await d.cursor();
    assert.equal(end.id,caret.id);
    assert.equal(end.offset,where+2);
    assert.deepEqual(await siblingText(),neighbors);
    await d.history(sel,edited,fresh);
    d.records.push({original,edited,fresh,caret,point,end,neighbors});
    const xml=await d.save(i===0?'table[data-word-table]':i===1?sel:second,tag);
    if (i===1)assert.match(xml,/Operator instructions(?:(?!<\/w:sdt>)[\s\S])*?中文/u);
    if (i===2) {
      assert.match(xml,/<[\w.-]+:txbx id="7">[\s\S]*?中文OK[\s\S]*?<\/[\w.-]+:txbx>/u);
      assert.match(xml,/<[\w.-]+:linkedTxbx id="7" seq="1"\s*\/>/u);
    }
    await c.mouseClick('button.document-mode[aria-label="编辑"]');await d.observe(paper);
    await d.expect(sel,fresh);
    assert.deepEqual(await siblingText(),neighbors);
    if(!i)assert.ok(await c.evaluate('[...document.querySelectorAll('+q(cell)+')].every(p=>p.textContent==='+q(fresh)+')'));
    await c.evaluate('document.querySelector('+q(sel)+').scrollIntoView({block:"center"})');
    await c.shot(tag+'-editor');
    c.passed('UI-'+tag.toUpperCase());
  }
}

export async function checkZoom(c){
  const d=await setup(c,bodyFiles[0]);
  const sel=paragraph('12');
  const zoom='.word-status-tools input[data-zoom]';
  const panel='.office-properties:not([hidden])';
  const shown=()=>c.evaluate('!!document.querySelector('+q(panel)+')?.offsetWidth');
  const scale=()=>c.evaluate(c.ui(zoom)+'.value');
  const previous=await d.text(sel);
  assert.ok(previous.startsWith('Final note'));
  const original=await d.status();
  for(const withPane of [false,true,false]){
    if(await shown()!==withPane){
      await c.mouseClick('.document-ribbon:not([hidden]) [data-office-tab=view]');
      await c.mouseClick('.document-ribbon:not([hidden]) button[aria-label="属性窗格"]');
      await c.until(async()=>await shown()===withPane,'sidebar visible '+withPane);
    }
    for(const fit of [true,false]){
      if(fit){
        await d.command('页宽');
        await c.until(()=>c.evaluate('(()=>{const p=document.querySelector('+q(sel)+');return Math.abs(p.closest(".document-body").clientWidth-p.closest(".office-page").getBoundingClientRect().width)<70})()'),'fit the page width');
      }else{
        await c.valueOf(zoom,'200%');
        await c.until(async()=>await scale()==='200%','enlarged page');
      }
      await c.until(()=>c.evaluate('!document.querySelector(".office-command-search")'),'command search closed');
      await c.until(()=>c.evaluate('!document.querySelector(".backdrop,.office-group-popup")'),'zoom command releases the paper');
      await c.evaluate('document.fonts.ready.then(()=>new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r))))');
      await c.evaluate(c.ui(sel)+'.scrollIntoView({block:"center",inline:"nearest"})');
      await c.evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
      await c.evaluate('(()=>{window.hitEvents=[];window.hitWatch?.abort();window.hitWatch=new AbortController();for(const type of ["focusin","focusout","pointerdown","pointerup","click","selectionchange"])document.addEventListener(type,e=>hitEvents.push([type,e.target?.outerHTML?.slice(0,180),document.activeElement?.outerHTML?.slice(0,96),getSelection().focusOffset]),{capture:true,signal:hitWatch.signal})})()');
      const point=await d.clickGlyph(sel,8);
      await c.evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
      d.record('e004-'+d.records.length+'-events',null,await c.evaluate('window.hitEvents'));
      d.record('e004-'+d.records.length+'-hit',null,{point,selection:await c.evaluate('(()=>{const s=getSelection(), e=document.activeElement;return {active:e.outerHTML.slice(0,108),matches:e.matches(".document-body"),anchor:s.anchorNode?.parentElement.outerHTML.slice(0,202),focus:s.focusNode?.parentElement.outerHTML.slice(0,202),offset:s.focusOffset,direction:s.direction,value:s.toString()}})()')});
      await c.shot('e004-'+d.records.length+'-caret');
      const caret=await c.until(()=>d.cursor(),'click the last line after changing zoom');
      assert.equal(caret.offset,8);
      const tag='e004-'+d.records.length;
      await d.native(async send=>{
        const rec=await d.probe(send,sel,tag);
        rec.caret=caret;
        rec.sidebar=await shown();
        assert.equal(rec.sidebar,withPane);
        rec.zoom=await scale();
        assert.ok(rec.ink.scroll>0);
        await d.end(send,sel,rec,'cancel');
      });
    }
  }
  assert.equal((await d.status()).revision,original.revision);
  assert.equal((await d.status()).cursor,original.cursor);
  d.record('e004',null,d.records);
  c.passed('UI-E004');
}

export const reflowFiles=['docx-08-long-document-breaks.docx'];
export async function checkReflow(c) {
  const file=reflowFiles[0],d=await setup(c,file);
  const para=w=>w.blocks.find(b=>b.text?.startsWith('长段落开始'));
  const original=para(await d.word());
  const sel='.document-body p[data-paragraph='+q(original.id)+']';
  const fragment=page=>'.document-body [data-document-page="'+page+'"] p[data-paragraph='+q(original.id)+']';
  const fragments=()=>c.evaluate('[...document.querySelectorAll('+q(sel)+')].map(p=>({page:Number(p.closest("[data-document-page]").dataset.documentPage),from:Number(p.dataset.wordFragmentStart||0),size:p.textContent.length}))');
  const at=async(offset,text)=>{
    await d.expect(sel,text);
    const cursor=await c.until(async()=>{
      const caret=await d.cursor();
      return caret?.id===original.id && caret.offset===offset && caret.visible && caret;
    },'visible logical caret at '+offset);
    assert.equal(para(await d.word()).text,text);
    return {cursor,fragments:await fragments()};
  };
  const initial=await fragments();
  d.record('e010-fragments',null,initial);
  assert.ok(initial.length>1);
  const seam=initial[1].from, pos=seam-1;
  assert.ok(pos>original.runs[0].text.length && initial[0].size===seam);
  await d.clickGlyph(fragment(initial[0].page),pos);
  const before=original.text;
  const insert=s=>before.slice(0,pos)+s+before.slice(pos);
  const first=insert('中文'), shortened=insert('中'), after=insert('中继续');
  const states=[await at(pos,before)];
  await d.native(async send=>{
    async function commit(spell,key,text) {
      const current=states.at(-1).cursor;
      const line=fragment(current.page);
      const rec=await d.probe(send,line,key,spell);
      rec.start=current;
      assert.equal(+rec.ink.page,current.page);
      assert.equal(await d.end(send,line,rec,'confirmFirst'),text);
    }
    await commit('compose','e010-cross','中文');
    states.push(await at(pos+2,first));
    d.record('e010-landed',null,states);
    assert.ok(states.at(-1).cursor.page>states[0].cursor.page);
    assert.ok(states.at(-1).fragments[1].from<seam+2);
    await d.press('Backspace','Backspace',8);
    states.push(await at(pos+1,shortened));
    await commit('jixu','e010-continue','继续');
    states.push(await at(pos+3,after));
  });
  d.record('e010-states',null,states);
  const style=r=>[r.fontSize,r.fontFamily,r.color,!!r.bold,!!r.italic,!!r.underline];
  const check=async()=>{
    const p=para(await d.word());
    assert.equal(p.text,after);
    const styled=p.runs.flatMap(r=>Array.from(r.text,()=>style(r)));
    const expected=original.runs.flatMap(r=>Array.from(r.text,()=>style(r)));
    expected.splice(pos,0,...Array(3).fill(style(original.runs[1])));
    assert.deepEqual(styled,expected);
  };
  await check();
  for(const expected of [shortened,first,before]){
    await d.historyOnly('撤销');await d.expect(sel,expected);
  }
  for(const expected of [first,shortened,after]){
    await d.historyOnly('重做');await d.expect(sel,expected);
  }
  await at(pos+3,after);
  await d.save(sel,'e010');
  await d.expect(sel,after);
  await check();
  assert.deepEqual(await fragments(),states.at(-1).fragments);
  c.passed('UI-E010');
}
