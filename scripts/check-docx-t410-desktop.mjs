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
import { readFileSync, statSync } from 'node:fs';
import { join } from 'node:path';
import { useMacInput } from './check-pdf-ime-desktop.mjs';
import { localDocxDriver } from './check-docx-visual-desktop.mjs';

export const t410Fixtures = ['docx-01-operations-handbook.docx','docx-06-content-controls.docx','docx-71-spillway-textbox-dispatch.docx'];
const body='.document-body', ribbon='.document-ribbon:not([hidden])';
const digest = path => createHash('sha256').update(readFileSync(path)).digest('hex');
const glyphs = p => (p.runs ?? []).flatMap(run=>[...run.text].map(char=>({
  char,family:run.fontFamily,east:run.eastAsiaFont,size:run.fontSize,bold:!!run.bold,italic:!!run.italic,color:run.color,
})));
const cells = w => w.blocks.find(b=>b.type==='table').rows[1].cells;
const box = w => w.blocks.find(b=>b.drawingId==='73').box.paragraphs[0];
const cases = [
  {id:'body',file:0,read:w=>w.blocks[4],near:w=>w.blocks[5]},
  {id:'cell',file:0,read:w=>cells(w)[0].blocks[0],near:w=>cells(w)[1].blocks[0]},
  {id:'control',file:1,read:w=>w.blocks.find(b=>b.parentContentControlId && b.text.includes('开始')),near:w=>w.blocks[0]},
  {id:'box',file:2,read:box,near:w=>w.blocks[1]},
];

export async function nativeChinese(context,helper,{id,sel,offset,phase,prior,read,check,record}) {
  const {call,desktopPid,evaluate,ui,until,shot}=context;
  const trace=()=>evaluate('window.t410Events');
  const evidence={phase,offset,sel};
  await call('Page.bringToFront');
  await evaluate(`(()=>{
    window.t410Events=[];
    window.t410Observer?.abort();
    window.t410Observer=new AbortController();
    const editor=${ui(sel)}.closest('[data-word-paper-editor]');
    for (const type of ['compositionstart','compositionupdate','compositionend','input']) {
      editor.addEventListener(type,e=>window.t410Events.push({type,data:e.data,inputType:e.inputType,trusted:e.isTrusted}),
        {capture:true,signal:window.t410Observer.signal});
    }
  })()`);
  try {
    evidence.restoredInput=await useMacInput(helper,desktopPid,async send=>{
      const focused=()=>evaluate(`document.hasFocus() && document.activeElement===${ui(sel)}.closest('[data-word-paper-editor]') &&
        ${ui(sel)}.contains(getSelection().focusNode)`);
      evidence.focus=await evaluate('({active:document.activeElement.outerHTML.slice(0,320),paper:document.activeElement.matches(".document-body[data-word-paper-editor]"),focused:document.hasFocus(),selection:getSelection().focusNode?.parentElement.outerHTML.slice(0,200),offset:getSelection().focusOffset})');
      await until(focused,'native focus stays on '+id+' '+phase);
      await send('compose');
      await until(async()=>(await trace()).some(e=>e.type==='compositionupdate' && e.trusted && /zhong ?wen/iu.test(e.data)),'trusted Pinyin composition');
      const marked=await until(()=>evaluate(`(()=>{
        const p=${ui(sel)};
        const walker=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);
        while (walker.nextNode()) {
          const match=/zhong ?wen/iu.exec(walker.currentNode.data);
          if (!match) continue;
          const range=new Range();
          range.setStart(walker.currentNode,match.index);
          range.setEnd(walker.currentNode,match.index+match[0].length);
          const rect=range.getBoundingClientRect();
          return {writingMode:getComputedStyle(p).writingMode,text:p.textContent,marked:match[0],rect:rect.toJSON(),outerHeight,innerHeight,innerWidth};
        }
      })()`),'marked text inside '+id);
      evidence.marked=marked;
      assert.equal(marked.text,prior.slice(0,offset)+marked.marked+prior.slice(offset));
      assert.ok(marked.rect.width>0 && marked.rect.height>0 && marked.rect.right>0 && marked.rect.left<marked.innerWidth &&
        marked.rect.bottom>0 && marked.rect.top<marked.innerHeight,'visible marked range '+id);
      await check();
      // CGWindow bounds and DOM client rects are both in logical points without CDP device emulation.
      const windows=JSON.parse(await send('geometry'));
      evidence.windows=windows;
      const main=windows.filter(w=>w.target).sort((a,b)=>b.bounds.Width*b.bounds.Height-a.bounds.Width*a.bounds.Height)[0];
      assert.ok(main,'native editor window');
      const left=main.bounds.X+marked.rect.left, top=main.bounds.Y+marked.outerHeight-marked.innerHeight+marked.rect.top;
      const right=left+marked.rect.width, bottom=top+marked.rect.height;
      evidence.textEdge={left,top,right,bottom};
      const candidates=windows.filter(w=>w!==main && w.bounds.Width>100 && w.bounds.Height>10 && w.bounds.Height<200);
      // macOS places candidates alongside vertical text, and below or above horizontal text.
      const match=candidates.find(({bounds:b})=>marked.writingMode.startsWith('vertical')
        ? b.Y<=bottom+32 && b.Y+b.Height>=top-32 && Math.min(Math.abs(b.X-right),Math.abs(b.X+b.Width-left))<=48
        : b.X<=right+32 && b.X+b.Width>=left-32 && Math.min(Math.abs(b.Y-bottom),Math.abs(b.Y+b.Height-top))<=48);
      assert.ok(match,JSON.stringify({id,phase,textEdge:evidence.textEdge,candidates}));
      evidence.candidate=match;
      await shot('t410-'+id+'-native-'+phase);
      assert.ok(await focused());
      await send(phase==='cancel'?'cancel':'confirmFirst');
      const entered=phase==='cancel'?'':'中文';
      await until(async()=>(await trace()).some(e=>e.type==='compositionend' && e.data===entered),'native composition ends '+phase);
      await until(async()=>await read()===prior.slice(0,offset)+entered+prior.slice(offset),'native candidate placed inside '+id);
      if (phase==='cancel') await check();
      else assert.equal((await trace()).filter(e=>e.trusted && e.type==='input' && e.inputType==='insertCompositionText' && e.data===entered).length,1);
    });
  } finally {
    evidence.events=await trace();
    await evaluate('window.t410Observer.abort()');
    record('t410-'+id+'-native-'+phase,undefined,evidence);
  }
}

export async function checkDocxT410(context) {
  const {resize,mouseClick,ui,call,evaluate,shot,passed,until,saveDocument,reopenSavedOffice,project,toggleMax,mediaFixture}=context;
  const {scenario,line,word,command,record,roundtrip,observe,status,press,clickGlyph,typing,cursor,history}=localDocxDriver(context);
  const compose=text=>call('Input.imeSetComposition',{text,selectionStart:text.length,selectionEnd:text.length});
  const pause=()=>evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
  const nativeHelper=process.env.MOKREW_TEST_DESKTOP_VISIBLE==='1' && process.env.MOKREW_DOCX_MACOS_IME_HELPER;
  if (nativeHelper) {
    assert.ok(process.platform==='darwin' && context.desktopPid,'native T410 needs the isolated macOS desktop');
    await call('Emulation.clearDeviceMetricsOverride');
  } else await resize(1760,980);
  for (const [i,{id,file,read,near}] of cases.entries()) {
    const name=t410Fixtures[file], source=join(mediaFixture,'__echoink_document_fixtures__','docx',name);
    const copy=join(project,name), hash=digest(source);
    assert.notEqual(statSync(copy).ino,statSync(source).ino);
    if(i===0 || i>1){
      if(i)await toggleMax(false);
      assert.equal(digest(copy),hash);
      await scenario(name);
    } else {
      await mouseClick('button.document-mode[aria-label="编辑"]');
      await observe(body+'[data-word-paper-editor]');
    }
    if (id==='control') {
      const plain=body+' [data-word-control-id$=":700"]';
      await clickGlyph(plain,2);
      if (!nativeHelper) { await compose('quxiao');await compose('');await pause() }
      assert.equal(await evaluate(ui(plain)+'.textContent'),'NB-012');
      await observe(ribbon+' input[aria-label="字号"]:disabled');
      await clickGlyph(line('E0000001'),3);
      await command('富文本控件');
      const title='.form-popover [aria-label="标题"]';
      await observe(title);
      await context.valueOf(title,'组字复核');
      await context.valueOf('.form-popover [aria-label="初始内容"]','开始结束');
      await mouseClick('.form-popover form button[type=submit]');
      await context.waitForForm();
      const added=w=>w.contentControls.some(c=>c.title==='组字复核');
      await until(async()=>added(await word()),'insert native rich text control');
      await roundtrip(w=>!added(w),added);
    }
    const base=await word(), p=read(base), neighbors=glyphs(near(base)), original=glyphs(p);
    const sel=id==='box'?body+' [data-word-text-box="73"] .word-text-box-paragraph':body+' p[data-paragraph="'+p.id+'"]';
    console.log(id,sel,p.text.slice(0,16));
    await observe(sel);
    await clickGlyph(sel,2,id==='box'?[1,2]:[1]);
    if (id==='box') await clickGlyph(sel,2);
    await mouseClick(ribbon+' [data-office-tab=home]');
    await clickGlyph(sel,2);
    await pause();
    assert.ok(await evaluate('document.activeElement.matches(".document-body[data-word-paper-editor]") && '+ui(sel)+'.contains(getSelection().focusNode)'),'the editing host owns the first keystroke in '+id);
    const initial=await status(), start=await cursor(), before=digest(copy);
    const text=()=>evaluate(ui(sel)+'.textContent');
    const marker=nativeHelper?'中文':['正文甲','单元乙','控件丙','框内丁'][i];
    const tail=nativeHelper?'中文':'续';
    const expected=p.text.slice(0,2)+marker+p.text.slice(2);
    const native=async (phase,prior,offset,count)=>nativeChinese(context,nativeHelper,{
      id,sel,phase,prior,offset,record,read:text,
      check:async()=>{
        assert.equal(read(await word()).text,prior);
        assert.equal((await status()).cursor,initial.cursor+count);
        assert.equal(digest(copy),before);
      },
    });
    if (nativeHelper) {
      assert.equal(start.offset,2);
      await native('cancel',p.text,2,0);
      await native('first',p.text,2,0);
      await until(async()=>read(await word()).text===expected && (await status()).cursor===initial.cursor+1,'first native candidate committed');
    } else {
      await compose('quxiao');await compose('');await pause();
      assert.equal(await text(),p.text);
      assert.equal((await status()).cursor,initial.cursor);
      await compose(marker);
      await until(async()=>await text()===expected,'paper shows marked text');
      assert.equal(read(await word()).text,p.text);
      assert.equal((await status()).cursor,initial.cursor);
      await shot('t410-'+id+'-marked');
    }
    const combo=async (field,input,value)=>{
      const control=ribbon+' input[aria-label="'+field+'"]:enabled';
      const query='.word-font-combo-menu input[aria-label="'+input+'"]';
      await observe(control);
      await mouseClick(control);
      await observe(query);
      await until(()=>evaluate('document.activeElement==='+ui(query)),'focus '+input);
      await typing(value);
      // Wait through the ribbon refresh and popup reposition before accepting the value.
      await pause();
      await pause();
      assert.ok(await evaluate('document.activeElement==='+ui(query)),field+' keeps focus after a delayed confirmation');
      await press('Enter','Enter',13);
      await until(()=>evaluate('!'+ui(query)),'close '+field);
      await pause();
      const display = await evaluate(`Array.from(document.querySelectorAll('.document-ribbon .word-font-combo input')).map(n=>[n.ariaLabel,n.value])`);
      console.log(id,field,JSON.stringify({display,caret:await cursor()}));
    };
    await combo('字号','输入字号','18');
    assert.equal(read(await word()).text,expected);
    await combo('字体','筛选字体','Georgia');
    const bold=ribbon+' button[aria-label="加粗"]:enabled';
    if(await evaluate(ui(bold)+'.ariaPressed!=="true"'))await mouseClick(bold);
    await pause();
    assert.equal((await status()).cursor,initial.cursor+1);
    assert.equal(digest(copy),before);
    if (nativeHelper) await native('formatted',expected,2+marker.length,1);
    else { await compose('xu');await typing('续') }
    const final=p.text.slice(0,2)+marker+tail+p.text.slice(2);
    await until(async()=>await text()===final,'continue typing '+id);
    await until(async()=>(await status()).cursor===initial.cursor+2,'two composition transactions');
    const landing=await cursor();
    console.log(id,JSON.stringify({start,landing,added:glyphs(read(await word())).slice(2,6)}));
    assert.equal(landing.id,start.id);
    assert.equal(landing.offset,start.offset+4);
    const inspect=(w)=>{
      const current=read(w), value=glyphs(current);
      assert.equal(current.text,final);
      assert.deepEqual(glyphs(near(w)),neighbors);
      assert.deepEqual([...value.slice(0,2),...value.slice(6)],original);
      for (const glyph of value.slice(2+marker.length,6)) {
        assert.equal(glyph.size,18);
        assert.equal(glyph.family,'Georgia');
        assert.equal(glyph.bold,true);
      }
      return value.slice(2,6);
    };
    const added=inspect(await word());
    await shot('t410-'+id+'-applied');
    for (const [action,value] of [['撤销',expected],['撤销',p.text],['重做',expected],['重做',final]]) {
      await history(action);
      await until(async()=>read(await word())?.text===value,'composition history '+id+' '+action);
    }
    assert.deepEqual(inspect(await word()),added);
    await saveDocument();
    await reopenSavedOffice(name,body);
    const reloaded=await word();
    assert.deepEqual(inspect(reloaded),added);
    if(id==='cell')assert.ok(reloaded.blocks[4].text.includes(nativeHelper?'中文中文':'正文甲续'));
    // Read mode paints shapes as drawing previews. Re-enter the paper editor
    // to inspect runs inside the original text box.
    if(id==='box'){
      await mouseClick('button.document-mode[aria-label="编辑"]');
      await observe(body+'[data-word-paper-editor]');
    }
    await observe(sel);
    assert.equal(await text(),final);
    await evaluate(ui(sel)+'.scrollIntoView({block:"center"})');
    await shot('t410-'+id+'-opened');
    assert.equal(hash,digest(source));
    record('t410-'+id,name,{hash,before,after:digest(copy),sel,start,landing,final,added,neighbors,native:!!nativeHelper});
  }
  passed('DOCX-T-410');
}
