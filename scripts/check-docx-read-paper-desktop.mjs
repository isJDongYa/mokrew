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
import { setupWordRibbon } from './check-docx-top-desktop.mjs';
import { installMemoryClipboard } from './docx-memory-clipboard.mjs';

export const readPaperFixtures=['docx-16-character-formatting.docx'];
const digest=path=>createHash('sha256').update(readFileSync(path)).digest('hex');
const ribbon='.document-ribbon:not([hidden]) ';

function point(selector,offset) {
  const p=document.querySelector(selector);
  const walker=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);
  while(walker.nextNode()){
    const run=walker.currentNode;
    if(run.parentElement.closest('[aria-hidden=true],[contenteditable=false]'))continue;
    if(offset>run.length){offset-=run.length;continue}
    const range=new Range();
    range.setStart(run,offset);
    range.collapse(true);
    const rect=range.getBoundingClientRect();
    return {x:rect.left,y:rect.top+rect.height/2};
  }
}

// FL-33. Hold two real layout reports at the renderer boundary. Deliver the
// obsolete one last, after the fresh layout has been read through the agent.
export async function checkSelectionRace(context) {
  const {host,workspace,activeDocument,evaluate,until,shot,passed,saveDocument,reopenSavedOffice}=context;
  const {word,p,select,clickGlyph,status,history,record,name}=await setupWordRibbon(context,readPaperFixtures[0]);
  const initial=await word(),a=initial.blocks[4],b=initial.blocks[5];
  const q='.document-body p[data-paragraph="'+b.id+'"]';
  const from=7,to=9;
  const expected=[a.text.slice(from),b.text.slice(0,to)];
  const range={start:{paragraphId:a.id,offset:from},end:{paragraphId:b.id,offset:to}};
  const events=[];
  const invoke=async(action,input)=>{
    let r=await host.runtime.dispatch('tool.invoke',{workspace:workspace.id,name:action,input:{id:await activeDocument(),...input}});
    if(r.detailResource)r=JSON.parse(host.runtime.resources.bytes(r.detailResource).toString());
    if(!r.ok)throw new Error(r.text);
    return JSON.parse(r.text);
  };
  const read=async(options={})=>invoke('document_read',{word:{scope:'selection',...options}});
  const paper=()=>evaluate(`(()=>{
    const sel=getSelection();
    const marks=[sel.focusNode,sel.anchorNode].map(n=>n?.parentElement?.closest('[data-document-page]')?.dataset.documentPage);
    return {marks,text:sel.toString(),direction:sel.direction,pages:document.querySelectorAll('.document-body .office-page[data-document-page]').length};
  })()`);
  const settled=async(label,page,rev)=>{
    const result=await until(async()=>{
      try {
        const r=await read();
        const w=r.content.word;
        return r.source.revision===rev && w.start?.paragraphId===a.id && w.start.offset===from &&
          w.end?.paragraphId===b.id && w.end.offset===to && r;
      }catch(e){if(!/纸面布局|选区|过期|变化/u.test(e.message))throw e}
    },'selection belongs to '+label).catch(async error=>{
      const selected=await read().catch(e=>({error:e.message}));
      const {revision,cursor}=await status();
      console.error(label,JSON.stringify({revision,cursor,view:await paper(),selected}).slice(0,2500));
      throw error;
    });
    const w=result.content.word;
    assert.equal(result.document.revision,rev);assert.equal(w.backward,true);
    assert.deepEqual([w.start,w.end],[range.start,range.end]);
    assert.deepEqual(w.items.map(i=>i.text),expected);
    assert.deepEqual(w.items.map(i=>i.physical),[page,page]);
    const dom=await paper();
    assert.deepEqual(dom.marks,[String(page),String(page)]);
    assert.equal(dom.direction,'backward');
    assert.equal(dom.pages,w.pageCount);
    events.push({label,dom,source:result.source,selection:w});
    return w;
  };
  await select(p,q,from,to,true);
  const before=await status();
  const original=await settled('base',1,before.revision);
  const oldCursor=(await read({limit:1})).content.word.nextCursor;
  assert.ok(oldCursor);
  await shot('fl33-original');
  await evaluate(`(()=>{
    const saved=window.fetch;
    const pending=[];
    const gate=window.docxPaperGate={held:[],finished:[],release:rev=>{
      const batch=pending.splice(0);
      for(const job of batch)if(rev===undefined||job.revision===rev)job.resume();else pending.push(job);
    },close:()=>{window.fetch=saved;gate.release();delete window.docxPaperGate}};
    window.fetch=async function(url,options){
      if(url==='/api/action' && typeof options?.body==='string'){
        const r=JSON.parse(options.body);
        if(r.action==='document.preview' && r.args.view==='word-paper-positions'){
          const {revision,serial,selection}=r.args;
          gate.held.push({revision,serial,selection});
          await new Promise(resume=>pending.push({revision,resume}));
          try{return await saved.call(this,url,options)}
          finally{gate.finished.push({revision,serial})}
        }
      }
      return saved.call(this,url,options);
    };
    return true
  })()`);
  const held=rev=>until(()=>evaluate('window.docxPaperGate.held.some(e=>e.revision==='+rev+' && e.selection?.backward)'),'hold delayed report '+rev);
  const release=rev=>evaluate('window.docxPaperGate.release('+rev+')');
  try{
    await clickGlyph(p,2);await select(p,q,from,to,true);
    await held(before.revision);
    const command={kind:'word.insertPageBreak',afterParagraphId:initial.blocks[0].id,position:'before'};
    const edit=await invoke('document_edit',{revision:before.revision,command});
    assert.equal(edit.change.origin,'agent');
    const rev=before.revision+1;
    await assert.rejects(read(),e=>{
      events.push({label:'not published',message:e.message});
      return /纸面布局|重新分页|版本已过期/u.test(e.message);
    });
    await held(rev);
    await release(rev);
    const fresh=await settled('new layout',2,rev);
    assert.equal(fresh.pageCount,original.pageCount+1);
    assert.notEqual(fresh.layoutId,original.layoutId);
    await release(before.revision);
    await until(()=>evaluate('window.docxPaperGate.finished.length===window.docxPaperGate.held.length'),'all queued layouts consumed');
    events.push(await evaluate('({held:window.docxPaperGate.held,finished:window.docxPaperGate.finished})'));
    const late=await settled('stale delivery',2,rev);
    assert.equal(late.layoutId,fresh.layoutId);
    assert.equal(late.layoutSerial,fresh.layoutSerial);
    await assert.rejects(read({limit:1,cursor:oldCursor}),/续读|版本/u);
    await shot('fl33-new-layout');
  }finally{
    await evaluate('window.docxPaperGate?.close()');
    record('fl33-race',name,{events});
  }
  await history('撤销');await settled('undo',1,before.revision+2);
  await history('重做');await settled('redo',2,before.revision+3);
  await saveDocument();await reopenSavedOffice(name,p);
  assert.equal((await word()).blocks.find(n=>n.id===a.id).text,a.text);
  const page=await until(async()=>{
    try{return (await invoke('document_read',{word:{scope:'page',page:2}})).content.word}
    catch(e){if(!/布局|分页/u.test(e.message))throw e}
  },'reopened new physical page');
  assert.equal(page.items.find(i=>i.paragraphId===a.id).text,a.text);
  await shot('fl33-reopened');record('fl33-selection',name,{events,reopened:page});
  passed('FL-33 delayed layout, reverse selection, undo redo and file-tree reopen');
}

export async function checkDocxReadPaper(context) {
  const {activeDocument,workspace,host,project,mediaFixture,evaluate,call,shot,saveDocument,
    reopenSavedOffice,until,passed}=context;
  const [file]=readPaperFixtures;
  const original=join(mediaFixture,'__echoink_document_fixtures__','docx',file);
  const copy=join(project,file), sourceHash=digest(original);
  assert.equal(digest(copy),sourceHash);
  const clipboard=await installMemoryClipboard(context);
  try {
    const {p,line,click,clickGlyph,idle,history,record,status,observe}=await setupWordRibbon(context,file);
    const events=[];
    let phase='initial';
    const invoke=async(name,input)=>{
      let reply=await host.runtime.dispatch('tool.invoke',{workspace:workspace.id,name,input});
      if(reply.detailResource)reply=JSON.parse(host.runtime.resources.bytes(reply.detailResource).toString());
      if(!reply.ok)throw new Error(reply.text);
      return JSON.parse(reply.text);
    };
    const read=async(scope,options={})=>{
      const id=await activeDocument(),word={scope,...options};
      const result=await invoke('document_read',{id,word});
      const {content,document,source}=result;
      assert.deepEqual(source,{kind:'session',id,revision:document.revision});
      assert.equal(content.kind,'docx.ast-selection');
      const {cursor,dirty}=document;
      return {word,source,cursor,dirty,reply:content.word};
    };
    // The renderer owns all geometry and selection reporting. The test only
    // reads it back. No synthetic word-paper-positions reports are used here.
    const ready=async (scope,options,match)=>until(async()=>{
      try {
        const result=await read(scope,options);
        if(!match(result))return false;
        events.push({phase,...result});
        return result;
      } catch(error) {
        if (/纸面布局|没有可读取的选区|版本已过期|读取期间发生变化/u.test(error.message))return false;
        throw error;
      }
    },'DOCX '+phase+' '+scope+' from current desktop paper');
    const initial=await read('body');
    const [a,b]=initial.reply.items.slice(4,6);
    const q=line(b.id.split(':').at(-1));
    const section=(await read('overview')).reply.items[0];
    assert.equal(section.pageLayout.orientation,'portrait');
    const getPoint=(s,i)=>evaluate('('+point.toString()+')('+JSON.stringify(s)+','+i+')');
    const start={paragraphId:a.id,offset:2},end={paragraphId:b.id,offset:14};
    const expected=[a.preview.slice(start.offset),b.preview.slice(0,end.offset)];
    const drag=async (attempt=0)=>{
      await idle();
      await clickGlyph(p,2);
      await idle();
      const anchor=await getPoint(q,end.offset),focus=await getPoint(p,start.offset);
      assert.ok(anchor.y>focus.y&&anchor.y<980);
      const mouse=(type,position,extra)=>call('Input.dispatchMouseEvent',{type,button:'left',...position,...extra});
      await mouse('mousePressed',anchor,{buttons:1,clickCount:1});
      for(let i=1;i<=8;i++)await mouse('mouseMoved',{
        x:anchor.x+(focus.x-anchor.x)*i/8,y:anchor.y+(focus.y-anchor.y)*i/8},{buttons:1});
      await mouse('mouseReleased',focus,{clickCount:1});
      await idle();
      const native=await evaluate('getSelection().toString()');
      if(!native && attempt<2) {
        // Recompute the range after a page remount during a host-originated edit.
        const state=await evaluate('({active:document.activeElement?.className,selected:getSelection().toString(),anchor:document.elementFromPoint('+anchor.x+','+anchor.y+')?.className})');
        events.push({phase,attempt,state});
        await new Promise(resolve=>setTimeout(resolve,250));
        return drag(attempt+1);
      }
      if(!native)await shot('rq-paper-lost-'+phase);
      assert.equal(native.replace(/[\r\n]/gu,''),expected.join(''));
    };
    const verify=async(label,width,cursor,dirty)=>{
      phase=label;
      await until(async()=>{const s=await status();return s.cursor===cursor&&s.dirty===dirty},label+' history');
      const state=await status();
      await until(()=>evaluate('Math.abs(parseFloat(document.querySelector(".document-body .office-page")?.style.inlineSize)-'+width*4/3+')<1'),label+' size');
      const dom=await evaluate('[...document.querySelectorAll(".document-body .office-page[data-document-page]")].map(p=>({width:parseFloat(p.style.inlineSize),height:parseFloat(p.style.minBlockSize),section:p.dataset.wordSection}))');
      // Allow the renderer to publish its debounced paper report.
      await new Promise(resolve=>setTimeout(resolve,260));
      const page=await ready('page',{page:1,limit:100},r=>r.source.revision===state.revision&&
        r.reply.pageCount===dom.length&&Math.abs(r.reply.paper.width-width*4/3)<1);
      assert.equal(page.reply.physical,1);
      assert.ok(page.reply.layoutSerial>0);
      assert.equal(page.reply.sectionId,section.id);
      assert.equal(page.reply.paper.width,dom[0].width);
      assert.equal(page.reply.paper.height,dom[0].height);
      assert.equal(page.cursor,cursor);
      assert.equal(page.dirty,dirty);
      const first=page.reply.items.find(s=>s.paragraphId===a.id);
      assert.equal(first.text,a.preview.slice(first.startOffset,first.endOffset));
      await assert.rejects(read('page',{page:dom.length+1}),/物理页码超出/u);
      await drag();
      await new Promise(resolve=>setTimeout(resolve,220));
      const selected=await ready('selection',{limit:1},r=>r.reply.backward&&
        r.reply.start?.paragraphId===a.id&&r.reply.end?.paragraphId===b.id&&r.reply.layoutId===page.reply.layoutId&&
        r.reply.start.offset===start.offset&&r.reply.end.offset===end.offset);
      assert.deepEqual(selected.source,page.source);
      assert.deepEqual(selected.reply.start,start);
      assert.deepEqual(selected.reply.end,end);
      assert.ok(selected.reply.nextCursor);
      const next=await read('selection',{limit:1,cursor:selected.reply.nextCursor});
      assert.equal(next.reply.nextCursor,undefined);
      assert.equal(next.reply.layoutId,page.reply.layoutId);
      assert.deepEqual([selected.reply.items[0].text,next.reply.items[0].text],expected);
      assert.deepEqual([selected.reply.items[0].paragraphId,next.reply.items[0].paragraphId],[a.id,b.id]);
      assert.deepEqual((await read('section',{id:section.id})).reply.section.pageLayout.width,width);
      events.push({phase,dom,...next});
      await shot('rq-paper-'+label);
      return selected;
    };
    let oldWidth=612;
    for(const actor of ['editor','agent']){
      const before=await verify(actor+'-base',oldWidth,0,false);
      const width=oldWidth===612?792:612;
      const command={kind:'word.setSectionLayout',sectionId:section.id,pageWidth:width,pageHeight:oldWidth,
        orientation:width===792?'landscape':'portrait'};
      const {id,revision}=before.source;
      if(actor==='editor'){
        await click(ribbon+'[data-office-tab=layout]');
        await click(ribbon+'button[aria-label="纸张方向"]');
        await click('.overlay-layer [role=menuitemradio][aria-label="横向"]');
      } else {
        const edit=await invoke('document_edit',{id,revision,command});
        assert.equal(edit.change.origin,'agent');
        events.push({phase:actor+'-write',command,revision,change:edit.change});
      }
      const current=await verify(actor+'-changed',width,1,true);
      assert.notEqual(current.reply.layoutId,before.reply.layoutId);
      assert.equal(current.source.revision,revision+1);
      await assert.rejects(read('selection',{limit:1,cursor:before.reply.nextCursor}),/续读/u);
      const stale={kind:'word.editTextSelection',paragraphId:start.paragraphId,startOffset:start.offset,endOffset:start.offset,text:'STALE'};
      await assert.rejects(invoke('document_edit',{id,revision,command:stale}),/版本|过期/u);
      assert.equal((await status()).revision,current.source.revision);
      assert.equal((await read('paragraph',{id:a.id})).reply.text,a.preview);
      await history('撤销');
      await verify(actor+'-undo',oldWidth,0,false);
      await history('重做');
      await verify(actor+'-redo',width,1,true);
      await saveDocument();
      await reopenSavedOffice(file,p);
      await assert.rejects(invoke('document_read',{id,word:{scope:'selection'}}),/找不到|不存在|未打开|失效|关闭/u);
      await click('button.document-mode[aria-label="编辑"]');
      await observe(ribbon.trim());
      const reopened=await verify(actor+'-reopened',width,0,false);
      assert.notEqual(reopened.source.id,id);
      assert.equal(digest(original),sourceHash);
      oldWidth=width;
    }
    record('rq-paper',file,{sourceHash,events});
    passed('DOCX RQ-24 and RQ-25 actual desktop paper, native reverse cross-paragraph selection, two editors, undo, redo and reopen');
  } finally {
    await clipboard.dispose();
  }
}

export const readFontFixtures=['docx-14-embedded-font-and-paragraph-flow.docx'];

export async function checkDocxReadFonts(context) {
  const {activeDocument,workspace,host,project,mediaFixture,evaluate,call,shot,saveDocument,
    reopenSavedOffice,until,passed}=context;
  const [file]=readFontFixtures;
  const original=join(mediaFixture,'__echoink_document_fixtures__','docx',file);
  const sourceHash=digest(original);
  assert.equal(digest(join(project,file)),sourceHash);
  const {p,status,record,history}=await setupWordRibbon(context,file);
  const events=[];
  const invoke=async(name,input)=>{
    let reply=await host.runtime.dispatch('tool.invoke',{workspace:workspace.id,name,input});
    if(reply.detailResource)reply=JSON.parse(host.runtime.resources.bytes(reply.detailResource).toString());
    assert.equal(reply.ok,true,reply.text);
    return JSON.parse(reply.text);
  };
  const read=async(scope,args={})=>{
    const id=await activeDocument(),word={scope,...args};
    const {source,document,content}=await invoke('document_read',{id,word});
    assert.deepEqual(source,{kind:'session',id,revision:document.revision});
    return {word,source,reply:content.word};
  };
  await call('DOM.enable',{});
  await call('CSS.enable',{});
  const platform=async id=>{
    const {root}=await call('DOM.getDocument',{});
    const selector='.document-body .office-page p[data-paragraph="'+id+'"] .word-run';
    const {nodeIds}=await call('DOM.querySelectorAll',{nodeId:root.nodeId,selector});
    assert.ok(nodeIds.length,id);
    const {fonts}=await call('CSS.getPlatformFontsForNode',{nodeId:nodeIds[0]});
    const css=await evaluate('getComputedStyle(document.querySelector('+JSON.stringify(selector)+')).fontFamily');
    return {selector,css,fonts};
  };
  const body=await read('body'),[theme,,,embedded,target]=body.reply.items;
  const missing='Test Unsupported Face 1216';
  const check=async(phase,cursor,changed)=>{
    await until(async()=> (await status()).cursor===cursor,'DOCX RQ-22 cursor '+phase);
    await evaluate('document.fonts.ready.then(()=>true)');
    const current=await status();
    const page=await until(async()=>{
      try {
        const data=await read('page',{page:1,limit:100});
        return data.source.revision===current.revision&&data.reply.items.some(p=>p.paragraphId===target.id)&&data;
      } catch(error) {
        if(/纸面布局/u.test(error.message))return false;
        throw error;
      }
    },'current paper font report '+phase);
    const declarations=await read('fonts',{limit:100});
    assert.equal(declarations.reply.items.some(f=>f.name===missing),false);
    assert.equal(declarations.reply.themeFonts.major.latin,'Calibri');
    const sample=declarations.reply.items.find(f=>f.name==='Echo Ink Fixture Metric');
    assert.equal(sample.embeddingCount,4);
    const rows=[];
    for(const {id} of [theme,embedded,target]){
      const text=await read('paragraph',{id});
      assert.deepEqual(text.source,page.source);
      const painted=await platform(id);
      assert.ok(painted.fonts.some(f=>f.glyphCount>0));
      rows.push({text,painted});
    }
    assert.equal(rows[0].text.reply.runs[0].fontReferences.asciiTheme,'majorHAnsi');
    assert.equal(rows[1].text.reply.runs[0].fontFamily,sample.name);
    assert.ok(rows[1].painted.fonts.some(f=>f.isCustomFont&&f.glyphCount>0));
    assert.equal(rows[2].text.reply.runs[0].fontFamily,changed?missing:'Arial');
    assert.ok(rows[2].painted.fonts.every(f=>f.familyName!==missing));
    const after=await read('page',{page:1,limit:100});
    assert.equal(after.reply.layoutId,page.reply.layoutId);
    assert.deepEqual(after.source,page.source);
    events.push({phase,page,declarations,rows});
    await shot('rq-fonts-'+phase);
  };
  await check('initial',0,false);
  const {id,revision}=await status();
  const command={kind:'word.setRunFormat',paragraphId:target.id,startOffset:0,endOffset:3,format:{fontFamily:missing}};
  const result=await invoke('document_edit',{id,revision,command});
  assert.equal(result.change.origin,'agent');
  await check('changed',1,true);
  await history('撤销');await check('undo',0,false);
  await history('重做');await check('redo',1,true);
  await saveDocument();await reopenSavedOffice(file,p);
  await check('reopened',0,true);
  assert.equal(digest(original),sourceHash);
  record('rq-fonts',file,{sourceHash,command,events});
  passed('DOCX RQ-22 same-revision theme, embedded face and native substitute glyphs');
}
