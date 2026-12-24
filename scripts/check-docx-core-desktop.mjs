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
import { installed } from './document-check.mjs';
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { probe } from './check-docx-page-geometry-desktop.mjs';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');

export const coreFixtures = ['docx-04-multilingual-formatting.docx','docx-32-river-gate-asset-register.docx'];

export async function checkDocxCoreRoundtrip({
  host, workspace, project, openOffice, activeDocument, hit, evaluate, until, call, resize, toggleMax,
  saveDocument, reopenSavedOffice, shot, savedChecklistSamples, passed,
}) {
  const name = coreFixtures[0];
  const path = join(project, name);
  const original = readFileSync(path);
  const direct = open(name, original);
  const block = direct.ast().word.blocks.find(p => p.text?.startsWith('普通文字'));
  const paragraphId = block.id;
  const selector = '.document-body p[data-paragraph=' + JSON.stringify(paragraphId) + ']';
  const node = 'document.querySelector(' + JSON.stringify(selector) + ')';
  const expect = text => until(() => evaluate(node + '?.textContent === ' + JSON.stringify(text)), 'the current DOCX page reflects the committed AST');
  const invoke = async (name, input) => {
    let reply = await host.runtime.dispatch('tool.invoke', { workspace:workspace.id, name, input });
    if (reply.detailResource) reply = JSON.parse(host.runtime.resources.bytes(reply.detailResource).toString());
    assert.equal(reply.ok, true);
    return JSON.parse(reply.text);
  };
  const revisions = [];
  let id;
  const read = async (saved = false) => {
    const reply = await invoke('document_read', { ...(saved ? {path} : {id}), word:{scope:'paragraph',id:paragraphId} });
    assert.equal(reply.source.kind, saved ? 'saved' : 'session');
    if (!saved) {
      assert.equal(reply.source.id, id);
      assert.equal(reply.source.revision, reply.document.revision);
      revisions.push(reply.document.revision);
    }
    return reply;
  };
  const editMode = () => hit('edit the file-tree copy', 'button.document-mode[aria-label="编辑"]');
  const history = direction => hit(direction, '.office-quick-actions button[aria-label="' + direction + '"]');
  const change = (text,offset) => ({ kind:'word.editTextSelection', paragraphId, startOffset:offset, endOffset:offset, text });
  await resize(1570,1010);
  const register = coreFixtures[1];
  await openOffice(register,'.office-page[data-document-page="1"] p[data-paragraph]');
  const registerId = await activeDocument();
  const queryPage = async (owner,page) => {
    let pending;
    const result = await until(async()=>{
      try {
        const answer = await invoke('document_read',{id:owner,word:{scope:'page',page,limit:100}});
        return answer.content.word;
      } catch (error) {
        pending=error;
        return false;
      }
    },'read a committed page via its AST addresses').catch(error=>{ throw pending ?? error });
    return result;
  };
  const firstPage = await queryPage(registerId,1);
  assert.ok(firstPage.pageCount>100);
  assert.ok(firstPage.paper.width>0 && firstPage.paper.height>0);
  assert.equal(firstPage.paper.unit,'css-px');
  const offscreen = '.office-page[data-document-page="'+firstPage.pageCount+'"]';
  const parked = () => evaluate('document.querySelector('+JSON.stringify(offscreen)+')?.querySelectorAll("p[data-paragraph]").length === 0');
  await until(parked,'last page is parked before reading');
  const distant = await queryPage(registerId,firstPage.pageCount);
  assert.equal(distant.layoutId,firstPage.layoutId);
  assert.ok(distant.items.length>0);
  const registerSource=open(register,readFileSync(join(project,register)));
  const last=registerSource.ast().word.blocks.findLast(b=>b.type==='paragraph' && b.text);
  assert.ok(distant.items.some(item=>item.paragraphId===last.id && item.text===last.text),last.id);
  assert.ok(await parked(),'reading did not unpark the last rendered page');
  registerSource.close();
  if(savedChecklistSamples) writeFileSync(join(savedChecklistSamples,'pages-32.json'),JSON.stringify({firstPage,distant},null,2));
  await toggleMax(false);
  await openOffice(name, selector);
  id = await activeDocument();
  await editMode();
  await until(() => evaluate(node + '?.isContentEditable'), 'the original mixed-format paragraph is editable');
  const initial = await read();
  const first = '甲' + block.text;
  const second = '甲乙' + block.text;
  await evaluate('(() => { const p = ' + node + '; p.scrollIntoView({block:"center"});'
    + 'p.closest("[contenteditable=true]").focus({preventScroll:true});'
    + 'const t = document.createTreeWalker(p,NodeFilter.SHOW_TEXT).nextNode(); getSelection().collapse(t,0); })()');
  await call('Input.insertText',{text:'甲'});
  await expect(first);
  const draft = await read();
  const livePage = await queryPage(id,1);
  assert.ok(livePage.items.some(p=>p.paragraphId===paragraphId && p.text===first));
  assert.equal(draft.document.revision, initial.document.revision + 1);
  assert.equal(draft.content.word.text, first);
  for (const selector of [undefined, {scope:'body'}, {scope:'search',query:'甲普通文字'}, {scope:'digest'}]) {
    const now = await invoke('document_read',{id,word:selector});
    assert.deepEqual(now.source,draft.source);
    const view = now.content.word;
    if (!selector) assert.equal(view.blocks.find(block=>block.id===paragraphId).text,first);
    else if (selector.scope==='body') assert.equal(view.items.find(block=>block.id===paragraphId).preview,first);
    else if (selector.scope==='search') {
      assert.equal(view.items[0].paragraphId,paragraphId);
      assert.equal(view.items[0].startOffset,0);
    } else {
      const saved = await invoke('document_read',{path,word:selector});
      assert.notEqual(view.text,saved.content.word.text);
    }
  }
  assert.equal((await read(true)).content.word.text, block.text);
  assert.ok(original.equals(readFileSync(path)));
  await hit('preview the committed draft','.document-ribbon:not([hidden]) button[aria-label="打印预览"]');
  await until(()=>evaluate('!!document.querySelector("dialog.word-print-preview[open] .word-print-paper")'),
    'show print preview before saving');
  await shot('docx-core-04-draft-preview');
  const previewRead=await read();
  for(const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  await until(()=>evaluate('!document.querySelector(".word-print-preview")'),'close unsaved preview');
  await expect(first);
  const closedRead=await read();
  for (const result of [previewRead,closedRead]){
    assert.deepEqual(result.source,draft.source);
    assert.equal(result.content.word.text,first);
    assert.equal(result.document.cursor,draft.document.cursor);
    assert.equal(result.document.dirty,true);
  }
  assert.ok(original.equals(readFileSync(path)));
  if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'preview-visibility.json'),JSON.stringify(
    [draft,previewRead,closedRead].map(r=>({source:r.source,cursor:r.document.cursor,text:r.content.word.text})),null,2));
  direct.apply(change('甲',0));
  const agent = {id, revision:draft.document.revision, command:change('乙',1)};
  await invoke('document_edit',agent);
  await expect(second);
  direct.apply(agent.command);
  const fresh = await read();
  assert.equal(fresh.content.word.text, second);
  assert.equal(fresh.document.revision, draft.document.revision + 1);
  await assert.rejects(invoke('document_edit',agent), /版本/u);
  assert.ok(original.equals(readFileSync(path)));
  await shot('docx-core-04-paper-agent');
  for (const [verb, value] of [['撤销',first],['撤销',block.text],['重做',first],['重做',second]]) {
    await history(verb);
    await expect(value);
    const result = await read();
    assert.equal(result.content.word.text,value);
    assert.equal(result.document.revision,revisions.at(-2)+1);
    assert.equal(verb === '撤销' ? direct.undo() : direct.redo(),true);
    assert.equal(direct.ast().word.blocks.find(p=>p.id===paragraphId).text,value);
  }
  await saveDocument();
  const saved = readFileSync(path);
  const compare = (left, right) => {
    const a = unzipSync(left), b = unzipSync(right);
    assert.deepEqual(Object.keys(a).sort(),Object.keys(b).sort());
    for (const key in a) assert.ok(Buffer.from(a[key]).equals(b[key]), key);
  };
  compare(saved,direct.save());
  assert.equal((await read(true)).content.word.text,second);
  const savedId = id;
  await reopenSavedOffice(name,selector);
  id = await activeDocument();
  assert.notEqual(id,savedId);
  await expect(second);
  await editMode();
  const reopened = await read();
  assert.deepEqual(reopened.content.word.runs,fresh.content.word.runs);
  await invoke('document_edit',{id,revision:reopened.document.revision,command:change('丙',2)});
  await expect('甲乙丙'+block.text);
  await saveDocument();
  direct.apply(change('丙',2));
  compare(readFileSync(path),direct.save());
  await reopenSavedOffice(name,selector);
  await expect('甲乙丙'+block.text);
  await shot('docx-core-04-reopened-twice');
  if (savedChecklistSamples) {
    writeFileSync(join(savedChecklistSamples,name),readFileSync(path));
    writeFileSync(join(savedChecklistSamples,'revisions.json'),JSON.stringify({name,paragraphId,revisions},null,2));
  }
  direct.close();
  passed('DOCX core 001 006 014 015 033 035 040 241 258');
}

export const reflowFixtures=['docx-03-repeated-table-headers.docx','docx-12-footnotes-across-pages.docx',
  'docx-79-multipage-field-report.docx','docx-08-long-document-breaks.docx'];

async function observeLayout({host,workspace,hit,evaluate,until,resize,savedChecklistSamples},checkStyles=false) {
  const surface='.document-body .office-page p[data-paragraph]';
  const scope={workspace:workspace.id};
  const request=(action,args)=>host.runtime.dispatch(action,{...scope,...args});
  await resize(1550,980);
  const inspect=async()=>evaluate(`(async()=>{
    await document.fonts.ready;
    await new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve())));
    const sheets=[...document.querySelectorAll('.document-body .office-page[data-document-page]')];
    const report=sheets[0]?.dataset.wordReflow;
    const pages=sheets.map(page=>{
      const bounds=page.getBoundingClientRect();
      const scale=bounds.width/page.offsetWidth||1;
      const round=n=>Math.round(n/scale*4)/4;
      const elements=[...page.querySelectorAll('p[data-paragraph],tr,.word-note-entry,[data-word-page-field],header.word-page-story,footer.word-page-story')];
      return {label:page.dataset.pageLabel,number:page.dataset.documentPage,blocks:elements.map(node=>{
        const rect=node.getBoundingClientRect();
        // IDs for note links include the current document-view UUID.
        const logicalId=node.id.replace(/^word-[0-9a-f-]{36}-note-/iu,'word-note-');
        const rendered=[];
        if (${checkStyles} && node.tagName==='P') {
          const walker=document.createTreeWalker(node,NodeFilter.SHOW_TEXT);
          for(let t;t=walker.nextNode();){
            const css=getComputedStyle(t.parentElement);
            rendered.push([t.nodeValue,css.fontFamily,css.fontSize,css.color,css.fontWeight]);
          }
        }
        return [node.tagName,node.dataset.paragraph||logicalId,node.textContent,
          node.hasAttribute('data-word-repeated-header'),round(rect.left-bounds.left),round(rect.top-bounds.top),round(rect.width),round(rect.height),...rendered];
      })};
    });
    return {pages,stats:report?JSON.parse(report):null};
  })()`);
  const editMode=async()=>{
    const button='button.document-mode[aria-label="编辑"]';
    const ready=()=>evaluate('document.fonts.ready.then(()=>new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true)))))');
    const edit=async()=>{
      await ready();
      if(await evaluate('!!document.querySelector('+JSON.stringify(button)+')'))await hit('enable Word editing',button);
      await until(()=>evaluate('!!document.querySelector(".document-body[data-word-paper-editor] .office-page p[data-paragraph]")'),'Word editing surface');
      await ready();
    };
    await edit();
    // Cold font loading intentionally disables the measurement cache. Establish
    // a measured baseline before testing invalidations against a warm layout.
    const measured=()=>evaluate('!!document.querySelector(".document-body .office-page[data-word-reflow]")');
    if(!await measured()){
      await hit('leave unmeasured first composition','button.document-mode[aria-label="只读"]');
      await until(()=>evaluate('!!document.querySelector('+JSON.stringify(button)+')'),'reader before measured layout');
      await edit();
    }
    assert.ok(await measured(),'measured baseline with settled fonts');
    await hit('compare at original print scale','.word-zoom-controls button[aria-label="原始大小"]');
    await until(()=>evaluate('document.querySelector(".word-zoom-controls input[data-zoom]").value==="100%"'),'unscaled paper');
  };
  const persist=(suffix,value)=>{if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,suffix+'.json'),JSON.stringify(value,null,2))};
  return {surface,request,inspect,editMode,persist};
}

// Test the physical lines independently of the renderer’s measurement cache.
// Keep page reads pinned to the same revision, including very dense tables.
async function reflowDetail(context,test,paragraphId) {
  const {host,activeDocument,evaluate,until}=context;
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const {revision}=await status();
  const visual=await evaluate(`(async()=>{
    const sheets=Array.from(document.querySelectorAll('.document-body .office-page[data-document-page]'));
    const paragraphs=sheets.flatMap(p=>[...p.querySelectorAll('p[data-paragraph]')]);
    const target=paragraphs.find(p=>p.dataset.paragraph===${JSON.stringify(paragraphId)}&&!p.closest('[data-word-repeated-header]'));
    target.scrollIntoView({block:'center',inline:'nearest',behavior:'instant'});
    await new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)));
    const lines=[],hits=[];
    for(const [i,page] of sheets.entries()){
      const box=page.getBoundingClientRect();
      const scale=box.width/parseFloat(page.style.inlineSize);
      const round=n=>Math.round(n/scale*64)/64;
      for(const p of page.querySelectorAll('p[data-paragraph]')){
        const walk=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);
        const range=document.createRange();
        let offset=Number(p.dataset.wordFragmentStart)||0;
        for(let node;node=walk.nextNode();){
          range.selectNodeContents(node);
          for(const rect of range.getClientRects())if(rect.width>0&&rect.height>0)
            lines.push([i+1,p.dataset.paragraph,offset,round(rect.x-box.x),round(rect.y-box.y),round(rect.width),round(rect.height)]);
          if(p===target&&!node.parentElement.closest('[data-word-inline-length],button')){
            for(const j of new Set([0,1,node.length-1])){
              if(j<0||j>=node.length||!node.data[j].trim())continue;
              range.setStart(node,j);range.setEnd(node,j+1);
              const r=range.getBoundingClientRect();
              const x=r.x+r.width*.3,y=r.y+r.height*.5;
              if(!r.width||!target.contains(document.elementFromPoint(x,y)))continue;
              const caret=document.caretPositionFromPoint(x,y);
              if(!caret||!p.contains(caret.offsetNode))continue;
              const before=document.createRange();
              before.selectNodeContents(p);before.setEnd(caret.offsetNode,caret.offset);
              hits.push([i+1,offset+j,Number(p.dataset.wordFragmentStart||0)+before.toString().length]);
            }
          }
          offset+=node.length;
        }
      }
    }
    return {labels:sheets.map(s=>s.dataset.pageLabel),lines,hits};
  })()`);
  assert.ok(visual.hits.some(([,expected,actual])=>actual===expected),'glyph hit at '+paragraphId);
  const pages=[];
  let layout;
  for(const [index,label] of visual.labels.entries()){
    const read=cursor=>test.read({scope:'page',page:index+1,limit:100,cursor});
    const page=await until(async()=>{
      try {
        const p=await read();
        return p.pageCount===visual.labels.length&&p.metrics&&p;
      }catch(error){if(!/排版|布局|分页/u.test(String(error)))throw error}
    },'latest published revision for page '+(index+1));
    layout??=page.layoutId;
    assert.equal(page.layoutId,layout);
    assert.equal(page.label,label);
    const {physical,sectionId,paper,items,metrics}=page;
    let cursor=page.nextCursor;
    while(cursor){
      const more=await read(cursor);
      assert.equal(more.layoutId,layout);
      assert.equal(more.offset,items.length);
      items.push(...more.items);
      cursor=more.nextCursor;
    }
    pages.push({physical,label,sectionId,paper,items,objects:metrics.objects});
  }
  assert.equal((await status()).revision,revision);
  return {pages,...visual};
}

export const reflowEdgeFixtures=[...reflowFixtures,'docx-24-gantry-clearance-anchors.docx'];
export const checkReflowEdges=context=>checkDocxCoreReflow(context,true);
export async function checkDocxCoreReflow(context,edges=false) {
  const {project,openOffice,activeDocument,hit,evaluate,until,toggleMax,saveDocument,reopenSavedOffice,shot,savedChecklistSamples,passed}=context;
  const {surface,request,inspect,editMode,persist}=await observeLayout(context);
  const issues=[];
  const cases=edges?[[reflowEdgeFixtures[4],'anchor'],[reflowFixtures[0],'table'],[reflowFixtures[1],'note'],
    [reflowFixtures[3],'start'],[reflowFixtures[3],'end']]:
    [...reflowFixtures.map(name=>[name,'middle']),[reflowFixtures[3],'first'],[reflowFixtures[3],'last']];
  for(const [name,location] of cases) try {
    const code=name.slice(5,7)+(location==='middle'?'':'-'+location);
    const test=probe(context,name);
    if(location==='table')test.prepare(xml=>{
      const sect=xml.match(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/u)[0];
      const table=xml.match(/<w:tbl>[\s\S]*?<\/w:tbl>/u)[0];
      const rows=table.match(/<w:tr\b[\s\S]*?<\/w:tr>/gu);
      const header=table.slice(0,table.indexOf(rows[0]))+rows[0];
      const split='<w:p><w:pPr>'+sect.replace('w:left="1224"','w:left="930"')+'</w:pPr></w:p>';
      return xml.replace(table,header+rows.slice(1,13).join('')+'</w:tbl>'+split+header+rows.slice(13).join('')+'</w:tbl>');
    });
    const path=join(project,name), source=readFileSync(path), baseline=open(path,source);
    const paragraphIds=new Set();
    const visit=blocks=>{for(const b of blocks) {
      if(b.type==='paragraph' && b.text?.length>=2 && !b.runs?.some(r=>r.fieldId||(r.image&&location!=='anchor')))paragraphIds.add(b.id);
      for(const row of b.rows??[])for(const cell of row.cells)visit(cell.blocks);
    }};
    visit(baseline.ast().word.blocks);
    if(location==='middle'||edges&&location!=='end')await openOffice(name,surface);
    else await toggleMax(true);
    await editMode();
    const id=await activeDocument();
    const initial=await inspect();
    assert.ok(initial.pages.length>=2,name);
    persist(code+'-initial',initial);
    const main=initial.pages.map(page=>page.blocks.filter(b=>b[0]==='P' && paragraphIds.has(b[1]) &&
      b[2].includes(baseline.read({scope:'paragraph',id:b[1]}).word.text.slice(0,4))));
    // A long footnote may occupy an entire sheet without a body anchor.
    const middle=main.map((_,i)=>i).filter(i=>main[i].length)
      .sort((a,b)=>Math.abs(a-(main.length-1)/2)-Math.abs(b-(main.length-1)/2))[0];
    const chosen={note:'Record anchor for the long footnote',anchor:'Observe the opening',table:'NB-013'}[location];
    const page=chosen?main.findIndex(list=>list.some(b=>b[2].startsWith(chosen))):
      ['first','start'].includes(location)?0:['last','end'].includes(location)?main.length-1:middle;
    const candidates=main[page]??[];
    const paragraphId=(chosen?candidates.find(b=>b[2].startsWith(chosen)):
      location==='start'?candidates[0]:location==='end'?candidates.at(-1):candidates[Math.floor(candidates.length/2)])?.[1];
    assert.ok(paragraphId,'editable body paragraph on middle sheet of '+name);
    const detail=async label=>{
      if(!edges)return;
      const result=await reflowDetail(context,test,paragraphId);
      persist(code+'-'+label+'-lines',result);
      if(location==='table')assert.equal(new Set(result.pages.map(p=>p.sectionId)).size,2);
      if(location==='anchor')assert.equal(result.pages.flatMap(p=>p.objects).length,5);
      return result;
    };
    const original=await detail('initial');
    const command={kind:'word.editTextSelection',paragraphId,startOffset:1,endOffset:1,text:'甲'};
    const before=(await request('document.status',{id})).revision;
    const expected=baseline.read({scope:'paragraph',id:paragraphId}).word.text;
    if(location==='note'||location==='anchor')command.expectedLength=expected.length;
    const needle=expected[0]+'甲'+expected.slice(1,4);
    const update=await request('document.command',{id,revision:before,command});
    assert.equal(update.revision,before+1);
    const edited=async present=>until(async()=>{
      const snapshot=await inspect();
      return snapshot.pages.some(p=>p.blocks.some(b=>b[1]===paragraphId && b[2].includes(needle)))===present && snapshot;
    },'edited paragraph is projected from the new AST on '+code);
    const live=await edited(true);
    const active=await detail('live');
    console.log('DOCX reflow',code,initial.pages.length,paragraphId,JSON.stringify(live.stats));
    persist(code+'-live',{initial,live,paragraphId});
    if(!live.stats?.reused)issues.push(name+' did not reuse measurements');
    if (!live.stats?.firstAffected || live.stats.firstAffected>page+1 || live.stats.lastAffected<page+1)
      issues.push(name+' did not account for edited page '+(page+1));
    if(['03','79','12'].includes(code) && !live.stats?.restoredAfter)issues.push(name+' no equivalent placement after edit');
    if(location==='anchor')assert.equal(live.stats?.restored,0,'recompute wrapping at current anchors');
    else if(!live.stats?.restored)issues.push(name+' did not reuse equivalent flow checkpoints');
    if(code==='03' && !live.stats?.restoredRows)issues.push(name+' did not resume at a row boundary');
    assert.deepEqual(readFileSync(path),source);
    await hit('undo reflow','.office-quick-actions button[aria-label="撤销"]');
    const undone=await edited(false);
    assert.deepEqual(await detail('undo'),original,'original line metrics and hits after undo '+code);
    persist(code+'-undo',undone);
    assert.deepEqual(undone.pages,initial.pages,'undo page geometry '+code);
    await hit('redo reflow','.office-quick-actions button[aria-label="重做"]');
    const redone=await edited(true);
    assert.deepEqual(await detail('redo'),active,'same lines, offsets and hits after redo '+code);
    assert.deepEqual(redone.pages,live.pages,'redo page geometry '+code);
    await shot('docx-core-reflow-'+code);
    await saveDocument();
    const output=readFileSync(path);
    const saved=open(path,output);
    assert.equal(saved.read({scope:'paragraph',id:paragraphId}).word.text,expected.slice(0,1)+'甲'+expected.slice(1));
    await reopenSavedOffice(name,surface);
    assert.notEqual(await activeDocument(),id);
    await editMode();
    const cold=await edited(true);
    assert.deepEqual(await detail('cold'),active,'full composition, offsets and hits '+code);
    persist(code+'-cold',cold);
    assert.deepEqual(cold.pages,live.pages,'fully recomposed pages after cold open '+code);
    if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,location==='middle'?name:code+'.docx'),output);
    baseline.close();saved.close();
    if(!issues.some(issue=>issue.startsWith(name)))passed('DOCX-K-247-'+code);
  } catch(error) {
    console.error(name,String(error).slice(0,320));
    issues.push(name+' '+String(error).slice(0,130));
  } finally {
    if(await evaluate('document.querySelectorAll(".dock").length===1'))await toggleMax(false);
  }
  assert.deepEqual(issues,[]);
  if(edges)passed('LY-02');
}

export const historyFixtures=[coreFixtures[0]];

export async function checkDocxCoreHistory({host,workspace,project,openOffice,activeDocument,hit,evaluate,until,call,mouseClick,resize,
  saveDocument,reopenSavedOffice,shot,savedChecklistSamples,passed}) {
  const [name]=historyFixtures,path=join(project,name),original=readFileSync(path);
  const direct=open(name,original),block=direct.ast().word.blocks.find(b=>b.text?.startsWith('普通文字'));
  const paragraphId=block.id, selector='.document-body .office-page p[data-paragraph='+JSON.stringify(paragraphId)+']';
  const p='document.querySelector('+JSON.stringify(selector)+')';
  const invoke=async(name,input)=>{
    let response=await host.runtime.dispatch('tool.invoke',{workspace:workspace.id,name,input});
    if(response.detailResource)response=JSON.parse(host.runtime.resources.bytes(response.detailResource).toString());
    assert.equal(response.ok,true,response.text);
    return JSON.parse(response.text);
  };
  await resize(1570,1010);
  await openOffice(name,selector);
  const id=await activeDocument(),word={scope:'paragraph',id:paragraphId};
  await hit('edit mixed-language copy','button.document-mode[aria-label="编辑"]');
  await until(()=>evaluate(p+'?.isContentEditable'),'editable Word surface');
  const read=()=>invoke('document_read',{id,word});
  const initial=await read();
  let revision=initial.document.revision;
  const entries=[];
  const select=async(start,end=start)=>{
    await evaluate(`(()=>{
      const para=${p};
      para.scrollIntoView({block:'center'});
      para.closest('[contenteditable=true]').focus({preventScroll:true});
      const point=offset=>{
        const walk=document.createTreeWalker(para,NodeFilter.SHOW_TEXT);
        for(let node;node=walk.nextNode();){if(offset<=node.length)return [node,offset];offset-=node.length}
        throw Error('Offset outside paragraph');
      };
      getSelection().setBaseAndExtent(...point(${start}),...point(${end}));
    })()`);
    await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))');
  };
  const inspect=()=>evaluate(`(()=>{
    const para=${p}, node=document.createTreeWalker(para,NodeFilter.SHOW_TEXT).nextNode();
    const position=(n,offset)=>{
      if(!para.contains(n))return null;
      const range=new Range();
      range.selectNodeContents(para);range.setEnd(n,offset);return range.toString().length;
    };
    const s=getSelection();
    const anchor=position(s.anchorNode,s.anchorOffset),focus=position(s.focusNode,s.focusOffset);
    return {text:para.textContent,bold:+getComputedStyle(node.parentElement).fontWeight>=600,
      start:anchor===null||focus===null?null:Math.min(anchor,focus),
      end:anchor===null||focus===null?null:Math.max(anchor,focus),backward:anchor>focus};
  })()`);
  const assertView=async(action,prefix,bold,start,end=start)=>{
    const value=prefix+block.text;
    let state;
    const matches=async()=>{
      state=await inspect();
      return state.text===value && state.bold===bold && (start===undefined || (state.start===start && state.end===end));
    };
    await until(matches,action+' selection '+[start,end]).catch(e=>{console.log('Last paper state',state);throw e});
    const live=await read();
    assert.equal(live.document.revision,++revision,action);
    assert.equal(live.source.revision,revision);
    assert.equal(live.content.word.text,value);
    assert.equal(!!live.content.word.runs[0].bold,bold);
    if(start!==undefined) {
      const range=await until(async()=>{
        try {
          const selection=await invoke('document_read',{id,word:{scope:'selection'}});
          const {items}=selection.content.word;
          return items[0]?.paragraphId===paragraphId && items[0]?.startOffset===start
            && items.at(-1)?.endOffset===end && selection;
        } catch {return false}
      },'agent sees paper selection for '+action);
      assert.equal(range.source.revision,revision);
      assert.equal(range.content.word.items.map(x=>x.text).join(''),value.slice(start,end));
    }
    entries.push({action,revision,cursor:live.document.cursor,...state});
    console.log('history',action,revision,live.document.cursor,state.start,state.end,state.bold);
    if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'history.json'),JSON.stringify(entries,null,2));
  };
  const agent=async(text,at)=>invoke('document_edit',{id,revision,command:{kind:'word.editTextSelection',
    paragraphId,startOffset:at,endOffset:at,text}});
  const type=text=>call('Input.insertText',{text});
  const history=async(direction,...args)=>{
    await hit(direction,'.office-quick-actions button[aria-label="'+direction+'"]');
    await assertView(direction,...args);
  };
  await select(0);
  await type('甲');await assertView('type','甲',false,1);
  await agent('乙',1);await assertView('agent','甲乙',false,2);
  for(let i=0;i<2;i++)for(const type of ['keyDown','keyUp'])
    await call('Input.dispatchKeyEvent',{type,key:'ArrowLeft',code:'ArrowLeft',windowsVirtualKeyCode:37,modifiers:8});
  await until(()=>evaluate('getSelection().toString()==="甲乙"'),'extend from the rebased caret using Shift+Left');
  const boldButton='.document-ribbon:not([hidden]) button[aria-label="加粗"]:not(:disabled)';
  await until(()=>evaluate('!!document.querySelector('+JSON.stringify(boldButton)+')'),'bold the active selection');
  await mouseClick(boldButton);
  await assertView('bold','甲乙',true,0,2);
  await shot('docx-core-history-bold');
  await history('撤销','甲乙',false,0,2);
  await history('撤销','甲',false,1);
  await history('撤销','',false,0);
  await history('重做','甲',false,1);
  await history('重做','甲乙',false,2);
  await history('重做','甲乙',true,0,2);
  assert.deepEqual(readFileSync(path),original);
  await saveDocument();
  revision=(await read()).document.revision;
  await select(2);
  for(const [i,c] of [...'abc'].entries()){
    await type(c);await assertView('key '+c,'甲乙'+'abc'.slice(0,i+1),true,i+3);
  }
  await agent('中',5);await assertView('agent','甲乙abc中',true,6);
  await type('d');await assertView('key d','甲乙abc中d',true,7);
  await type('e');await assertView('key e','甲乙abc中de',true,8);
  await history('撤销','甲乙abc中',true,6);
  await history('撤销','甲乙abc',true,5);
  await history('撤销','甲乙',true,2);
  assert.equal((await host.runtime.dispatch('document.status',{id})).dirty,false);
  await history('重做','甲乙abc',true,5);
  await history('重做','甲乙abc中',true,6);
  await history('重做','甲乙abc中de',true,8);
  const live=await read();
  await saveDocument();
  await reopenSavedOffice(name,selector);
  const saved=await invoke('document_read',{id:await activeDocument(),word});
  assert.equal(saved.content.word.text,live.content.word.text);
  assert.deepEqual(saved.content.word.runs,live.content.word.runs);
  assert.equal((await inspect()).bold,true);
  await shot('docx-core-history-reopened');
  if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,name),readFileSync(path));
  direct.close();
  passed('DOCX-K-040-041 shared editing and grouped typing');
}

export const dependencyFixtures=['docx-18-named-style-inheritance.docx',reflowFixtures[1],reflowFixtures[3],coreFixtures[0]];

export async function checkDocxCoreDependencies(context){
  const {project,openOffice,activeDocument,hit,evaluate,until,toggleMax,saveDocument,reopenSavedOffice,shot,savedChecklistSamples,passed}=context;
  const {surface,request,inspect,editMode,persist}=await observeLayout(context,true);
  const issues=[];
  for(const name of dependencyFixtures) try {
    const path=join(project,name), source=readFileSync(path), direct=open(path,source), code=name.slice(5,7);
    const word=direct.ast().word;
    const [dependency,command]=({
      '18':['styleSheet',{kind:'word.updateStyle',styleId:'MeasurementBase',runFormat:{fontSize:21,color:'#735078'}}],
      '12':['footnotes',{kind:'word.editNoteRange',noteId:'1',noteType:'footnote',paragraph:0,startOffset:2,endOffset:2,text:'校'}],
      '08':['sections',{kind:'word.setSectionLayout',sectionId:word.sections[0].id,margins:{left:95}}],
      '04':['local',{kind:'word.setRunFormat',paragraphId:word.blocks.find(b=>b.text?.startsWith('普通文字'))?.id,
        startOffset:0,endOffset:1,format:{color:'#AC0E66'}}],
    })[code];
    await openOffice(name,surface);
    await editMode();
    const id=await activeDocument();
    const initial=await inspect();
    const reference=direct.apply(command);
    const revision=(await request('document.status',{id})).revision;
    const update=await request('document.command',{id,revision,command});
    assert.equal(update.revision,revision+1);
    assert.deepEqual(update.change.changedParts,reference.changedParts);
    const wait=present=>until(async()=>{
      const now=await inspect();
      return (JSON.stringify(now.pages)!==JSON.stringify(initial.pages))===present && now;
    },'observe '+dependency+' change='+present);
    const live=await wait(true);
    console.log('dependency',dependency,JSON.stringify(live.stats));
    persist(code+'-change',{dependency,command,initial,live});
    if(dependency==='local') {
      assert.equal(live.stats.reason,'match');
      assert.ok(live.stats.reused>0);
      assert.equal(live.stats.measured,1);
    } else {
      assert.ok(live.stats.invalidatedBy.includes(dependency),JSON.stringify(live.stats));
      assert.equal(live.stats.reused,0);
    }
    assert.ok(live.stats.firstAffected>0);
    assert.deepEqual(readFileSync(path),source);
    await hit('undo dependency change','.office-quick-actions button[aria-label="撤销"]');
    const undo=await wait(false);assert.deepEqual(undo.pages,initial.pages);
    await hit('redo dependency change','.office-quick-actions button[aria-label="重做"]');
    const redo=await wait(true);assert.deepEqual(redo.pages,live.pages);
    await shot('docx-core-dependency-'+code);
    await saveDocument();
    const saved=readFileSync(path);
    assert.deepEqual(unzipSync(saved),unzipSync(direct.save()));
    await reopenSavedOffice(name,surface);
    await editMode();
    const cold=await inspect();
    persist(code+'-cold',cold);
    assert.deepEqual(cold.pages,live.pages,'compare every run and page with a cold composition');
    if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,name),saved);
    direct.close();
    passed('DOCX-K-246-'+code);
  }catch(error){
    console.error(name,String(error).slice(0,260));issues.push(name+' '+String(error).slice(0,100));
  }finally{
    if(await evaluate('document.querySelectorAll(".dock").length===1'))await toggleMax(false);
  }
  assert.deepEqual(issues,[]);
}

export const checkDocxSystemPinyin=context=>checkDocxCoreComposition({...context,macIme:true});

export async function checkDocxCoreComposition({mouseClick,desktopPid,macIme=false,host,workspace,project,openOffice,activeDocument,hit,evaluate,until,call,resize,
  saveDocument,reopenSavedOffice,shot,savedChecklistSamples,passed}){
  const [name]=historyFixtures,path=join(project,name),source=readFileSync(path),baseline=open(path,source);
  const block=baseline.ast().word.blocks.find(b=>b.text?.startsWith('普通文字'));
  const paragraphId=block.id,selector='.document-body .office-page p[data-paragraph='+JSON.stringify(paragraphId)+']';
  const para='document.querySelector('+JSON.stringify(selector)+')';
  await resize(1550,1000);
  await openOffice(name,selector);
  const id=await activeDocument(),log=[];
  await hit('edit for IME and tool interleaving','button.document-mode[aria-label="编辑"]');
  await until(()=>evaluate(para+'?.isContentEditable'),'editor ready');
  const select=async(start,end=start)=>{
    await evaluate(`(()=>{
      const p=${para};p.scrollIntoView({block:'center'});p.closest('[contenteditable=true]').focus({preventScroll:true});
      const at=offset=>{
        const it=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);
        for(let n;n=it.nextNode();){if(offset<=n.length)return [n,offset];offset-=n.length}
        throw Error('selection overflows the paragraph');
      };
      getSelection().setBaseAndExtent(...at(${start}),...at(${end}));
    })()`);
  };
  const tool=async(name,input)=>{
    let reply=await host.runtime.dispatch('tool.invoke',{workspace:workspace.id,name,input});
    if(reply.detailResource)reply=JSON.parse(host.runtime.resources.bytes(reply.detailResource).toString());
    assert.ok(reply.ok,reply.text);
    return JSON.parse(reply.text);
  };
  const read=async(label,expected,revision)=>{
    const reply=await tool('document_read',{id,word:{scope:'paragraph',id:paragraphId}});
    assert.equal(reply.content.word.text,expected,label);
    if(revision!==undefined)assert.equal(reply.source.revision,revision);
    const record={label,revision:reply.source.revision,cursor:reply.document.cursor,text:reply.content.word.text};
    log.push(record);console.log(label,record.revision,record.cursor);
    if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'composition.json'),JSON.stringify(log,null,2));
    return record;
  };
  const agent=(revision,startOffset,endOffset,text)=>tool('document_edit',{id,revision,
    command:{kind:'word.editTextSelection',paragraphId,startOffset,endOffset,text}});
  const marked=text=>call('Input.imeSetComposition',{text,selectionStart:text.length,selectionEnd:text.length});
  const commit=text=>call('Input.insertText',{text});
  const waitPaper=text=>until(()=>evaluate(para+'?.textContent==='+JSON.stringify(text)),'paper text '+text.slice(0,12));
  const caret=async pos=>until(()=>evaluate(`(()=>{
    const p=${para},s=getSelection();if(!s.isCollapsed||!p.contains(s.focusNode))return false;
    const r=new Range();r.selectNodeContents(p);r.setEnd(s.focusNode,s.focusOffset);return r.toString().length===${pos};
  })()`),'caret at '+pos);
  const first=await read('initial',block.text);
  if (macIme) {
    const {useMacInput}=await import('./check-pdf-ime-desktop.mjs');
    const helper=process.env.MOKREW_DOCX_MACOS_IME_HELPER;
    assert.ok(process.platform==='darwin' && helper && desktopPid);
    const capture=()=>evaluate('window.docxCorePinyin');
    await call('Page.bringToFront');
    await select(2,4);
    await evaluate(`(()=>{
      window.docxCorePinyin=[];
      const editor=${para}.closest('[contenteditable=true]');
      for(const type of ['keydown','compositionstart','compositionupdate','compositionend','beforeinput','input']){
        editor.addEventListener(type,e=>docxCorePinyin.push({type,key:e.key,data:e.data,trusted:e.isTrusted,
          composing:e.isComposing,inputType:e.inputType}),true);
      }
    })()`);
    const geometry=[];
    const selected=()=>evaluate('getSelection().toString()');
    const old=block.text.slice(2,4);
    const expected=block.text.slice(0,2)+'中文'+block.text.slice(4);
    try {
      await useMacInput(helper,desktopPid,async send=>{
        const focused=()=>evaluate("document.hasFocus() && document.activeElement.matches('.document-body[data-word-paper-editor]')");
        await until(focused,'system input targets the isolated DOCX editor');
        const unmodified=async label=>{
          const state=await read(label,block.text,first.revision);
          assert.equal(state.cursor,first.cursor);
          assert.deepEqual(readFileSync(path),source);
        };
        for(const phase of ['cancel','confirm']){
          assert.equal(await selected(),old);
          assert.ok(await focused());
          await send('compose');
          await until(async()=>(await capture()).filter(e=>e.trusted && e.type==='compositionstart').length===(phase==='cancel'?1:2),'native Pinyin composition');
          await unmodified(phase+'-preview');
          geometry.push(JSON.parse(await send('geometry')));
          await shot('docx-system-pinyin-'+phase);
          if(phase==='cancel'){
            await send('cancel');
            await waitPaper(block.text);
            await until(async()=>await selected()===old,'original selection restored on Escape');
            await unmodified('system-cancelled');
            continue;
          }
          for(const key of ['candidateDown','candidateUp','candidateDown','candidateUp']){
            await send(key);
            await unmodified(key);
          }
          await send('confirmFirst');
        }
        await waitPaper(expected);
        await caret(4);
      });
    } finally {
      if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'native-ime.json'),JSON.stringify({geometry,events:await capture()},null,2));
    }
    const trace=await capture();
    assert.ok(trace.some(e=>e.trusted&&e.type==='compositionupdate'&&/zhong ?wen/i.test(e.data)));
    // macOS Chromium marks the final compositionend as untrusted even
    // after a native, trusted insertCompositionText. Verify both edges.
    assert.equal(trace.filter(e=>e.trusted&&e.type==='input'&&e.inputType==='insertCompositionText'&&e.data==='中文').length,1);
    assert.equal(trace.filter(e=>e.type==='compositionend'&&e.data==='中文').length,1);
    assert.deepEqual(trace.filter(e=>e.trusted&&e.type==='keydown'&&/^Arrow/u.test(e.key)).map(e=>e.key),
      ['ArrowDown','ArrowUp','ArrowDown','ArrowUp']);
    const landed=await read('system-confirmed',expected,first.revision+1);
    assert.equal(landed.cursor,first.cursor+1);
    await hit('undo native composition','.office-quick-actions button[aria-label="撤销"]');
    await waitPaper(block.text);
    await read('system-undo',block.text,first.revision+2);
    await hit('redo native composition','.office-quick-actions button[aria-label="重做"]');
    await waitPaper(expected);
    await read('system-redo',expected,first.revision+3);
    await saveDocument();
    const saved=readFileSync(path);
    const cold=open(path,saved);
    try {
      assert.equal(cold.ast().word.blocks.find(p=>p.id===paragraphId)?.text,expected);
      assert.ok(!/zhong ?wen/i.test(Buffer.from(unzipSync(saved)['word/document.xml']).toString()));
    } finally {cold.close?.()}
    await reopenSavedOffice(name,selector);
    await waitPaper(expected);
    await shot('docx-system-pinyin-reopened');
    passed('DOCX-K-096');
    return;
  }
  const focusProbe=()=>evaluate(`(()=>{
    const p=${para},r=new Range();r.selectNodeContents(p);
    const selection=getSelection(),marked=CSS.highlights.get('word-ime-marked');
    // Adjacent runs on a single baseline may have different typeface ascents.
    const bands=[];
    for(const box of [...r.getClientRects()].filter(v=>v.width>0 && v.height>0).sort((a,b)=>a.y-b.y)){
      const center=(box.top+box.bottom)/2;
      if(!bands.some(b=>center>=b.top&&center<b.bottom))bands.push({top:box.top,bottom:box.bottom});
    }
    return {text:p.textContent,lines:bands.length,bands,
      height:p.getBoundingClientRect().height,marked:[...(marked??[])].map(v=>v.toString()),
      range:selection.toString(),focus:document.activeElement?.getAttribute('aria-label')};
  })()`);
  await select(2);
  const idle=await focusProbe();
  await evaluate(`(()=>{
    window.imeJournal=[];
    for (const type of ['compositionstart','compositionupdate','compositionend','beforeinput','input','focusout','focusin'])
      document.addEventListener(type,event=>window.imeJournal.push({type,data:event.data,trusted:event.isTrusted,composing:event.isComposing,
        inputType:event.inputType,control:event.target.getAttribute?.('aria-label')}),true);
  })()`);
  const syllables='zhong wen '.repeat(21).trim();
  await call('Input.imeSetComposition',{text:syllables,selectionStart:6,selectionEnd:9});
  await until(()=>evaluate(para+'.textContent.includes("zhong wen")'),'preedit on paper');
  const pending=await focusProbe();
  console.log('pending lines',idle.lines,pending.lines,pending.range);
  assert.ok(pending.height>idle.height && pending.lines>idle.lines);
  assert.equal(pending.range,'wen');
  assert.equal((await read('pending-wrap',block.text,first.revision)).cursor,first.cursor);
  await shot('docx-composition-pending-wrap');
  await mouseClick('.document-ribbon input[aria-label="字号"]');
  await until(()=>evaluate('document.activeElement?.getAttribute("aria-label")==="输入字号"'),'focus moved to font-size control');
  await waitPaper(block.text);
  const cancelled=await focusProbe();
  const events=await evaluate('window.imeJournal');
  if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'focus-cancel.json'),JSON.stringify({name,idle,pending,cancelled,events},null,2));
  assert.ok(events.some(e=>e.type==='compositionstart'&&e.trusted));
  assert.ok(events.some(e=>e.type==='compositionend'));
  assert.equal(cancelled.height,idle.height);assert.equal(cancelled.lines,idle.lines);
  assert.deepEqual(cancelled.marked,[]);assert.equal(cancelled.range,'');
  assert.equal((await read('focus-cancel',block.text,first.revision)).cursor,first.cursor);
  assert.deepEqual(readFileSync(path),source);
  await shot('docx-composition-focus-cancel');
  for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  await select(2);
  await marked('lin');await marked('linshi');
  assert.equal((await read('candidate-only',block.text,first.revision)).cursor,first.cursor);
  await marked('');await waitPaper(block.text);await caret(2);
  assert.equal((await read('cancelled',block.text,first.revision)).cursor,first.cursor);

  await select(3);await marked('ding');
  await agent(first.revision,0,0,'先');
  const moved='先'+block.text;
  const external=await read('remote-before-caret',moved,first.revision+1);
  await marked('dingwei');await commit('定位');
  const expected=moved.slice(0,4)+'定位'+moved.slice(4);
  await waitPaper(expected);await caret(6);
  const landed=await read('committed-once',expected,external.revision+1);
  assert.equal(landed.cursor,first.cursor+2);
  await hit('undo committed IME','.office-quick-actions button[aria-label="撤销"]');
  await waitPaper(moved);await caret(4);
  await hit('redo committed IME','.office-quick-actions button[aria-label="重做"]');
  await waitPaper(expected);await caret(6);
  await shot('docx-core-composition-relocated');
  const redone=await read('redone',expected,landed.revision+2);

  await select(1,4);await marked('chongtu');
  await agent(redone.revision,2,3,'外');
  const modified=expected.slice(0,2)+'外'+expected.slice(3);
  const overlapping=await read('remote-overlap',modified,redone.revision+1);
  await commit('不得落入原文');
  await until(()=>evaluate('!!document.querySelector(".word-input-recovery:not([hidden])")'),'uncommitted text available after a conflict');
  await waitPaper(modified);
  assert.equal((await read('conflict-kept',modified,overlapping.revision)).cursor,overlapping.cursor);
  await shot('docx-core-composition-conflict');
  assert.deepEqual(readFileSync(path),source);
  await saveDocument();
  const saved=readFileSync(path);
  const xml=Buffer.from(unzipSync(saved)['word/document.xml']).toString();
  for(const token of ['linshi','chongtu','dingwei','不得落入原文'])assert.ok(!xml.includes(token));
  await reopenSavedOffice(name,selector);await waitPaper(modified);
  const fresh=open(name,saved);
  assert.equal(fresh.read({scope:'paragraph',id:paragraphId}).word.text,modified);
  if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,name),saved);
  baseline.close();fresh.close();
  passed('DOCX-K-006-097 composition cancellation, disjoint rebase and overlapping edit');
}
