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
import { documentCheck, installed } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { readdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {createHash} from 'node:crypto';
import { channel } from 'node:diagnostics_channel';

const checkFiles = documentCheck('docx', 'story-edges');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { readDocxAgentView } = await installed('growth.document.docx/dist/engine/docxRuntime/ast/agentView.js');

const input = checkFiles.fixtures;
const output = checkFiles.output;
function artifact(name, value) {

  writeFileSync(join(output, name), name.endsWith('.json') ? JSON.stringify(value, null, 2) : value);
}
function* elements(node, name) {
  if (node.name?.localName === name) yield node;
  for (const child of node.children ?? []) yield* elements(child, name);
}
function* paragraphs(blocks) {
  for (const block of blocks) {
    if (block.type === 'paragraph') yield block;
    for (const row of block.rows ?? []) for (const cell of row.cells) yield* paragraphs(cell.blocks);
  }
}
const query = (session, selector, key) => readDocxAgentView(session.ast(), selector, key).word;
const text = (session, id) => query(session, {scope:'paragraph', id}).text;

const fixture = name => readFileSync(join(input,name));
const load = name => open(name,fixture(name));
const getParagraphs = s => Array.from(paragraphs(s.ast().word.blocks));
const short = 'docx-04-multilingual-formatting.docx';
const grid = 'docx-43-east-canal-shift-register.docx';
function roundTrip(s,name,inspect) {
  const after=s.ast();
  inspect(s);
  assert.equal(s.undo(),true);
  assert.notStrictEqual(s.ast(),after);
  assert.equal(s.redo(),true);
  assert.strictEqual(s.ast(),after);
  inspect(s);
  const bytes=s.save();
  assert.equal(s.state().dirty,false);
  s.close();
  artifact(name,bytes);
  const cold=open(name,bytes);
  try { inspect(cold) } finally { cold.close() }
}
const { readDocxReference } = await installed('growth.document.docx/dist/engine/docxRuntime/ast/selectionReference.js');
const { rememberDocxLayout } = await installed('growth.document.docx/dist/engine/docxRuntime/ast/layout.js');
const hash=obj=>createHash('sha256').update(JSON.stringify(obj)).digest('hex');
const sections='docx-11-section-caret.docx';
const reservoir='docx-20-reservoir-table-register.docx';
const edit=(p,startOffset,endOffset,text)=>({kind:'word.editTextSelection',paragraphId:p.id,startOffset,endOffset,text});
const picture=(p,offset)=>({kind:'word.insertImage',paragraphId:p.id,offset,fileName:'test-route.png',mimeType:'image/png',
  width:32,height:18,base64:fixture('docx-72-berth-route.png').toString('base64')});
const nextId='word:para:71310009';
const split=(p,i)=>({kind:'word.splitAtSelection',paragraphId:p.id,startOffset:i,endOffset:i,newParagraphId:nextId});
const joinParagraphs=p=>({kind:'word.joinParagraphs',paragraphId:p.id,nextParagraphId:nextId});
const blocks=s=>s.ast().word.blocks;
const native=(s,kind)=>Array.from(elements(s.ast().mainPart.tree,kind));
const tableOf=s=>blocks(s).find(b=>b.rows);
function checkpoint(s,command) {
  const before=s.ast();
  const receipt=s.apply(command);
  assert.equal(receipt.changed,true);
  const after=s.ast();
  assert.equal(s.undo(),true);
  assert.strictEqual(s.ast(),before);
  assert.equal(s.redo(),true);
  assert.strictEqual(s.ast(),after);
  return receipt;
}
function denied(s,command,reason) {
  const before=s.ast(), state=s.state();
  assert.throws(()=>s.apply(command),reason);
  assert.strictEqual(s.ast(),before);
  assert.deepEqual(s.state(),state);
}

const separate='docx-90-spillway-separate-stories.docx';
const reviewed='docx-81-spillway-review-count-and-anchors.docx';
const cabinet='docx-22-relay-cabinet-stories.docx';
const variants='docx-69-tidal-intake-headers.docx';
const notes='docx-12-footnotes-across-pages.docx';
const revisions=['docx-25-relief-valve-review.docx','docx-26-tide-gate-revision-batches.docx'];
const timestamp='2026-12-13T08:00:00Z';
const story=(doc,kind,slot)=>query(doc,{scope:'stories'}).items.find(v=>v.kind===kind&&(!slot||v.references.some(r=>r.slot===slot)));

test('DOCX-K-022/072/095 one common text in body, cell, header and text box uses four distinct addresses',()=>{
  const s=load(separate),body=blocks(s)[0],section=s.ast().word.sections[0];
  checkpoint(s,{kind:'word.insertTable',afterParagraphId:body.id,rows:2,columns:2});
  const cell=tableOf(s).rows[0].cells[0].blocks[0];
  const header=story(s,'header'),box=story(s,'text-box');
  const targets=[body,cell,...[header,box].map(st=>query(s,{scope:'stories',id:st.id}).items[0])];
  const storyIds=['word:story:body','word:story:body',header.id,box.id];
  const selectors=targets.map((t,i)=>({scope:'paragraph',storyId:storyIds[i],id:t.id}));
  const read=doc=>selectors.map(q=>query(doc,q).text);
  const replace=(index,startOffset,endOffset,text)=>{
    const range={startOffset,endOffset,text};
    if(index<2)return edit(targets[index],startOffset,endOffset,text);
    if(index===2)return {kind:'word.editPageStory',sectionId:section.id,story:'header',type:'default',action:'editRange',paragraph:0,...range};
    return {kind:'word.editTextBoxParagraph',drawingId:box.frames[0].drawingId,paragraphIndex:0,...range};
  };
  const same='唯一试词，中文。',originalCount=blocks(s).length;
  const values=read(s);
  for(let i=0;i<4;i++){
    checkpoint(s,replace(i,0,values[i].length,same));
    values[i]=same;
    assert.deepEqual(read(s),values);
  }
  const hits=doc=>query(doc,{scope:'search',storyId:'*',query:same}).items;
  const all=hits(s);
  assert.equal(all.length,4);
  assert.equal(new Set(all.map(h=>h.storyId+'/'+h.paragraphId)).size,4);
  assert.ok(all.some(h=>h.cellId===tableOf(s).rows[0].cells[0].id));
  assert.deepEqual(header.references.map(r=>r.inherited),[false,true]);
  for(const storyId of new Set(storyIds))assert.equal(query(s,{scope:'search',storyId,query:same}).items.length,
    storyIds.filter(id=>id===storyId).length);
  for(let i=0;i<4;i++){
    const n=same.length;
    checkpoint(s,replace(i,n,n,'\n'));
    assert.equal(read(s)[i],same+'\n');
    checkpoint(s,replace(i,n,n+1,''));
    checkpoint(s,replace(i,0,2,'区'+i));
    values[i]='区'+i+same.slice(2);
    assert.deepEqual(read(s),values);
    assert.equal(hits(s).length,3-i);
    assert.equal(blocks(s).length,originalCount);
  }
  roundTrip(s,'k072-targets.docx',doc=>{assert.deepEqual(read(doc),values);assert.equal(blocks(doc).length,originalCount)});
  artifact('story-addresses.json',{selectors,all,values});
});

test('DOCX-K-042 a bold cell invalidates one paragraph and reuses the separate header index',()=>{
  const s=load(cabinet),t=tableOf(s),p=t.rows[1].cells[0].blocks[0],h=story(s,'header');
  const selector={scope:'paragraph',storyId:h.id,id:query(s,{scope:'stories',id:h.id}).items[0].id};
  const prior=query(s,selector), old=s.ast(), events=[];
  const engine=channel('mokrew.docx.engine'), watch=e=>events.push(e.stage);
  engine.subscribe(watch);
  try {
    const result=s.apply({kind:'word.setRunFormat',paragraphId:p.id,startOffset:0,endOffset:1,format:{bold:true}});
    assert.deepEqual(result.changedNodeIds,[p.meta.nodeId]);
    assert.deepEqual(query(s,selector),prior);
    assert.strictEqual(old.word.sections,s.ast().word.sections);
    assert.equal(events.filter(e=>e==='project-paragraph').length,1);
    assert.ok(events.includes('query-hit') && !events.includes('index-nodes') && !events.includes('project-document'));
    const after=tableOf(s);
    assert.strictEqual(t.rows[0],after.rows[0]);
    assert.strictEqual(t.rows[1].cells[1],after.rows[1].cells[1]);
  } finally {engine.unsubscribe(watch)}
  roundTrip(s,'k042-cell.docx',doc=>{
    assert.equal(tableOf(doc).rows[1].cells[0].blocks[0].runs[0].bold,true);
    assert.equal(query(doc,selector).text,prior.text);
  });
  artifact('header-cache.json',{events,selector});
});

test('DOCX-K-074/203 bookmark and comment identity survive cold open, conflicting IDs never select the first match',()=>{
  const s=load(reviewed),p=blocks(s)[1];
  checkpoint(s,{kind:'word.addComment',startParagraphId:p.id,endParagraphId:p.id,startOffset:5,endOffset:9,
    text:'核对',author:'QA',date:timestamp});
  const anchored=(doc,value)=>{
    const [comment]=doc.ast().word.comments;
    assert.ok(comment && comment.referenceParagraphId===comment.endParagraphId);
    assert.equal(text(doc,comment.startParagraphId).slice(comment.startOffset,comment.endOffset),value);
    for(const tag of ['commentRangeStart','commentRangeEnd','commentReference']) {
      const matches=native(doc,tag);
      assert.equal(matches.length,1);
      assert.equal(matches[0].attributes.find(a=>a.name.localName==='id').value,comment.id);
    }
  };
  for(const [i,expect] of [[0,'blue'],[7,'bXlue'],[14,'bXlue']]){
    checkpoint(s,edit(p,i,i,'X'));
    anchored(s,expect);
  }
  const snapshot=s.serialize(),cold=open(reviewed,snapshot);
  anchored(cold,'bXlue');
  cold.close();
  checkpoint(s,edit(p,0,text(s,p.id).length,''));
  anchored(s,'');
  checkpoint(s,{kind:'word.joinParagraphs',paragraphId:blocks(s)[0].id,nextParagraphId:p.id});
  roundTrip(s,'k203-collapsed.docx',doc=>anchored(doc,''));
  const book=load('docx-16-character-formatting.docx');
  const mark=book.ast().word.bookmarks[0];
  const quoted=text(book,mark.startParagraphId).slice(mark.startOffset,mark.endOffset);
  assert.ok(quoted);
  checkpoint(book,{kind:'word.insertParagraph',text:quoted});
  roundTrip(book,'k074-bookmark.docx',doc=>{
    const m=doc.ast().word.bookmarks.find(b=>b.name===mark.name && b.id===mark.id);
    assert.equal(text(doc,m.startParagraphId).slice(m.startOffset,m.endOffset),quoted);
  });
  const files=unzipSync(fixture(reviewed)),key='word/document.xml';
  const raw=strFromU8(files[key]),first=raw.match(/<w:p w14:paraId="00008101"[\s\S]*?<\/w:p>/u)[0];
  files[key]=strToU8(raw.replace(first,first+first));
  const duplicate=open(reviewed,zipSync(files)),a=blocks(duplicate)[0];
  const point={paragraphId:a.id,offset:1},reason={code:'docx-ambiguous-reference'};
  assert.equal(blocks(duplicate)[1].text,a.text);
  assert.throws(()=>readDocxReference(duplicate.ast(),{format:'docx',start:point,end:point},true),reason);
  assert.throws(()=>text(duplicate,a.id),reason);
  denied(duplicate,edit(a,0,0,'误写'),reason);
  duplicate.close();
});

test('DOCX-K-189/190 section slots resolve to a single source, detaching and relinking are reversible',()=>{
  const s=load(cabinet), footer=doc=>doc.ast().word.sections.map(sec=>sec.footers.find(f=>f.type==='default'));
  const base=footer(s)[0].blocks[0].text;
  const action=(action,extra={})=>({kind:'word.editPageStory',action,story:'footer',sectionId:'word:section:1',type:'default',...extra});
  assert.equal(footer(s)[1].inherited,true);
  checkpoint(s,action('independent'));
  assert.notEqual(footer(s)[0].partPath,footer(s)[1].partPath);
  checkpoint(s,action('setText',{paragraph:0,slot:0,text:'第二节'}));
  assert.equal(footer(s)[0].blocks[0].text,base);
  const independent=footer(s)[1].blocks[0].text;
  assert.ok(independent.startsWith('第二节'));
  checkpoint(s,action('link'));
  assert.ok(s.undo());
  assert.equal(footer(s)[1].blocks[0].text,independent);
  assert.ok(s.redo());
  roundTrip(s,'k190-relinked.docx',doc=>{
    assert.equal(footer(doc)[1].inherited,true);
    assert.deepEqual(footer(doc).map(v=>v.blocks[0].text),[base,base]);
  });
  const d=load(variants), sec=d.ast().word.sections[0],sectionId=sec.id;
  const headers=doc=>doc.ast().word.sections.map(sec=>sec.headers.map(h=>[h.type,h.partPath,h.blocks[0].text,h.inherited]));
  const prior=headers(d);
  for(const type of ['first','even','default'])assert.deepEqual(story(d,'header',type).references.map(r=>r.inherited),[false,true]);
  const cases=[];
  for(const enabled of [false,true]){
    for(const action of ['firstPage','oddEven']) checkpoint(d,{kind:'word.editPageStory',action,sectionId,enabled});
    assert.deepEqual(headers(d),prior);
    assert.equal(d.ast().word.evenAndOddHeaders,enabled);
    assert.equal(d.ast().word.sections[0].differentFirstPage,enabled);
    const key=d.state().id+':'+d.state().revision;
    const pages=d.ast().word.sections.flatMap(sec=>['first','even','default'].map((slot,i)=>({
      label:String(i+1),sectionId:sec.id,spans:[],storyType:(i===0&&sec.differentFirstPage)||(i===1&&enabled)?slot:'default'})));
    rememberDocxLayout(d.ast(),key,{serial:d.state().revision,environment:'stories',pages});
    for(const [i,page] of pages.entries()){
      const view=query(d,{scope:'page',page:i+1},key);
      const h=view.stories.find(st=>st.kind==='header');
      assert.equal(h.slot,page.storyType);
      assert.equal(h.inherited,i>=3);
      assert.equal(h.sourceSectionId,sectionId);
      assert.equal(story(d,'header',page.storyType).references[i>=3?1:0].sourceSectionId,sectionId);
      assert.equal(h.storyId,story(d,'header',page.storyType).id);
      cases.push({enabled,page:i+1,...h});
    }
  }
  roundTrip(d,'k189-restored.docx',doc=>assert.deepEqual(headers(doc),prior));
  artifact('story-instances.json',cases);
});

test('DOCX-K-192 note anchor moves as one object without replacing the note or special IDs',()=>{
  const s=load(notes), type='footnote',from=blocks(s)[1],target=blocks(s)[2], value='核对水位';
  const ids=doc=>doc.ast().word.footnotes.map(n=>n.id);
  const before=ids(s), special=s.ast().word.noteSpecialStories.map(n=>n.id);
  checkpoint(s,{kind:'word.insertNote',noteType:type,paragraphId:from.id,offset:3,text:value});
  const noteId=ids(s).find(id=>!before.includes(id));
  assert.ok(noteId && !special.includes(noteId));
  const check=(doc,expected)=>{
    const refs=getParagraphs(doc).filter(p=>p.runs.some(r=>r.noteReference?.noteId===noteId && r.noteReference.noteType===type));
    const stories=doc.ast().word.footnotes.filter(n=>n.id===noteId);
    assert.deepEqual(refs.map(r=>r.id),expected?[expected]:[]);
    assert.deepEqual(stories.map(n=>n.paragraphId),expected?[expected]:[]);
    if(expected)assert.ok(stories[0].text.includes(value));
    assert.deepEqual(doc.ast().word.noteSpecialStories.map(n=>n.id),special);
  };
  check(s,from.id);
  const command={kind:'word.updateNote',noteType:type,noteId,moveTo:{paragraphId:target.id,offset:4}};
  denied(s,{...command,moveTo:{paragraphId:target.id,offset:target.text.length+1}},/destination/u);
  const content=s.readPart('word/footnotes.xml');
  const moved=checkpoint(s,command);
  assert.deepEqual(moved.changedParts,[s.ast().mainPart.path]);
  assert.deepEqual(s.readPart('word/footnotes.xml'),content);
  check(s,target.id);
  const cold=open(notes,s.serialize());
  check(cold,target.id);
  cold.close();
  checkpoint(s,{kind:'word.deleteNote',noteType:type,noteId});
  assert.ok(s.undo());check(s,target.id);assert.ok(s.redo());
  roundTrip(s,'k192-notes.docx',doc=>{check(doc);assert.deepEqual(ids(doc),before)});
});

test('DOCX-K-199/200/202 revision ownership, view-specific queries and independent resolution',()=>{
  const evidence=[];
  const content=word=>Array.from(paragraphs(word.blocks),p=>p.text);
  for(const name of revisions) {
    const s=load(name), source=s.ast(), w=source.word, state=s.state();
    const summaries=query(s,{scope:'revisions',limit:100}).items;
    assert.equal(summaries.length,w.revisions.length);
    const nativeIds=new Set(['ins','del','moveFrom','moveTo','rPrChange','pPrChange'].flatMap(tag=>
      native(s,tag).map(node=>node.attributes.find(a=>a.name.localName==='id')?.value)));
    assert.equal(new Set(summaries.map(r=>r.id)).size,summaries.length);
    for(const revision of w.revisions){
      const r=summaries.find(item=>item.id===revision.id);
      assert.ok(r.author && r.author===revision.author && r.type===revision.type && r.date===revision.date);
      assert.ok(nativeIds.has(r.id));
      assert.ok(r.paragraphId || r.locations?.every(l=>l.tableId && l.rowId));
      if(r.pairedRevisionId)assert.equal(summaries.find(m=>m.id===r.pairedRevisionId).pairedRevisionId,r.id);
    }
    const deleted=w.revisions.find(r=>r.type==='delete').text.trim();
    for(const mode of ['final','original','markup','original','final']) {
      const expected=mode!=='final';
      const view=s.reviewAst(mode);
      const answer=s.read({scope:'search',query:deleted,reviewMode:mode}).word;
      assert.equal(answer.items.length>0,expected);
      assert.equal(content(view.word).join('\n').includes(deleted),expected);
      assert.strictEqual(s.ast(),source);
      assert.deepEqual(s.state(),state);
    }
    const ids=w.revisions.filter(r=>r.type!=='move-to'||!r.pairedRevisionId).map(r=>r.id);
    for(const resolution of ['accept','reject']) {
      const expected=content(s.reviewAst(resolution==='accept'?'final':'original').word);
      for(const group of [true,false]){
        const d=load(name),original=d.ast();
        const commands=group?[{kind:'word.resolveRevisions',resolution,scope:{ids}}]:
          ids.map(revisionId=>({kind:'word.resolveRevision',revisionId,resolution}));
        for(const c of commands)checkpoint(d,c);
        const check=doc=>{
          assert.deepEqual(content(doc.ast().word),expected);
          assert.equal(doc.ast().word.revisions.length,0);
        };
        check(d);
        for(const c of commands)assert.ok(d.undo());
        assert.strictEqual(d.ast(),original);
        assert.deepEqual(d.ast().word.revisions,w.revisions);
        for(const c of commands)assert.ok(d.redo());
        roundTrip(d,'k202-'+resolution+'-'+(group?'group-':'single-')+name,check);
        evidence.push({name,resolution,group,ids,expected:hash(expected),summaries});
      }
    }
    checkpoint(s,{kind:'word.insertParagraph',text:'独立尾段'});
    roundTrip(s,'k199-retained-'+name,doc=>{
      assert.deepEqual(doc.ast().word.revisions.map(r=>[r.id,r.type,r.author,r.date,r.pairedRevisionId]),
        w.revisions.map(r=>[r.id,r.type,r.author,r.date,r.pairedRevisionId]));
    });
  }
  artifact('revision-ownership.json',evidence);
});

test('DOCX-K-210 an authored prompt is distinct from user content after saving and clearing',async()=>{
  const name='mokrew-docx-visual-placeholder-20261210-01.docx',s=load(name);
  const control=doc=>doc.ast().word.contentControls[0];
  const {text:prompt,contentControlId}=control(s);
  assert.equal(control(s).showingPlaceholder,true);
  const fill=value=>({kind:'word.updateContentControl',contentControlId,value});
  checkpoint(s,fill('中文输入'));
  assert.equal(control(s).text,'中文输入');
  assert.ok(!control(s).showingPlaceholder);
  const file=s.save();s.close();
  const cold=open(name,file);
  const glossary=control(cold).placeholderDocumentPart;
  assert.ok(glossary);
  assert.equal(cold.ast().word.glossary.find(entry=>entry.name===glossary).blocks[0].text,prompt);
  checkpoint(cold,fill(''));
  assert.equal((await cold.validateSchema()).invalidParts,0);
  roundTrip(cold,'k210-cleared.docx',doc=>{
    assert.equal(control(doc).text,prompt);
    assert.equal(control(doc).showingPlaceholder,true);
    assert.equal(doc.ast().word.glossary.length,1);
  });
  const form=load('docx-06-content-controls.docx');
  const [,date,menu]=form.ast().word.contentControls;
  checkpoint(form,{...fill('2024-02-29'),contentControlId:date.contentControlId});
  assert.equal(form.ast().word.contentControls[1].text,'2024-02-29');
  checkpoint(form,{...fill(''),contentControlId:date.contentControlId});
  checkpoint(form,{...fill(''),contentControlId:menu.contentControlId});
  roundTrip(form,'k210-empty.docx',doc=>{
    const [a,b,c]=doc.ast().word.contentControls;
    assert.equal(a.text,'NB-012');
    assert.equal(b.date?.fullDate,undefined);
    assert.equal(b.text,'');
    assert.equal(c.text,'');
  });
});

test('DOCX-K-210 an explicit false placeholder flag never captures a previous user value in the glossary',()=>{
  const name='mokrew-docx-visual-placeholder-20261210-01.docx',parts=unzipSync(fixture(name)),key='word/document.xml';
  parts[key]=strToU8(strFromU8(parts[key]).replace('<w:showingPlcHdr/>','<w:showingPlcHdr w:val="0"/>')
    .replace('Type a location here','Former private value'));
  const s=open(name,zipSync(parts)),first=doc=>doc.ast().word.contentControls[0];
  assert.equal(first(s).text,'Former private value');
  assert.ok(!first(s).showingPlaceholder);
  checkpoint(s,{kind:'word.updateContentControl',contentControlId:first(s).contentControlId,value:'Current'});
  roundTrip(s,'k210-not-a-prompt.docx',doc=>{
    assert.equal(first(doc).text,'Current');
    assert.ok(!first(doc).placeholderDocumentPart);
    assert.ok(!doc.ast().word.glossary?.length);
  });
});

test('DOCX-K-095 body-adjacent regions share selection offsets without creating a body paragraph',()=>{
  const s=load(separate),body=blocks(s).map(b=>[b.id,b.text]),evidence=[];
  const sectionId=s.ast().word.sections[0].id;
  for(const kind of ['footer','footnote','endnote']){
    const st=story(s,kind),id=query(s,{scope:'stories',id:st.id}).items[0].id;
    const address={scope:'paragraph',id,storyId:st.id};
    const value=doc=>query(doc,address).text;
    const initial=value(s);
    const cmd=(startOffset,endOffset,text)=>({...(kind==='footer'?{kind:'word.editPageStory',sectionId,story:kind,
      type:'default',action:'editRange'}:{kind:'word.editNoteRange',noteType:kind,noteId:st.id.split(':').at(-1)}),
      paragraph:0,startOffset,endOffset,text});
    const expected=initial.slice(0,1)+'汉。'+initial.slice(1);
    checkpoint(s,cmd(1,1,'汉。'));assert.equal(value(s),expected);
    checkpoint(s,cmd(3,3,'\n'));assert.equal(value(s),expected.slice(0,3)+'\n'+expected.slice(3));
    checkpoint(s,cmd(3,4,''));assert.equal(value(s),expected);
    evidence.push({address,expected});
    assert.deepEqual(blocks(s).map(b=>[b.id,b.text]),body);
  }
  roundTrip(s,'k095-regions.docx',doc=>{
    for(const {address,expected} of evidence)assert.equal(query(doc,address).text,expected);
    assert.deepEqual(blocks(doc).map(b=>[b.id,b.text]),body);
  });
  artifact('k095-regions.json',evidence);
});

test('DOCX UI-E073 multiline plain controls expose interior and final breaks at the same offsets to readers and editors',()=>{
  const name='docx-39-west-reach-calibration-release.docx',s=load(name);
  const controls=s.ast().word.contentControls;
  const id=controls.find(c=>c.title==='Permit number').contentControlId;
  const date=controls.find(c=>c.title==='Reviewed date').contentControlId;
  const command=(startOffset,endOffset,text)=>({kind:'word.updateContentControl',contentControlId:id,
    range:{startOffset,endOffset,text}});
  const check=(doc,expected)=>{
    assert.equal(doc.ast().word.contentControls.find(c=>c.contentControlId===id).text,expected);
    assert.equal(query(doc,{scope:'controls',id}).control.text,expected);
    assert.equal(query(doc,{scope:'controls',id:date}).control.text,'22 Jan 2025');
  };
  check(s,'R-620');
  checkpoint(s,command(3,3,'\n'));
  check(s,'R-6\n20');
  checkpoint(s,command(4,4,'续'));
  check(s,'R-6\n续20');
  checkpoint(s,command(3,4,''));
  check(s,'R-6续20');
  checkpoint(s,command(6,6,'\n'));
  roundTrip(s,'e073-trailing-break.docx',doc=>check(doc,'R-6续20\n'));
});

test('DOCX-K-095/210 block and inline control ranges preserve rich runs, literal line breaks and neighbors',()=>{
  const name='docx-06-content-controls.docx',s=load(name);
  checkpoint(s,{kind:'word.insertContentControl',controlType:'rich-text',title:'受控测试',value:'字号'});
  const id=s.ast().word.contentControls.at(-1).contentControlId;
  const cmd=(startOffset,endOffset,text,extra={})=>({kind:'word.updateContentControl',contentControlId:id,
    range:{startOffset,endOffset,text,...extra}});
  const current=doc=>query(doc,{scope:'controls',id}).control.text;
  const bodyCount=blocks(s).length;
  checkpoint(s,cmd(1,1,'汉。',{format:{bold:true}}));
  assert.equal(current(s),'字汉。号');
  checkpoint(s,cmd(1,3,'',{formatOnly:true,format:{color:'#BC330D'}}));
  checkpoint(s,cmd(3,3,'\n'));assert.equal(current(s),'字汉。\n号');
  checkpoint(s,cmd(3,4,''));assert.equal(current(s),'字汉。号');
  const inspect=doc=>{
    assert.equal(blocks(doc).length,bodyCount);
    assert.equal(doc.ast().word.contentControls[0].text,'NB-012');
    assert.equal(current(doc),'字汉。号');
  };
  inspect(s);
  const buffer=s.save(), xml=unzipSync(buffer), path='word/document.xml';
  const raw=strFromU8(xml[path]);
  assert.match(raw,/BC330D/u);
  assert.match(raw,/w:b[ />][\s\S]{0,145}汉。/u);
  const at=raw.indexOf('</w:sdtContent>',raw.indexOf('受控测试'));
  assert.ok(at>0);
  xml[path]=strToU8(raw.slice(0,at)+'<w:p><w:r><w:t>下一段</w:t></w:r></w:p>'+raw.slice(at));
  const multiple=open(name,zipSync(xml));
  assert.equal(current(multiple),'字汉。号\n下一段');
  denied(multiple,cmd(3,6,'跨段'),/within one/u);
  checkpoint(multiple,cmd(6,6,'甲'));
  roundTrip(multiple,'k095-two-blocks.docx',doc=>assert.equal(current(doc),'字汉。号\n下甲一段'));
  roundTrip(s,'k095-control.docx',inspect);
  const single=unzipSync(fixture(name));
  const inline=strFromU8(single[path]).replace(/<w:text\s*\/>/u,'<w:richText/>');
  single[path]=strToU8(inline);
  const a=open(name,zipSync(single)),control=a.ast().word.contentControls[0];
  assert.equal(control.type,'rich-text');
  const n=control.text.length;
  checkpoint(a,{...cmd(n,n,'\n'),contentControlId:control.contentControlId});
  roundTrip(a,'k095-inline-newline.docx',doc=>assert.equal(doc.ast().word.contentControls[0].text,'NB-012\n'));
});

test('DOCX-K-209 imported nested row, cell, block and inline controls remain addressable and independent',()=>{
  const name='docx-06-content-controls.docx';
  const archive=unzipSync(fixture(name));
  const end=tag=>'<w:sdtEndPr><w:rPr><w:color w:val="'+({key:'123456',blank:'789ABC',hint:'654321',block:'AABBCD',cell:'CCEEAA',row:'002244'})[tag]+'"/></w:rPr></w:sdtEndPr>';
  const sdt=(id,tag,content,extra='')=>'<w:sdt><w:sdtPr><w:alias w:val="'+tag+'"/><w:tag w:val="'+tag+'"/><w:id w:val="'+id+'"/>'+extra+'</w:sdtPr>'+end(tag)+'<w:sdtContent>'+content+'</w:sdtContent></w:sdt>';
  const inline=sdt(700,'key','<w:r><w:t>待填</w:t></w:r>','<w:text/>');
  const blank=sdt(701,'blank','<w:r><w:t></w:t></w:r>','<w:text/>');
  const hint=sdt(702,'hint','<w:r><w:t>待填</w:t></w:r>','<w:placeholder><w:docPart w:val="HeaderPrompt"/></w:placeholder><w:showingPlcHdr/><w:text/>');
  const block=sdt(703,'block','<w:p>'+inline+blank+hint+'</w:p>');
  const cell=sdt(704,'cell','<w:tc>'+block+'</w:tc>');
  const row=sdt(705,'row','<w:tr>'+cell+'<w:tc><w:p><w:r><w:t>相邻</w:t></w:r></w:p></w:tc></w:tr>');
  const table='<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2400"/><w:gridCol w:w="2400"/></w:tblGrid>'+row+'</w:tbl>';
  const xml=strFromU8(archive['word/document.xml']);
  assert.ok(xml.includes('<w:body>'));
  archive['word/document.xml']=strToU8(xml.replace(/<w:body>[\s\S]*?<\/w:body>/u,'<w:body>'+table+'<w:p/></w:body>'));
  const base64=Buffer.from(zipSync(archive)).toString('base64');
  const list=s=>query(s,{scope:'controls',limit:100}).items;
  const form=load(name), original=list(form);
  for(const item of original) {
    assert.equal(item.level,'inline');
    assert.ok(item.paragraphId);
    assert.equal(query(form,{scope:'controls',id:item.id}).control.text,item.text);
  }
  for(let i=1;i<=2;i++) {
    form.apply({kind:'word.insertDocumentContent',base64});
    assert.equal(list(form).length,original.length+i*6);
    form.undo();
    assert.equal(list(form).length,original.length+(i-1)*6);
    form.redo();
  }
  const keys=list(form).filter(x=>x.tag==='key');
  assert.equal(keys.length,2);
  form.apply({kind:'word.updateContentControl',contentControlId:keys[1].id,value:'单独编辑'});
  roundTrip(form,'k209-control-levels.docx',s=>{
    const controls=list(s);
    assert.equal(new Set(controls.map(x=>x.id.split(':').at(-1))).size,controls.length);
    assert.deepEqual(controls.filter(x=>x.tag==='key').map(x=>x.text),['待填','单独编辑']);
    for(const key of controls.filter(x=>x.tag==='key')) {
      const parent=c=>controls.find(p=>p.id===c.parentContentControlId);
      const block=parent(key),cell=parent(block),row=parent(cell);
      assert.deepEqual([key,block,cell,row].map(c=>c.level),['inline','block','cell','row']);
      assert.equal(key.rowId,row.rowId);
      assert.equal(key.cellId,cell.cellId);
      assert.equal(query(s,{scope:'controls',id:cell.id}).control.members.items[0],cell.cellId);
      const adjacent=controls.filter(c=>c.parentContentControlId===block.id);
      assert.equal(adjacent.find(c=>c.tag==='blank').text,'');
      assert.ok(!key.showingPlaceholder);
      const placeholder=adjacent.find(c=>c.tag==='hint');
      assert.equal(placeholder.showingPlaceholder,true);
      assert.equal(placeholder.placeholderDocumentPart,'HeaderPrompt');
    }
    assert.equal(getParagraphs(s).filter(p=>p.text==='相邻').length,2);
    const ids=s.ast().word.contentControls.map(c=>c.id);
    assert.equal(new Set(ids).size,15);
    assert.deepEqual(ids.slice(0,3),['700','701','702']);
    const xml=strFromU8(unzipSync(s.serialize())['word/document.xml']);
    const tags={key:'r',blank:'r',hint:'r',block:'p',cell:'tc',row:'tr'};
    for(const [tag,child] of Object.entries(tags)){
      const tail='</w:sdtPr>'+end(tag)+'<w:sdtContent><w:'+child;
      const endings=xml.split(tail).slice(1);
      assert.equal(endings.length,2,tag);
      assert.ok(endings.every(suffix=>/^[ >]/u.test(suffix)));
      const nodes=native(s,'sdt').filter(node=>node.children.find(n=>n.name?.localName==='sdtPr')?.children
        .find(n=>n.name?.localName==='tag')?.attributes.some(a=>a.name.localName==='val'&&a.value===tag));
      assert.equal(nodes.length,2);
      for(const node of nodes){
        assert.deepEqual(node.children.filter(n=>n.name).map(n=>n.name.localName),['sdtPr','sdtEndPr','sdtContent']);
        const content=node.children.find(n=>n.name?.localName==='sdtContent');
        assert.equal(content.children.find(n=>n.name)?.name.localName,child);
      }
      const copies=controls.filter(c=>c.tag===tag);
      assert.equal(copies.length,2);
      assert.deepEqual(copies.map(c=>c.type),Array(2).fill(child==='r'?'plain-text':'rich-text'));
    }
    artifact('k209-controls.json',controls);
  });
});

test('DOCX-K-168 object capabilities, owning paragraphs and untouched linked parts survive edits on both sides',()=>{
  const report=[];
  for(const [prefix,kind,operation] of [['07','equation','word.editMathSlot'],['45','chart','word.updateChart'],
    ['55','diagram','word.updateDiagram'],['87','embedded-object','word.setEmbeddedObjectPreview'],['07','retained',null]]) {
    const name=readdirSync(input).find(f=>f.startsWith('docx-'+prefix+'-') && f.endsWith('.docx'));
    const parts=unzipSync(fixture(name));
    if(kind==='retained') {
      const xml=strFromU8(parts['word/document.xml']);
      const updated=xml.replace(/<a:graphicData\b[^>]*>[\s\S]*?<\/a:graphicData>/u,
        '<a:graphicData uri="urn:opaque-probe"><p:test xmlns:p="urn:opaque-probe"/></a:graphicData>');
      assert.notEqual(xml,updated);
      parts['word/document.xml']=strToU8(updated);
    }
    const s=open(name,zipSync(parts));
    const scope=kind==='equation'?'equations':'drawings';
    const find=doc=>query(doc,{scope}).items.find(x=>x.objectKind===kind);
    const item=find(s);
    assert.ok(item?.paragraphId,kind);
    assert.equal(item.access,kind==='embedded-object'||!operation?'preserve':'editable');
    if(operation)assert.ok(item.operations.includes(operation));
    else assert.deepEqual(item.operations,[]);
    const full=query(s,{scope,id:item.id}).item;
    if(kind==='embedded-object') {
      assert.equal(item.previewOnly,true);
      assert.ok(parts[item.previewResourceId]);
      assert.equal(item.objectResourceId,item.objectPartPath);
    }
    if(kind!=='equation')assert.ok(item.width>0 && item.height>0);
    const intact=doc=>{
      const after=find(doc);
      assert.ok(after);
      for(const key of ['access','operations','objectPartPath','relationshipId','width','height','objectResourceId','previewResourceId','graphicUri'])
        assert.deepEqual(after[key],item[key],kind+' '+key);
      assert.ok(getParagraphs(doc).some(p=>p.id===after.paragraphId));
      if(kind==='equation')assert.deepEqual(query(doc,{scope,id:after.id}).item.linear,full.linear);
    };
    const checkSaved=doc=>{
      const archive=unzipSync(doc.serialize());
      for(const [path,data] of Object.entries(parts))if(path.endsWith('.rels')||path===item.objectPartPath||path===item.previewResourceId)
        assert.deepEqual(archive[path],data,path);
      if(kind==='retained')assert.match(strFromU8(archive['word/document.xml']),/urn:opaque-probe/u);
    };
    const body=getParagraphs(s);
    const index=body.findIndex(p=>p.id===item.paragraphId);
    assert.ok(index>0);
    for(const [i,id] of [body[index-1].id,item.paragraphId].entries()) {
      s.apply({kind:'word.insertParagraph',afterParagraphId:id,text:'插入'+i});
      intact(s);s.undo();intact(s);s.redo();intact(s);
    }
    checkSaved(s);
    const reopened=open(name,s.save());s.close();
    intact(reopened);
    for(const i of [1,0]) {
      const paragraphId=getParagraphs(reopened).find(p=>p.text==='插入'+i).id;
      reopened.apply({kind:'word.deleteParagraph',paragraphId});
      intact(reopened);reopened.undo();intact(reopened);reopened.redo();intact(reopened);
    }
    const bytes=reopened.save();
    reopened.close();
    artifact('k168-'+kind+'.docx',bytes);
    const cold=open(name,bytes);intact(cold);checkSaved(cold);cold.close();
    report.push({name,item});
  }
  artifact('k168-access.json',report);
});

test('DOCX-K-179 heading dependents refresh once, cyclic and missing sources retain their cached text',()=>{
  const name='docx-06-content-controls.docx';
  const parts=unzipSync(fixture(name));
  const f=(code,result)=>'<w:fldSimple w:instr="'+code+'"><w:r><w:t>'+result+'</w:t></w:r></w:fldSimple>';
  let count=0;
  const p=(v,mark)=>'<w:p>'+(mark?'<w:bookmarkStart w:id="'+ ++count+'" w:name="'+mark+'"/>'+v+'<w:bookmarkEnd w:id="'+count+'"/>':v)+'</w:p>';
  const xml=p(f('REF Later','old0'))+p(f('REF Caption','old1'),'Later')+
    p('<w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:r><w:t>title</w:t></w:r>','Caption')+
    p(f('REF B','cacheA'),'A')+p(f('REF A','cacheB'),'B')+p(f('REF A','wait'))+
    p(f('REF Gone','keep'))+p(f('DATE','pinned'))+p(f('PAGEREF Caption','0'))+
    p(f('TOC \\o &quot;1-3&quot;','old contents'));
  parts['word/document.xml']=strToU8(strFromU8(parts['word/document.xml']).replace(/<w:body>[\s\S]*?<\/w:body>/u,'<w:body>'+xml+'</w:body>'));
  const s=open(name,zipSync(parts));
  const ids=s.ast().word.fields.map(r=>r.id);
  const heading=getParagraphs(s)[2].id;
  const view=doc=>getParagraphs(doc).map(p=>p.text);
  const problem=ids.slice(2,6);
  const original=s.ast();
  const warning=s.apply({kind:'word.refreshFields',fieldIds:problem});
  assert.equal(warning.changed,false);
  assert.strictEqual(s.ast(),original);
  assert.deepEqual(warning.diagnostics.map(d=>d.reason).sort(),['field-bookmark-missing','field-cycle','field-cycle','field-dependency-blocked']);
  assert.equal(s.undo(),false);
  const graph=ids.map(id=>query(s,{scope:'fields',id}).dependencies);
  assert.deepEqual(graph[0].inputs.items,[ids[1]]);
  assert.equal(graph[3].problem,'field-cycle');
  artifact('k179-dependencies.json',{graph,diagnostics:warning.diagnostics});
  s.apply({kind:'word.editTextSelection',paragraphId:heading,startOffset:0,endOffset:5,text:'新标题'});
  const before=view(s);
  const refresh={kind:'word.refreshFields',changedParagraphIds:[heading],pagination:{
    count:8,paragraphs:{[heading]:{label:'8',physical:8,section:1,sectionPages:8}},fields:{}}};
  s.apply(refresh);
  s.undo();assert.deepEqual(view(s),before);s.redo();
  roundTrip(s,'k179-fields.docx',doc=>{
    assert.deepEqual(view(doc),['新标题','新标题','新标题','cacheA','cacheB','wait','keep','pinned','8','新标题\t8']);
  });
});

test('WM-21 distinguishes missing, inherited, explicitly shared and explicitly empty page story targets',async()=>{
  const report=[];
  const main='word/document.xml',rels='word/_rels/document.xml.rels',types='[Content_Types].xml';
  const word='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const relationship='http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
  const attr=(tag,key)=>new RegExp(' '+key+'="([^"]+)"').exec(tag)?.[1];
  const sections=parts=>strFromU8(parts[main]).match(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/gu);
  const inputs=unzipSync(fixture(variants));
  const layout=sections(inputs)[1];
  for(const side of ['header','footer'])for(const slot of ['first','default','even']){
    const parts={...inputs},root=side==='header'?'hdr':'ftr',prefix='wm21-'+side+'-'+slot;
    const content=(suffix,label)=>{
      const path='word/'+side+suffix+'.xml';
      const run=label?'<w:r><w:t>'+label+'</w:t></w:r>':'';
      parts[path]=strToU8('<w:'+root+' xmlns:w="'+word+'"><w:p>'+run+'</w:p></w:'+root+'>');
      parts[types]=strToU8(strFromU8(parts[types]).replace('</Types>','<Override PartName="/'+path+
        '" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.'+side+'+xml"/></Types>'));
      return path;
    };
    const common=content('8','Base '+slot),blank=content('9','');
    const links=[['rShared',common],['rAlias',common],['rBlank',blank]];
    parts[rels]=strToU8(strFromU8(parts[rels]).replace('</Relationships>',links.map(([id,file])=>
      '<Relationship Id="'+id+'" Type="'+relationship+side+'" Target="'+file.slice(5)+'"/>').join('')+'</Relationships>'));
    const ids=[null,'rShared',null,'rAlias','rShared','rBlank',null];
    const make=id=>id?layout.replace('<w:sectPr>','<w:sectPr><w:'+side+'Reference w:type="'+slot+'" r:id="'+id+'"/>'):layout;
    const body=ids.map((id,i)=>'<w:p>'+(i<ids.length-1?'<w:pPr>'+make(id)+'</w:pPr>':'')+
      '<w:r><w:t>Station '+(i+1)+'</w:t></w:r></w:p>').join('')+make(ids.at(-1));
    parts[main]=strToU8(strFromU8(parts[main]).replace(/<w:body>[\s\S]*?<\/w:body>/u,'<w:body>'+body+'</w:body>'));
    const input=zipSync(parts),name=prefix+'.docx',doc=open(name,input);
    const inspect=(session,changed)=>{
      const w=session.ast().word;
      assert.equal(w.evenAndOddHeaders,true);
      assert.equal(w.sections.length,ids.length);
      assert.ok(w.sections.every(section=>section.differentFirstPage));
      const slots=w.sections.map(s=>s[side+'s'].find(f=>f.type===slot));
      const local=slots[3].partPath;
      assert.equal(local!==common,changed);
      assert.deepEqual(slots.map(s=>s?.partPath??null),[null,common,common,local,common,blank,blank]);
      assert.deepEqual(slots.map(s=>s?.inherited??null),[null,false,true,false,false,false,true]);
      assert.deepEqual(slots.map(s=>s?.blocks[0].text??null),
        [null,'Base '+slot,'Base '+slot,(changed?'Local ':'Base ')+slot,'Base '+slot,'','']);
      return local;
    };
    const original=await doc.validateSchema();
    assert.equal(original.invalidParts,0,JSON.stringify(original));
    inspect(doc,false);
    checkpoint(doc,{kind:'word.editPageStory',story:side,type:slot,action:'setText',
      sectionId:doc.ast().word.sections[3].id,paragraph:0,slot:0,text:'Local '+slot});
    const local=inspect(doc,true);
    const bytes=doc.save();
    doc.close();
    artifact(name,bytes);
    const cold=open(name,bytes);
    assert.equal(inspect(cold,true),local);
    const schema=await cold.validateSchema();
    assert.equal(schema.invalidParts,0,JSON.stringify(schema));
    cold.close();
    const after=unzipSync(bytes);
    const allLinks=strFromU8(after[rels]).match(/<Relationship\b[^>]*>/gu);
    const effective=sections(after).map(s=>{
      assert.match(s,/<w:titlePg\s*\/>/u);
      const references=s.match(/<w:(?:header|footer)Reference\b[^>]*>/gu)??[];
      if(!references.length)return null;
      assert.equal(references.length,1);
      const ref=references[0];
      assert.ok(ref.startsWith('<w:'+side+'Reference '));
      assert.equal(attr(ref,'w:type'),slot);
      const id=attr(ref,'r:id'),matching=allLinks.filter(link=>attr(link,'Id')===id);
      assert.equal(matching.length,1);
      assert.equal(attr(matching[0],'Type'),relationship+side);
      const path='word/'+attr(matching[0],'Target');
      assert.ok(after[path]);
      return {id,path};
    });
    assert.deepEqual(effective.map(r=>r?.path??null),[null,common,null,local,common,blank,null]);
    assert.notEqual(effective[3].id,effective[1].id);
    assert.deepEqual(after[common],parts[common]);
    assert.deepEqual(after[blank],parts[blank]);
    assert.deepEqual(after['word/settings.xml'],inputs['word/settings.xml']);
    assert.match(strFromU8(after['word/settings.xml']),/<w:evenAndOddHeaders\s*\/>/u);
    assert.ok(strFromU8(after[local]).includes('Local '+slot));
    assert.ok(strFromU8(after[types]).includes('PartName="/'+local+'"'));
    report.push({side,slot,ids,effective,local,
      checked:[original.checkedParts,schema.checkedParts],invalid:[original.invalidParts,schema.invalidParts],
      sha256:createHash('sha256').update(bytes).digest('hex')});
  }
  artifact('wm21-relationships.json',report);
});

test('WM-09 ordinary document tags retain static lock metadata, typed values and distinct repeat copies',async()=>{
  const formName='docx-06-content-controls.docx',tableName='docx-43-east-canal-shift-register.docx',part='word/document.xml';
  const side=unzipSync(fixture(formName));
  const locks=['sdtLocked','contentLocked','sdtContentLocked'];
  let index=0;
  side[part]=strToU8(strFromU8(side[part]).replaceAll('<w:sdtPr>',()=>'<w:sdtPr><w:lock w:val="'+locks[index++]+'"/>'));
  const bytes=zipSync(side),doc=open(formName,bytes);
  const hints=doc.ast().word.contentControls.map(c=>[c.id,c.type,c.level,c.lock]);
  assert.deepEqual(hints,[['700','plain-text','inline','control'],['701','date','inline','content'],['702','dropdown','inline','both']]);
  assert.deepEqual(Buffer.from(doc.serialize()),Buffer.from(bytes));
  doc.close();
  const normal=load(formName);
  const update=(n,params)=>({kind:'word.updateContentControl',contentControlId:normal.ast().word.contentControls[n].contentControlId,...params});
  denied(normal,update(0,{range:{startOffset:1,endOffset:1,text:'\n'}}),/one line/iu);
  denied(normal,update(1,{value:'2025-02-29'}),/calendar date/iu);
  denied(normal,update(2,{value:'unlisted'}),/declared items/iu);
  const schema=async s=>(await s.validateSchema()).issues.map(issue=>[issue.part,issue.xpath]);
  const formIssues=await schema(normal);
  checkpoint(normal,update(1,{value:'2024-02-29'}));
  const after=open(formName,normal.save());
  normal.close();
  assert.equal(after.ast().word.contentControls[1].text,'2024-02-29');
  assert.deepEqual(await schema(after),formIssues);
  after.close();
  const table=load(tableName),tableIssues=await schema(table);
  const get=s=>s.ast().word.contentControls;
  assert.deepEqual(get(table).map(c=>c.id),['4301','4302','4303','4304','4305','4306']);
  const group=get(table)[1].contentControlId;
  checkpoint(table,{kind:'word.insertRepeatingSectionItem',contentControlId:group,itemIndex:0,position:'after',copy:true});
  const inserted=get(table).map(c=>c.id);
  assert.equal(new Set(inserted).size,8);
  assert.deepEqual([inserted[0],inserted[1],inserted[2],inserted[3],...inserted.slice(6)],['4301','4302','4303','4304','4305','4306']);
  const name='wm09-repeat.docx',saved=table.save();
  table.close();
  artifact(name,saved);
  const cold=open(name,saved);
  const copied=get(cold);
  assert.deepEqual(copied.map(c=>c.id),inserted);
  assert.deepEqual(copied.slice(4,6).map(c=>[c.level,c.type,c.text]),copied.slice(2,4).map(c=>[c.level,c.type,c.text]));
  assert.deepEqual(await schema(cold),tableIssues);
  cold.close();
  artifact('wm09-summary.json',{hints,inserted,formIssues,tableIssues});
});
