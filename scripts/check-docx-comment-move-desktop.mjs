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
import {strFromU8,unzipSync} from 'fflate';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';
import {installMemoryClipboard} from './docx-memory-clipboard.mjs';
import {paperTextDrag} from './docx-paper-drag.mjs';

const name='docx-81-spillway-review-count-and-anchors.docx';
export const moveCommentFixtures=[name];
const id='word:para:00008102',duplicate='word:para:00008105';
const line=key=>'p[data-paragraph="'+key+'"]';
const source=line(id),tail=line(duplicate);
const initial='Open blue relay latch before shift.';
const moved='Open latch blue relay before shift.';
const note={blue:'Check the blue indicator.',latch:'Check this latch.'};
const btn=text=>'button[aria-label="'+text+'"]:enabled';
const pane='.word-comments:not([hidden])';
const digest=b=>createHash('sha256').update(b).digest('hex');

export async function checkMoveComment(context){
 const {call,evaluate,project,host,activeDocument,resize,toggleMax,shot,hit,until,saveDocument,
   waitForForm,reopenSavedOffice,passed}=context;
 const {scenario,word,status,history,observe,record}=localDocxDriver(context);
 const clipboard=await installMemoryClipboard(context);
 const drag=paperTextDrag(call,evaluate);
 const frames=()=>evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))');
 const ids={},steps=[];
 const file=join(project,name),sourceHash=digest(readFileSync(file));
 const highlights=()=>evaluate(`Array.from(CSS.highlights.get('word-comment-selected')||[],point=>{
  const r=new Range();r.setStart(point.startContainer,point.startOffset);r.setEnd(point.endContainer,point.endOffset);
  const p=point.startContainer.parentElement.closest('[data-paragraph]');
  return [p?.dataset.paragraph,p?.closest('[data-document-page]')?.dataset.documentPage,r.toString()];
 })`);
 const view=()=>evaluate(`(()=>{
   const read=q=>Array.from(document.querySelectorAll(q+' .word-run'),s=>s.textContent).join('');
   const all=q=>Array.from(document.querySelectorAll(q));
   return {cards:all('.word-comments:not([hidden]) [data-word-comment-thread]').map(c=>c.dataset.wordCommentThread),
    active:document.querySelector('[data-word-comment-active=true]')?.dataset.wordCommentThread,
    text:read('${source}'),last:read('${tail}'),
    markers:all('${source} [data-word-comment-marker]').map(m=>m.dataset.wordCommentMarker),
    lastMarkers:all('${tail} [data-word-comment-marker]').length,
    anchors:all('[data-word-comment-marker]').map(m=>m.closest('[data-paragraph]')?.dataset.paragraph)};
 })()`);
 const showPane=async()=>{
  if(!await evaluate('!!document.querySelector('+JSON.stringify(pane)+')'))
   await hit('open the review pane','.document-reading-controls '+btn('批注窗格'));
  await observe(pane);
 };
 const select=async(a,b)=>{
  await frames();
  const points=await drag(source,a,b);
  await frames();
  assert.equal(await evaluate('getSelection().toString()'),initial.slice(a,b));
  return points;
 };
 const add=async key=>{
  const prior=await status(),a=initial.indexOf(key);
  await select(a,a+key.length);
  await hit('annotate '+key,'.document-ribbon '+btn('新建批注'));
  await hit('focus new comment','.form-popover textarea');
  await call('Input.insertText',{text:note[key]});
  await hit('publish comment on '+key,'.form-popover button[type=submit]');
  await waitForForm();
  await until(async()=>(await status()).cursor===prior.cursor+1,'commit '+key+' once');
  const c=(await word()).comments.find(c=>c.text===note[key]);
  assert.ok(c);ids[key]=c.id;
 };
 const locate=async key=>{
  const target=ids[key];
  await showPane();
  await hit('locate the selected anchor '+key,'[data-word-comment-locate="'+target+'"]');
  await until(async()=> (await view()).active===target && (await highlights()).some(h=>h[2]===key),'highlight '+key+' in the original paragraph');
  const ranges=await highlights();
  assert.deepEqual(ranges,[[id,'1',key]]);
  return ranges;
 };
 const inspect=async(step,expected,keys,active)=>{
  const current=await status(),doc=await word();
  const body=doc.blocks.find(p=>p.id===id);
  assert.equal(body.text,expected);
  assert.equal(doc.blocks.find(p=>p.id===duplicate).text,initial);
  const relay=body.runs.find(r=>r.text==='relay');
  assert.equal(relay.bold,true);assert.equal(relay.color,'#225787');
  const comments=doc.comments;
  const docId=await activeDocument();
  let result=await host.runtime.dispatch('tool.invoke',{workspace:context.workspace.id,name:'document_read',input:{id:docId,word:{scope:'comments'}}});
  if(result.detailResource)result=JSON.parse(host.runtime.resources.bytes(result.detailResource).toString());
  assert.equal(result.ok,true,result.text);
  const agent=JSON.parse(result.text);
  assert.deepEqual(agent.source,{kind:'session',id:docId,revision:current.revision});
  const agentRows=agent.content.word.items;
  assert.equal(comments.length,keys.length);
  assert.equal(agentRows.length,keys.length);
  const anchors=[];
  for(const key of keys){
   const start=expected.indexOf(key),end=start+key.length;
   for(const rows of [comments,agentRows]){
    const c=rows.find(c=>c.id===ids[key]);assert.ok(c,JSON.stringify(rows));
    assert.deepEqual([c.text,c.startParagraphId,c.startOffset,c.endParagraphId,c.endOffset,c.referenceParagraphId,c.referenceOffset],
      [note[key],id,start,id,end,id,end]);
   }
   anchors.push({key,id:ids[key],start,end});
  }
  const ranges=active?await locate(active):[];
  const paper=await until(async()=>{
   const v=await view();
   return v.cards.length===keys.length && v.markers.length===keys.length && v.text===expected && v.last===initial && v;
  },'paper markers, comment count and source text at '+step);
  assert.deepEqual([...paper.cards].sort(),keys.map(k=>ids[k]).sort());
  assert.deepEqual([...paper.markers].sort(),keys.map(k=>ids[k]).sort());
  assert.deepEqual(paper.anchors,keys.map(()=>id));assert.equal(paper.lastMarkers,0);
  if(step!=='reopened')assert.equal(digest(readFileSync(file)),sourceHash);
  steps.push({step,revision:current.revision,cursor:current.cursor,dirty:current.dirty,anchors,paper,ranges});
 };
 try{
  await resize(1670,1020);
  await scenario(name);
  await observe(tail);
  await hit('show Review commands','[role=tab][aria-label="审阅"]');
  const first=await status();
  assert.equal((await word()).comments.length,0);
  await add('blue');
  await inspect('blue',initial,['blue'],'blue');
  await add('latch');
  assert.notEqual(ids.blue,ids.latch);
  await inspect('two',initial,['blue','latch'],'blue');
  await shot('docx-e080-two-comments');
  await hit('open actions on blue','[data-word-comment-thread="'+ids.blue+'"] '+btn('更多批注操作'));
  await hit('remove blue only','[role=menuitem][aria-label="删除批注线程"]');
  await until(async()=>(await status()).cursor===first.cursor+3,'delete one of two comments');
  await inspect('delete-blue',initial,['latch'],'latch');
  await shot('docx-e080-one-comment');
  // Include the space following the anchor. Only the word belongs to the comment.
  const selection=await select(16,22);
  const [from,to]=await evaluate(`(()=>{
   function point(index){
    for(const run of document.querySelectorAll('${source} .word-run')){
     const walker=document.createTreeWalker(run,NodeFilter.SHOW_TEXT);
     while(walker.nextNode()){
      const n=walker.currentNode;
      if(index>=n.length){index-=n.length;continue;}
      const r=new Range();r.setStart(n,index);r.setEnd(n,index+1);
      const b=r.getBoundingClientRect();
      const x=b.x+b.width*.2,y=b.y+b.height/2;
      if(!run.contains(document.elementFromPoint(x,y)))throw new Error('Move target is obstructed');
      return {x,y};
     }
    }
    throw new Error('No move point');
   }
   return [point(18),point(5)];
  })()`);
  const mouse=(type,pos,buttons)=>call('Input.dispatchMouseEvent',{type,...pos,button:'left',buttons,clickCount:1});
  await mouse('mouseMoved',from,0);
  await mouse('mousePressed',from,1);
  try{
   await mouse('mouseMoved',{x:from.x-10,y:from.y},1);
   await mouse('mouseMoved',to,1);
   await until(()=>evaluate('!!document.querySelector(".word-text-drop-caret[data-word-drop-effect=move]")'),'drop indicator for moving latch');
  }finally{await mouse('mouseReleased',to,0)}
  await until(async()=>(await status()).cursor===first.cursor+4,'commit one paper drag');
  await inspect('move',moved,['latch'],'latch');
  await shot('docx-e080-moved');
  for(const [label,change,expected,keys] of [
   ['撤销',3,initial,['latch']],['撤销',2,initial,['blue','latch']],['重做',3,initial,['latch']],['重做',4,moved,['latch']],
  ]){
   await history(label);
   await until(async()=>(await status()).cursor===first.cursor+change,label+' drag or comment deletion');
   await inspect(label+'-'+change,expected,keys,'latch');
  }
  await saveDocument();
  assert.equal((await status()).dirty,false);
  const saved=readFileSync(file),z=unzipSync(saved);
  const main=strFromU8(z['word/document.xml']),comments=strFromU8(z['word/comments.xml']);
  const ps=main.match(/<w:p\b[^>]*>[^]*?<\/w:p>/gu);
  const owned=ps.find(p=>p.includes('w14:paraId="00008102"'));
  const end=ps.find(p=>p.includes('w14:paraId="00008105"'));
  assert.ok(end);assert.doesNotMatch(end,/<w:comment/u);
  for(const tag of ['commentRangeStart','commentRangeEnd','commentReference']){
   assert.equal(main.split('<w:'+tag+' ').length,2);
   assert.ok(owned.includes('<w:'+tag+' w:id="'+ids.latch+'"'));
  }
  assert.ok(comments.includes(note.latch)&&!comments.includes(note.blue));
  assert.ok(owned.includes('w:color w:val="225787"'));
  await reopenSavedOffice(name,tail);
  await inspect('reopened',moved,['latch'],'latch');
  await shot('docx-e080-reopened');
  record('docx-e080',name,{fixture:name,sourceHash,saved:digest(saved),selection,from,to,steps});
  passed('UI-E080');
 }finally{
  await clipboard.dispose();
  await toggleMax(false);
  await resize(1280,900);
 }
}
