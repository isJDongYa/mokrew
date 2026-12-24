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
import {copyFileSync,readFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync,strFromU8} from 'fflate';
import {assertTestCopy} from './check-docx-t021-desktop.mjs';
import {localDocxDriver, paperCommentCardFixtures} from './check-docx-visual-desktop.mjs';

export const cardFollowFixtures=paperCommentCardFixtures;
const card=id=>'.word-comment-card[data-word-comment-thread="'+id+'"]';
const root='.document-body';
const ribbon='.document-ribbon:not([hidden]) ';
const target=id=>root+' p[data-paragraph="'+id+'"]';
const marker=id=>'[data-word-comment-marker="'+id+'"]';

function projection() {
  const all=q=>[...document.querySelectorAll(q)];
  const body=document.querySelector('.document-body');
  const frame=body.getBoundingClientRect();
  const page=node=>Number(node.closest('[data-document-page]')?.dataset.documentPage);
  const marks=all('[data-word-comment-marker][aria-pressed=true]');
  const cards=all('[data-word-comment-active=true]');
  const links=all('[data-word-comment-leader]');
  const ranges=[...CSS.highlights.get('word-comment-selected')??[]];
  if (marks.length!==1||cards.length!==1||links.length!==1||ranges.length!==1) return;
  const [mark]=marks,[card]=cards,[link]=links,[selection]=ranges;
  const owner=mark.closest('p');
  const range=new Range();
  range.setStart(selection.startContainer,selection.startOffset);
  range.setEnd(selection.endContainer,selection.endOffset);
  const line=[...range.getClientRects()].find(r=>r.height&&r.bottom>frame.top&&r.top<frame.bottom);
  if(!line||!owner.contains(selection.startContainer)||!owner.contains(selection.endContainer)) return;
  const [h,v]=[...link.children].map(n=>n.getBoundingClientRect());
  const box=mark.getBoundingClientRect(),paper=mark.closest('.office-page').getBoundingClientRect();
  const y=box.top+box.height/2, right=owner.getBoundingClientRect().right, middle=line.top+line.height/2;
  const hit=document.elementFromPoint(box.left+box.width/2,y)?.closest('[data-word-comment-marker]');
  const heading=card.querySelector('.word-comment-card-heading').getBoundingClientRect();
  const pane=card.closest('.word-comments').getBoundingClientRect();
  const actions=card.querySelector('.word-comment-actions');
  return {id:card.dataset.wordCommentThread,marker:mark.dataset.wordCommentMarker,leader:link.dataset.wordCommentLeader,
    page:page(mark),paragraph:owner.dataset.paragraph,selected:range.toString(),scroll:body.scrollTop,
    leaderX:h.left-right,leaderEnd:h.right-box.left,leaderY:h.top-y,
    top:v.top-Math.min(y,middle),bottom:v.bottom-Math.max(y,middle),
    hit:hit?.dataset.wordCommentMarker,point:[box.left+box.width/2-paper.left,y-paper.top],
    visible:heading.bottom>=pane.top&&heading.top<=pane.bottom,hover:all('.word-comment-card:hover').map(c=>c.dataset.wordCommentThread),
    opacity:actions&&getComputedStyle(actions).opacity};
}

export async function checkCardFollow(context) {
  const {mouseClick,mousePoint,project,resize,shot,call,evaluate,until,passed,saveDocument,reopenSavedOffice}=context;
  const {scenario,word,status,clickGlyph,cursor,observe,typing,history,record}=localDocxDriver(context);
  const [name]=cardFollowFixtures,original=assertTestCopy(project,name);
  const data={name,source:original.hash,build:readFileSync(join(process.env.MOKREW_DOCUMENT_TREE||'dist/tree','tree-lock.sha256'),'utf8').trim()};
  const log=()=>record('card-follow',null,data);
  const idle=()=>evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
  const move=point=>call('Input.dispatchMouseEvent',{type:'mouseMoved',...point});
  const current=()=>evaluate('('+projection+')()');
  await resize(1540,960);
  await scenario(name);
  const base=await word(),baseline=(await status()).cursor;
  const byId=id=>base.comments.find(c=>c.id===id);
  const para=id=>target(byId(id).startParagraphId);
  const anchor=id=>{
    const comment=byId(id);
    return base.blocks.find(p=>p.id===comment.startParagraphId).text.slice(comment.startOffset,comment.endOffset);
  };
  const active=async(id,page)=>{
    const value=await until(async()=>{
      const currentState=await current();
      return currentState?.id===id&&currentState.marker===id&&currentState.leader===id&&currentState.page===page&&currentState;
    },'one selected range, marker, leader and card '+id+' on page '+page);
    assert.equal(value.paragraph,byId(id).startParagraphId);
    assert.equal(value.selected,anchor(id));
    assert.equal(value.hit,id);
    assert.ok(value.visible);
    for (const k of ['leaderX','leaderEnd','leaderY','top','bottom']) assert.ok(Math.abs(value[k])<=1.1,k+'='+value[k]);
    return value;
  };
  const checkHover=async(id,page)=>{
    await move(await mousePoint(card(id)+' .word-comment-card-heading'));
    const hover=await until(async()=>{const v=await current();return v?.opacity==='1'&&v.hover.includes(id)&&v},'show actions only over the active card');
    assert.deepEqual(hover.hover,[id]);
    await move({x:32,y:18});
    await idle();
    const left=await active(id,page);
    assert.deepEqual(left.hover,[]);
    assert.equal(left.opacity,'0');
    return {hover,left};
  };
  await mouseClick(ribbon+'[role=tab][aria-label="审阅"]');
  await mouseClick(ribbon+'button[aria-label="批注窗格"]');
  await observe(card('42'));
  await clickGlyph(para('42'),byId('42').startOffset+2);
  data.first=await active('42',1);
  const caret=await cursor();
  assert.deepEqual([caret.id,caret.offset,caret.page],[byId('42').startParagraphId,byId('42').startOffset+2,1]);
  data.fromRange=await checkHover('42',1);
  await shot('card-follow-from-paper');
  await mouseClick(card('90')+' > .word-comment-text');
  data.second=await active('90',2);
  assert.ok(data.second.scroll>data.first.scroll);
  data.fromCard=await checkHover('90',2);
  await shot('card-follow-from-card');
  assert.equal((await status()).cursor,baseline);
  assert.equal(original.check(),original.hash);
  log();
  passed('UI-E077');
  await mouseClick('[data-word-comment-locate="42"]');
  data.back=await active('42',1);
  const toggle=card('42')+' .word-comment-expand';
  assert.ok(await evaluate('!!document.querySelector('+JSON.stringify(toggle)+')'),'thread expansion control');
  const list=card('42')+' .word-comment-replies';
  const field=card('42')+' textarea[aria-label="回复批注"]';
  const reply=Array.from({length:16},(_,i)=>'Relay note '+(i+1)+' records the serial and matching readback.').join(' ');
  const replies=w=>w.comments.filter(c=>c.replyToCommentId==='42');
  const initialIds=replies(base).map(c=>c.id);
  assert.deepEqual(initialIds,['43','44']);
  const hasReply=w=>replies(w).some(c=>c.text===reply);
  const expectReply=async present=>until(async()=>{
    const doc=await word();
    return hasReply(doc)===present&&replies(doc).length===initialIds.length+Number(present)&&doc;
  },'reply '+present);
  const historyStep=async(label,n)=>{
    await history(label);
    await until(async()=>(await status()).cursor===baseline+n,'history '+label+' to '+n);
    await idle();
  };
  await mouseClick(field);
  await typing(reply);
  const send=card('42')+' button[aria-label="发送回复"]:enabled';
  await observe(send);
  await mouseClick(send);
  const added=await expectReply(true);
  const addedId=replies(added).find(c=>c.text===reply).id;
  assert.deepEqual(replies(added).map(c=>c.id),[...initialIds,addedId]);
  assert.equal((await status()).cursor,baseline+1);
  await historyStep('撤销',0);
  await expectReply(false);
  await historyStep('重做',1);
  await expectReply(true);
  const locate=async()=>{await mouseClick('[data-word-comment-locate="42"]');await idle()};
  await locate();
  const state=()=>evaluate(`(()=>{
    const list=document.querySelector(${JSON.stringify(list)}),toggle=document.querySelector(${JSON.stringify(toggle)});
    return {expanded:toggle.getAttribute('aria-expanded'),shown:!!list.getClientRects().length,
      actions:list.querySelectorAll('[data-word-comment-reply]').length,
      viewport:document.querySelector('.document-body').scrollTop,
      pane:document.querySelector('.word-comments').scrollTop,
      content:list.scrollTop,limit:list.scrollHeight-list.clientHeight};
  })()`);
  await mouseClick(toggle);
  data.collapsed=await state();
  assert.equal(data.collapsed.expanded,'false');
  assert.ok(!data.collapsed.shown);
  await shot('card-follow-collapsed');
  await mouseClick(toggle);
  await idle();
  data.expanded=await state();
  assert.ok(data.expanded.expanded==='true'&&data.expanded.shown&&data.expanded.limit>60&&data.expanded.actions===3);
  const point=await mousePoint(list);
  await move(point);
  const start=data.expanded;
  await call('Input.dispatchMouseEvent',{type:'mouseWheel',...point,deltaX:0,deltaY:start.content>40?-180:180});
  await until(async()=>Math.abs((await state()).content-start.content)>20,'wheel scrolls inside the expanded reply list');
  await idle();
  data.scrolled=await state();
  assert.equal(data.scrolled.viewport,start.viewport);
  assert.equal(data.scrolled.pane,start.pane);
  assert.equal((await status()).cursor,baseline+1);
  await active('42',1);
  await shot('card-follow-independent-scroll');
  log();

  // Type into the paragraph preceding the heading and anchor. Force normal
  // line wrapping, not a manual page break, to exercise incremental reflow.
  const preceding=base.blocks.find(p=>p.id==='word:para:27000103');
  const extra=Array.from({length:50},(_,i)=>' Read back relay '+(i+1)+' before signing the evening handoff and confirming the order.').join('');
  const beforePage=await active('42',1);
  await clickGlyph(target(preceding.id),preceding.text.length);
  await typing(extra);
  const relocated=async page=>until(()=>evaluate(`(()=>{
    const list=[...document.querySelectorAll('${marker('42')}')];
    if(list.length!==1)return;
    const el=list[0],p=Number(el.closest('.office-page').dataset.documentPage);
    return (p${page?'===' + page:'>1'})&&p;
  })()`),'one live marker on the expected page');
  await until(async()=>(await status()).cursor===baseline+2,'one preceding edit');
  const moved=await relocated();
  const checkContents=async changed=>{
    const doc=await word();
    assert.deepEqual(doc.blocks.map(p=>p.text),base.blocks.map(p=>changed&&p.id===preceding.id?p.text+extra:p.text));
    assert.ok(hasReply(doc));
    const identity=comments=>comments.map(c=>[c.id,c.replyToCommentId,c.startParagraphId,c.endParagraphId,c.startOffset,c.endOffset,c.text]);
    assert.deepEqual(identity(doc.comments),identity(added.comments));
  };
  await checkContents(true);
  await locate();
  data.reflow=await active('42',moved);
  data.reply={id:addedId,parent:'42',length:reply.length};
  data.typed={id:preceding.id,length:extra.length};
  await shot('card-follow-reflow');
  log();
  const stale=async()=>{
    await evaluate('document.querySelector(".document-body").scrollTop='+beforePage.scroll);
    await idle();
    const old=await evaluate(`(()=>{
      const page=document.querySelector('.document-body .office-page[data-document-page="1"]');
      const rect=page.getBoundingClientRect(), x=rect.left+${beforePage.point[0]},y=rect.top+${beforePage.point[1]};
      const hit=document.elementFromPoint(x,y);
      return {x,y,inside:page.contains(hit),marker:!!hit?.closest('[data-word-comment-marker]'),
        count:page.querySelectorAll('${marker('42')}').length,
        leaders:document.querySelectorAll('[data-word-comment-leader="42"]').length,
        ranges:[...CSS.highlights.get('word-comment-selected')??[]].filter(r=>page.contains(r.startContainer)).length};
    })()`);
    assert.ok(old.inside&&!old.marker&&old.count===0&&old.leaders===0&&old.ranges===0,JSON.stringify(old));
    // The old point can be in the page margin. Clear the choice on real text
    // first, so a no-op margin click cannot be confused with stale activation.
    await clickGlyph(target(base.blocks[0].id),2);
    await until(()=>evaluate("!document.querySelector('[data-word-comment-marker][aria-pressed=true]')"),'clear previous thread before testing old hit area');
    await evaluate('document.querySelector(".document-body").scrollTop='+beforePage.scroll);
    await idle();
    const {x,y}=old;
    await move({x,y});
    for(const type of ['mousePressed','mouseReleased']) await call('Input.dispatchMouseEvent',
      {type,x,y,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1});
    await idle();
    assert.ok(!await evaluate('document.querySelector(\'[data-word-comment-marker="42"]\').getAttribute("aria-pressed")==="true"'));
    return old;
  };
  data.oldPage=await stale();
  await shot('card-follow-old-page');
  await historyStep('撤销',1);
  await relocated(1);
  await checkContents(false);
  await locate();
  data.undo=await active('42',1);
  await historyStep('重做',2);
  await relocated(moved);
  await checkContents(true);
  await locate();
  data.redo=await active('42',moved);
  log();
  await saveDocument();
  const archive=unzipSync(readFileSync(join(project,name)));
  const xml=strFromU8(archive['word/document.xml']);
  assert.match(xml,/Read back relay 50 before signing/u);
  assert.match(strFromU8(archive['word/comments.xml']),/Relay note 16 records the serial/u);
  assert.match(strFromU8(archive['word/commentsExtended.xml']),/paraIdParent="2700B2A1"/u);
  for(const tag of ['commentRangeStart','commentRangeEnd','commentReference']){
    assert.equal(xml.split('<w:'+tag+' w:id="42"').length,2,tag);
  }
  data.saved=original.check();
  assert.notEqual(data.saved,original.hash);
  await reopenSavedOffice(name,para('42'));
  await mouseClick('.document-reading-controls button[aria-label="批注窗格"]');
  await locate();
  await checkContents(true);
  data.reopened=await active('42',moved);
  await shot('card-follow-reopened');
  record('card-follow',name,data);
  passed('UI-E078');
}

// UI-E079 keeps D038 intact up to the moment the user submits the new reply.
export async function checkCardResolve(context) {
  const {project,resize,mouseClick,mousePoint,call,shot,saveDocument,reopenSavedOffice,evaluate,until,passed}=context;
  const {scenario,word,status,observe,typing,press,history,record}=localDocxDriver(context);
  const [name]=cardFollowFixtures,source=assertTestCopy(project,name);
  const data={name,source:source.hash,states:[],files:[],build:readFileSync(join(process.env.MOKREW_DOCUMENT_TREE||'dist/tree','tree-lock.sha256'),'utf8').trim()};
  const field=card('42')+' textarea[aria-label="回复批注"]';
  const action=label=>card('42')+' button[aria-label="'+label+'"]';
  const discarded='Discard my unfinished handover draft.';
  const submitted='Verified revision C with the shift supervisor.';
  const openIds=['42','90'], allIds=['42','14','90','7'], closedIds=['14','7'];
  const idle=()=>evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
  const shown=selector=>evaluate('!!document.querySelector('+JSON.stringify(selector)+')?.getClientRects().length');
  const openPane=async editing=>{
    if(!await shown('.word-comments')){
      if(editing) await mouseClick(ribbon+'[role=tab][aria-label="审阅"]');
      await mouseClick((editing?ribbon:'.document-reading-controls ')+'button[aria-label="批注窗格"]');
    }
    await observe('.word-comments-filters');
  };
  const selectFilter=async label=>{
    const button='.word-comments-filters button[aria-label="'+label+'"]';
    await mouseClick(button);
    await observe(button+'[aria-pressed=true]');
    await idle();
  };
  const anchor=c=>[c.startParagraphId,c.startOffset,c.endParagraphId,c.endOffset];
  const info=c=>({id:c.id,parent:c.replyToCommentId,author:c.author,text:c.text,anchor:anchor(c),resolved:!!c.resolved});
  const first=doc=>doc.comments.find(c=>c.id==='42');
  await resize(1540,960);
  await scenario(name);
  const base=await word(),initial=(await status()).cursor;
  const origin=first(base),body=base.blocks.find(p=>p.id===origin.startParagraphId);
  const phrase=body.text.slice(origin.startOffset,origin.endOffset);
  const initialReplies=base.comments.filter(c=>c.replyToCommentId==='42');
  assert.deepEqual(initialReplies.map(c=>[c.id,c.author]),[['43','Miles Hart'],['44','Dara Voss']]);
  assert.equal(origin.author,'Dara Voss');
  let incoming;
  const locate=async id=>{
    const button='[data-word-comment-locate="'+id+'"]';
    await observe(button);
    await evaluate('document.querySelector('+JSON.stringify(button)+').scrollIntoView({block:"nearest"})');
    await mouseClick(button);
    await observe(card(id)+'[data-word-comment-active=true]');
    await idle();
    if (id==='42') {
      const current=await until(async()=>{const state=await evaluate('('+projection+')()');return state?.marker===id&&state},'selected thread on original paragraph');
      assert.deepEqual([current.id,current.leader,current.page,current.paragraph,current.selected],[id,id,1,body.id,phrase]);
    }
  };
  const inspect=async(step,ids,hasReply,resolved,cursor)=>{
    const state=await until(async()=>{
      const doc=await word();
      if((await status()).cursor!==cursor||!!first(doc).resolved!==resolved||doc.comments.some(c=>c.text===submitted)!==hasReply)return;
      const cards=await evaluate(`Array.from(document.querySelectorAll('[data-word-comment-thread]'),card=>({
        id:card.dataset.wordCommentThread,author:card.querySelector('[data-word-comment-locate]').textContent,
        resolved:!!card.querySelector('.word-comment-resolved'),replies:Array.from(card.querySelectorAll('[data-word-comment-reply]'),row=>({
          id:row.dataset.wordCommentReply,author:row.querySelector('.word-comment-author > span').textContent,
          text:row.querySelector('.word-comment-text').textContent}))}))`);
      const visibleTarget=cards.find(c=>c.id==='42');
      if(visibleTarget && (visibleTarget.resolved!==resolved || visibleTarget.replies.length!==initialReplies.length+Number(hasReply))) return;
      return cards.map(c=>c.id).join()===ids.join()&&{doc,cards};
    },'thread state '+step);
    const {doc,cards}=state;
    const expected=base.comments.map(c=>c.id==='42'?{...info(c),resolved}:info(c));
    if(hasReply)expected.push(info(incoming));
    assert.deepEqual(doc.comments.map(info),expected);
    assert.deepEqual(doc.blocks.map(p=>p.text),base.blocks.map(p=>p.text));
    for (const row of cards) {
      const comment=doc.comments.find(c=>c.id===row.id);
      assert.deepEqual([row.author,row.resolved],[comment.author,!!comment.resolved]);
      assert.deepEqual(row.replies,doc.comments.filter(c=>c.replyToCommentId===row.id).map(({id,author,text})=>({id,author,text})));
    }
    const pressed=await evaluate("Array.from(document.querySelectorAll('.word-comments-filters [aria-pressed=true]'),b=>b.ariaLabel)");
    assert.deepEqual(pressed,[ids.length===allIds.length?'全部':ids.includes('14')?'已解决':'未解决']);
    const markers=await evaluate("Array.from(document.querySelectorAll('[data-word-comment-marker]:not([hidden])'),m=>m.dataset.wordCommentMarker)");
    assert.deepEqual(markers,ids);
    data.states.push({step,cursor,filter:pressed[0],ids,resolved,replies:doc.comments.filter(c=>c.replyToCommentId==='42').map(c=>c.id)});
    record('card-resolve',null,data);
  };
  const toggle=async resolved=>{
    await locate('42');
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...await mousePoint(card('42')+' .word-comment-card-heading')});
    const button=action(resolved?'解决批注':'重新打开批注');
    await observe(button);
    await mouseClick(button);
  };
  const save=async resolved=>{
    await saveDocument();
    const archive=unzipSync(readFileSync(join(project,name)));
    const comments=strFromU8(archive['word/comments.xml']);
    const ext=strFromU8(archive['word/commentsExtended.xml']);
    const xml=strFromU8(archive['word/document.xml']);
    assert.ok(!comments.includes(discarded));
    assert.equal(comments.split(submitted).length,2);
    const entry=comments.match(/<w:comment\s[^>]*>[\s\S]*?<\/w:comment>/gu).find(c=>c.includes(submitted));
    assert.ok(entry.includes('w:id="'+incoming.id+'"')&&entry.includes('w:author="mokrew"'));
    const para=entry.match(/w14:paraId="([^"]+)"/u)[1];
    const attrs=id=>ext.match(/<w15:commentEx\s[^>]*>/gu).find(tag=>tag.includes('w15:paraId="'+id+'"'));
    assert.ok(attrs(para).includes('w15:paraIdParent="2700B2A1"'));
    assert.ok(attrs('2700B2A1').includes('w15:done="'+Number(resolved)+'"'));
    for(const id of ['42',incoming.id])for(const mark of ['commentRangeStart','commentRangeEnd','commentReference']){
      assert.equal(xml.split('<w:'+mark+' w:id="'+id+'"').length,2);
    }
    const hash=source.check();
    assert.notEqual(hash,source.hash);
    data.files.push({hash,resolved,parent:attrs('2700B2A1'),reply:attrs(para)});
    if(resolved&&context.savedChecklistSamples) copyFileSync(join(project,name),join(context.savedChecklistSamples,'resolved-'+name));
    record('card-resolve',resolved?null:name,data);
    await reopenSavedOffice(name,target(body.id));
    if(resolved){
      await mouseClick('button.document-mode[aria-label="编辑"]');
      await observe(ribbon+'[role=tab][aria-label="审阅"]');
    }
    await openPane(resolved);
    return (await status()).cursor;
  };
  await openPane(true);
  await inspect('opened',openIds,false,false,initial);
  await locate('42');
  await mouseClick(field);
  await typing(discarded);
  const cancel=action('取消回复');
  await observe(cancel+':enabled');
  await mouseClick(cancel);
  await observe(cancel+':disabled');
  await observe(action('发送回复')+':disabled');
  await locate('90');
  await locate('42');
  assert.equal(await evaluate('document.querySelector('+JSON.stringify(field)+').value'),'');
  await mouseClick(field);
  await typing(discarded);
  await observe(cancel+':enabled');
  await press('Escape','Escape',27);
  await observe(cancel+':disabled');
  assert.equal(await evaluate('document.querySelector('+JSON.stringify(field)+').value'),'');
  await inspect('cancelled',openIds,false,false,initial);
  assert.equal(source.check(),source.hash);
  await shot('card-resolve-cancelled');
  await mouseClick(field);
  await typing(submitted);
  await mouseClick(action('发送回复')+':enabled');
  incoming=await until(async()=>(await word()).comments.find(c=>c.text===submitted),'one submitted reply');
  assert.deepEqual([incoming.replyToCommentId,incoming.author,anchor(incoming)],['42','mokrew',anchor(origin)]);
  data.thread=[origin,...initialReplies,incoming].map(info);
  await inspect('sent',openIds,true,false,initial+1);
  await history('撤销');
  await inspect('undo-send',openIds,false,false,initial);
  await history('重做');
  await inspect('redo-send',openIds,true,false,initial+1);
  await toggle(true);
  await inspect('resolved',['90'],true,true,initial+2);
  await history('撤销');
  await inspect('undo-resolve',openIds,true,false,initial+1);
  await history('重做');
  await inspect('redo-resolve',['90'],true,true,initial+2);
  const with42=['42',...closedIds];
  await selectFilter('已解决');
  await inspect('closed-only',with42,true,true,initial+2);
  await locate('42');
  assert.ok(!await shown(field));
  await shot('card-resolve-closed');
  const afterSave=await save(true);
  await selectFilter('已解决');
  await inspect('saved-resolved',with42,true,true,afterSave);
  await toggle(false);
  await inspect('reopened',closedIds,true,false,afterSave+1);
  await history('撤销');
  await inspect('undo-reopen',with42,true,true,afterSave);
  await history('重做');
  await inspect('redo-reopen',closedIds,true,false,afterSave+1);
  await selectFilter('全部');
  await inspect('all',allIds,true,false,afterSave+1);
  await locate('42');
  await observe(field);
  await shot('card-resolve-all');
  const final=await save(false);
  await selectFilter('未解决');
  await inspect('saved-reopened',openIds,true,false,final);
  await locate('42');
  await shot('card-resolve-reopened');
  assert.notEqual(data.files[0].hash,data.files[1].hash);
  record('card-resolve',null,data);
  passed('UI-E079');
}
