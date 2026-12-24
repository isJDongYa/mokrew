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
import {strFromU8} from 'fflate';
import {setup} from './check-docx-region-transfer-desktop.mjs';

export const trackViewFixtures=['docx-05-tracked-changes-comments.docx'];
export const trackStepFixtures=['docx-25-relief-valve-review.docx'];
const ribbon='.document-ribbon:not([hidden])';
const action=label=>ribbon+' button[aria-label="'+label+'"]';
const review=ribbon+' [role=tab][aria-label="审阅"]';
const paper='.document-body .office-page';
const element=id=>paper+' [data-word-revision="'+id+'"]';
const pause='new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))';
const ids=w=>w.revisions.map(r=>r.id);
const revisions=w=>w.revisions.map(({id,type,paragraphId,text,author})=>({id,type,paragraphId,text,author}));
const comments=w=>w.comments.map(({id,text,author})=>({id,text,author}));
async function start(context,name,tag){
  const d=await setup(context,name,tag);
  const {evaluate,mouseClick,until}=context;
  const paint=()=>evaluate(pause);
  const click=async selector=>{
    await d.observe(selector);
    await until(()=>evaluate('('+function(selector){
      const el=document.querySelector(selector);
      if(!el||el.disabled||!el.getClientRects().length)return false;
      const r=el.getBoundingClientRect();
      return el.contains(document.elementFromPoint(r.x+r.width/2,r.y+r.height/2));
    }+')('+JSON.stringify(selector)+')'),'reachable '+selector);
    await mouseClick(selector);
    await paint();
  };
  const selection=()=>evaluate('('+function(){
    const s=getSelection();
    const at=(node,offset)=>{
      const p=(node instanceof Element?node:node?.parentElement)?.closest('[data-paragraph]');
      if(!p)return null;
      const prefix=new Range();
      prefix.selectNodeContents(p);prefix.setEnd(node,offset);
      return {id:p.dataset.paragraph,offset:Number(p.dataset.wordFragmentStart??0)+prefix.toString().length};
    };
    return {anchor:at(s.anchorNode,s.anchorOffset),focus:at(s.focusNode,s.focusOffset),text:s.toString()};
  }+')()');
  await click(review);
  return {...d,click,selection,paint};
}

export async function checkTrackViews(context){
  const {evaluate,mouseClick,until,shot,passed}=context;
  const d=await start(context,trackViewFixtures[0],'track-views');
  const {word,original,status,click,count,back,step,selection,paint}=d;
  const p=original.blocks[3],old='运维组',replacement='维护团队',startAt=p.text.indexOf(old);
  assert.ok(startAt>0);
  assert.equal(original.trackChanges,false);
  assert.deepEqual(ids(original),['10','11']);
  assert.ok(!original.revisions.some(r=>r.paragraphId===p.id));
  const paragraph=paper+' p[data-paragraph="'+p.id+'"]';
  const range=(a,b,text)=>({anchor:{id:p.id,offset:a},focus:{id:p.id,offset:b},text});
  const read=async label=>{
    await paint();
    const w=await word(),current=await status();
    const dom=await evaluate('('+function(selector){
      const line=document.querySelector(selector);
      const marks=[...line.querySelectorAll('[data-word-revision]')].map(el=>({
        id:el.dataset.wordRevision,text:el.textContent,title:el.title,
        shown:el.dataset.wordRevisionVisible,decoration:getComputedStyle(el).textDecorationLine
      }));
      return {text:line.textContent,marks,mode:line.closest('.document-body').dataset.wordReviewMode};
    }+')('+JSON.stringify(paragraph)+')');
    const state={...dom,selection:await selection(),track:w.trackChanges,revision:current.revision,
      revisions:revisions(w),model:w.blocks[3].text};
    await step(label,state);
    assert.deepEqual(comments(w),comments(original));
    assert.deepEqual(state.revisions.filter(r=>ids(original).includes(r.id)),revisions(original));
    return state;
  };
  await click(action('修订')+'[aria-pressed=false]');
  await count(1);
  await d.observe(action('修订')+'[aria-pressed=true]');
  assert.equal((await read('tracking enabled')).track,true);
  await d.clickGlyph(paragraph,startAt);
  for(let i=0;i<old.length;i++)await d.press('ArrowRight','ArrowRight',39,8);
  const chosen=await read('unmarked selection');
  assert.deepEqual(chosen.selection,range(startAt,startAt+old.length,old));
  // Only the differing middle gets a deletion mark. The shared suffix must
  // still precede the post-edit caret when the whole word was selected.
  await d.typing('运检组');
  await count(2);
  const minimal=await read('replacement with matching prefix and suffix');
  assert.equal(minimal.text,p.text.replace(old,'运维检组'));
  assert.deepEqual(minimal.marks.map(m=>m.text),['维','检']);
  const partialEnd=startAt+'运维检组'.length;
  assert.deepEqual(minimal.selection,range(partialEnd,partialEnd,''));
  await back('撤销',1);
  assert.deepEqual((await read('restore initial range')).selection,chosen.selection);
  await d.typing(replacement);
  await count(2);
  const edit=await read('tracked replacement');
  assert.equal(edit.revisions.length,4);
  const byType=type=>edit.revisions.find(r=>r.type===type&&r.paragraphId===p.id);
  const insert=byType('insert'),del=byType('delete');
  assert.equal(insert.text,replacement);
  assert.equal(del.text,old);
  assert.ok(del.author&&del.author===insert.author);
  const combined=p.text.replace(old,old+replacement);
  const checkMarkup=result=>{
    assert.equal(result.mode,'markup');
    assert.equal(result.text,combined);
    assert.equal(result.model,combined);
    assert.equal(result.marks.length,2);
    for(const [rev,style] of [[del,/line-through/u],[insert,/underline/u]]){
      const mark=result.marks.find(m=>m.id===rev.id);
      assert.equal(mark.text,rev.text);
      assert.equal(mark.shown,'true');
      assert.match(mark.decoration,style);
      assert.ok(mark.title.includes(rev.author));
    }
  };
  checkMarkup(edit);
  const newEnd=startAt+old.length+replacement.length;
  assert.deepEqual(edit.selection,range(newEnd,newEnd,''));
  await back('撤销',1);
  const undone=await read('replacement undone');
  assert.equal(undone.text,p.text);
  assert.deepEqual(undone.revisions,revisions(original));
  assert.deepEqual(undone.selection,chosen.selection);
  await back('重做',2);
  const redone=await read('replacement redone');
  checkMarkup(redone);
  assert.deepEqual(redone.revisions,edit.revisions);
  assert.deepEqual(redone.selection,edit.selection);
  const markedStart=startAt+old.length;
  await d.clickGlyph(paragraph,markedStart);
  for(let i=0;i<replacement.length;i++)await d.press('ArrowRight','ArrowRight',39,8);
  const expectedRange=range(markedStart,markedStart+replacement.length,replacement);
  assert.deepEqual((await read('select inserted range')).selection,expectedRange);
  const choose=async(label,mode)=>{
    const control=await evaluate('[...document.querySelectorAll(\'button[aria-label="修订显示"]\')].find(b=>!b.disabled&&b.getClientRects().length)?.closest(".document-reading-controls")?".document-reading-controls":".document-ribbon"');
    await mouseClick(control+' button[aria-label="修订显示"]');
    await click('[role=menuitem][aria-label="'+label+'"]');
    await d.observe('.document-body[data-word-review-mode="'+mode+'"]');
    const view=await read(label);
    assert.equal(view.mode,mode);
    assert.equal(view.track,true);
    assert.equal(view.revision,redone.revision);
    assert.equal((await status()).cursor,d.baseline+2);
    assert.deepEqual(view.revisions,edit.revisions);
    assert.equal(view.model,combined);
    if(mode==='markup'){
      checkMarkup(view);
      assert.deepEqual(view.selection,expectedRange);
    }else{
      assert.equal(view.text,mode==='original'?p.text:p.text.replace(old,replacement));
      assert.deepEqual(view.marks,[]);
    }
    await shot('track-view-'+mode);
  };
  await choose('原稿','original');
  await choose('标记视图','markup');
  await choose('最终稿','final');
  await choose('标记视图','markup');
  const saved=await d.save(/^word\/(?:settings|document)\.xml$/u);
  const xml=strFromU8(saved['word/document.xml']);
  for(const [rev,tag] of [[del,'del'],[insert,'ins']]){
    const match=xml.match(new RegExp('<w:'+tag+'\\b[^>]*w:id="'+rev.id+'"[^>]*>([\\s\\S]*?)</w:'+tag+'>','u'));
    assert.ok(match?.[1].includes(rev.text));
  }
  assert.match(strFromU8(saved['word/settings.xml']),/<w:trackRevisions\b/u);
  const final=await read('reopened with changes');
  checkMarkup(final);
  assert.equal(final.track,true);
  assert.deepEqual(final.revisions,edit.revisions);
  passed('UI-E081');
}

export async function checkTrackSteps(context){
  const {evaluate,until,shot,passed}=context;
  const d=await start(context,trackStepFixtures[0],'track-steps');
  const {word,original,status,click,count,back,step,selection,paint}=d;
  const next=action('下一条修订'),previous=action('上一条修订');
  const location='[data-word-revision-located]';
  const order=['410','411','412','416','413','414','415','417'];
  assert.deepEqual(ids(original),order);
  const old='Dawn window 06:10',replacement='Midday window 11:45',line=original.blocks[4];
  assert.ok(line.text.includes(old+replacement));
  const expected=n=>n===0?line.text:n===1?line.text.replace(old,''):line.text.replace(old+replacement,'');
  const observe=async(label,id,n)=>{
    await count(n);
    await d.observe(element(id)+location);
    await paint();
    const data=await evaluate('('+function(location,previous,next){
      const marks=[...document.querySelectorAll(location)];
      const el=marks[0],r=el?.getBoundingClientRect();
      const viewport=document.querySelector('.document-body').getBoundingClientRect();
      return {located:marks.map(m=>m.dataset.wordRevision),visible:r.bottom>viewport.top&&r.top<viewport.bottom,
        previousDisabled:document.querySelector(previous).disabled,nextDisabled:document.querySelector(next).disabled,
        markers:[...new Set([...document.querySelectorAll('.document-body [data-word-revision]')].map(m=>m.dataset.wordRevision))],
        page:el.closest('[data-document-page]')?.dataset.documentPage};
    }+')('+[location,previous,next].map(x=>JSON.stringify(x)).join(',')+')');
    const w=await word(),st=await status();
    const view={...data,selection:await selection(),ids:ids(w),text:w.blocks[4].text,revision:st.revision};
    await step(label,view);
    const remain=order.slice(n);
    assert.deepEqual(view.ids,remain);
    assert.deepEqual(view.located,[id]);
    assert.equal(view.visible,true);
    assert.equal(view.previousDisabled,id===remain[0]);
    assert.equal(view.nextDisabled,id===remain.at(-1));
    assert.equal(view.text,expected(n));
    assert.deepEqual(revisions(w),revisions(original).slice(n));
    assert.deepEqual(comments(w),comments(original));
    assert.deepEqual([...view.markers].sort(),[...remain].sort());
    if(['410','411'].includes(id)){
      const text=id==='410'?old:replacement;
      const offset=view.text.indexOf(text);
      assert.equal(view.selection.text,text);
      assert.deepEqual(view.selection.anchor,{id:line.id,offset});
      assert.deepEqual(view.selection.focus,{id:line.id,offset:offset+text.length});
    }
    return view;
  };
  const nav=async(direction,id,n)=>{
    await click(direction);
    return observe(direction===next?'next':'previous',id,n);
  };
  const initial=(await status()).revision;
  const first=await nav(next,'410',0);
  await shot('track-steps-first');
  for(const id of order.slice(1))await nav(next,id,0);
  await shot('track-steps-last');
  for(const id of order.slice(0,-1).reverse())await nav(previous,id,0);
  assert.equal((await status()).revision,initial);
  // The chooser resolves the current change and jumps automatically.
  // The main button is separately covered by the in-place top-review test.
  const resolve=async(caption,id,n)=>{
    await click(action(caption+'修订'));
    const form='.form-popover form';
    await d.observe(form);
    const chosen=await evaluate('('+function(form){
      const el=document.querySelector(form);
      const [scope,revision]=el.querySelectorAll('select');
      return {scope:scope.value,id:revision.value,total:[...scope.options].find(o=>o.value==='all').textContent,
        caption:el.querySelector('button[type=submit]').textContent};
    }+')('+JSON.stringify(form)+')');
    await step('confirm '+caption,chosen);
    assert.equal(chosen.scope,'current');
    assert.equal(chosen.id,id);
    assert.ok(chosen.caption.endsWith('· 1'));
    assert.ok(chosen.total.endsWith('· '+(order.length-n)));
    await click(form+' button[type=submit]');
    await until(()=>evaluate('!document.querySelector(".form-popover form")'),'resolve dialog closes');
    const view=await observe(caption+' advances automatically',order[n+1],n+1);
    await shot('track-steps-'+(n?'reject':'accept'));
    return view;
  };
  const second=await resolve('接受','410',0);
  const third=await resolve('拒绝','411',1);
  for(const [direction,n,reference] of [['撤销',1,second],['撤销',0,first],['重做',1,second],['重做',2,third]]){
    await back(direction,n);
    const view=await observe(direction+' '+n,order[n],n);
    assert.deepEqual(view.selection,reference.selection);
    assert.deepEqual(view.markers,reference.markers);
  }
  await shot('track-steps-redone');
  const bytes=await d.save(/^word\/document\.xml$/u);
  const xml=strFromU8(bytes['word/document.xml']);
  for(const id of order.slice(0,2))assert.ok(!xml.includes('w:id="'+id+'"'));
  for(const id of order.slice(2))assert.ok(xml.includes('w:id="'+id+'"'));
  assert.ok(!xml.includes(old)&&!xml.includes(replacement));
  const reopened=await word();
  assert.deepEqual(revisions(reopened),revisions(original).slice(2));
  assert.deepEqual(comments(reopened),comments(original));
  assert.equal(reopened.blocks[4].text,expected(2));
  await step('reopened changes',{ids:ids(reopened),text:reopened.blocks[4].text});
  passed('UI-E082');
}

// D037 has two case-distinct Marta authors, an inline move and a
// multi-paragraph move. A visible/selected count is a logical change count.
export const trackFilterFixtures=['docx-26-tide-gate-revision-batches.docx'];
export async function checkTrackFilter(context){
  const {evaluate,until,shot,valueOf,passed}=context;
  const d=await start(context,trackFilterFixtures[0],'track-filter');
  const {word,original,click,count,back,step,status,selection,paint,press,select}=d;
  const authorPanel='.office-word-review-authors';
  const all=original.revisions;
  const item=id=>all.find(r=>r.id===id);
  const target=item('612').author;
  const authors=[...new Set(all.map(r=>r.author))].sort();
  const affected=new Set(['612','621','623']);
  const logical=rows=>rows.filter(r=>!(r.type==='move-to'&&r.pairedRevisionId)).map(r=>r.id);
  const sorted=values=>[...values].sort();
  const move=rows=>rows.filter(r=>r.pairedRevisionId).map(r=>({
    id:r.id,to:r.pairedRevisionId,type:r.type,author:r.author,text:r.text,
    members:(r.moveMembers??[]).map(m=>[m.id,m.author,m.paragraphId])
  }));
  const originalIds=['610','611','612','613','614','621','623','632','637'];
  assert.deepEqual(sorted(ids(original)),originalIds);
  assert.equal(target,'Marta Chen');
  assert.deepEqual(authors,['Luis Reed','Marta Chen','Sam Iqbal','marta chen']);
  assert.deepEqual(sorted(logical(all)),['610','611','612','613','614','621','632']);
  assert.equal(item('621').pairedRevisionId,'623');
  assert.equal(item('623').pairedRevisionId,'621');
  assert.equal(item('632').pairedRevisionId,'637');
  assert.equal(item('637').pairedRevisionId,'632');
  const markers=()=>evaluate('('+function(){
    const marks=[...document.querySelectorAll('.document-body .office-page [data-word-revision]')];
    const visible=marks.filter(m=>m.dataset.wordRevisionVisible==='true');
    const ids=arr=>[...new Set(arr.map(m=>m.dataset.wordRevision))].sort();
    return {visible:ids(visible),all:ids(marks),authors:[...new Set(visible.map(m=>m.dataset.wordRevisionAuthor))].sort()};
  }+')()');
  const expectedText=original.blocks.map(b=>b.text);
  const refusedText=original.blocks.map(b=>{
    const r=[item('612'),item('623')].find(r=>r.paragraphId===b.id);
    return r?b.text.replace(r.text,''):b.text;
  });
  const has=async(label,changed,filtered)=>{
    await paint();
    const current=await word(),doc=current.revisions;
    const remaining=all.filter(r=>!changed||!affected.has(r.id));
    const visible=remaining.filter(r=>!filtered||r.author===target);
    const state={ids:ids(current),logical:logical(doc),pairs:move(doc),marks:await markers(),
      revision:(await status()).revision};
    await step(label,state);
    assert.deepEqual(state.ids,remaining.map(r=>r.id));
    assert.deepEqual(state.pairs,move(remaining));
    assert.deepEqual(revisions(current),revisions(original).filter(r=>!changed||!affected.has(r.id)));
    assert.deepEqual(comments(current),comments(original));
    assert.deepEqual(current.blocks.map(b=>b.text),changed?refusedText:expectedText);
    assert.equal(state.logical.length,changed?5:7);
    assert.deepEqual(state.marks.authors,filtered?[target]:authors);
    assert.deepEqual(state.marks.all,sorted(remaining.flatMap(r=>(r.moveMembers??[r]).map(m=>m.id))));
    assert.deepEqual(state.marks.visible,sorted(visible.flatMap(r=>(r.moveMembers??[r]).map(m=>m.id))));
    return state;
  };
  const close=async selector=>{
    await press('Escape','Escape',27);
    await until(()=>evaluate('!document.querySelector('+JSON.stringify(selector)+')'),'close '+selector);
    await paint();
  };
  const checkAuthors=async expected=>{
    const checked=await evaluate('[...document.querySelectorAll(".office-word-review-authors input[type=checkbox]:checked")].map(i=>i.ariaLabel).sort()');
    assert.deepEqual(checked,expected);
  };
  const initial=await has('all authors',false,false);
  await click(action('修订作者'));
  await checkAuthors(authors);
  for(const author of authors.filter(a=>a!==target)){
    await click(authorPanel+' input[type=checkbox][aria-label="'+author+'"]');
  }
  await checkAuthors([target]);
  await shot('track-filter-exact-author');
  await close(authorPanel);
  const narrowed=await has('Marta Chen only',false,true);
  assert.equal(narrowed.revision,initial.revision);
  assert.deepEqual(narrowed.marks.visible,['610','612','621','623']);

  const chooseRange=async()=>{
    const from=element('612')+':not([data-word-revision-badge])';
    const to=element('621')+':not([data-word-revision-badge])';
    const chosen=await select(from,to,1,8,true);
    assert.ok(chosen.includes(item('612').text.trim().slice(1)));
    assert.ok(chosen.includes(item('613').text)&&chosen.includes(item('614').text));
    assert.ok(!chosen.includes(item('610').text));
    const endpoints=await selection();
    assert.equal(endpoints.anchor.id,item('621').paragraphId);
    assert.equal(endpoints.focus.id,item('612').paragraphId);
    await step('reversed range from move source through two hidden authors',endpoints);
  };
  const form='.form-popover form',scope=form+' select[aria-label="处理范围"]';
  const plan=async()=>{
    await chooseRange();
    await click(action('拒绝修订'));
    await d.observe(scope);
    await valueOf(scope,'selection');
    const info=await evaluate('('+function(selector){
      const form=document.querySelector(selector);
      const [scope,list]=form.querySelectorAll('select');
      return {value:scope.value,disabled:list.disabled,options:[...list.options].map(o=>o.value),
        totals:Object.fromEntries([...scope.options].map(o=>[o.value,o.textContent])),
        submit:form.querySelector('button[type=submit]').textContent};
    }+')('+JSON.stringify(form)+')');
    await step('confirm two selected, three visible, seven total',info);
    assert.equal(info.value,'selection');
    assert.equal(info.disabled,true);
    assert.deepEqual(sorted(info.options),['610','612','621']);
    assert.equal(info.totals.selection,'选区内可见的修订 · 2');
    assert.equal(info.totals.visible,'所有可见修订 · 3');
    assert.equal(info.totals.all,'文档全部修订（含隐藏） · 7');
    assert.equal(info.submit,'确认拒绝 · 2');
  };
  await plan();
  await close(form);
  assert.equal((await has('cancel batch',false,true)).revision,initial.revision);
  await count(0);
  await plan();
  await shot('track-filter-selection-scope');
  await click(form+' button[type=submit]:enabled');
  await count(1);
  await until(()=>evaluate('!document.querySelector(\'[data-word-revision="621"],[data-word-revision="623"]\')'),'both sides of move dismissed');
  const done=await has('reject selection only',true,true);
  assert.deepEqual(done.marks.visible,['610']);
  assert.equal(done.revision,initial.revision+1);
  await shot('track-filter-rejected');
  await click(action('修订作者'));
  await checkAuthors([target]);
  await click(authorPanel+' button[aria-label="显示所有作者"]');
  await checkAuthors(authors);
  await close(authorPanel);
  const restored=await has('restore all authors',true,false);
  assert.equal(restored.revision,done.revision);
  await shot('track-filter-all');
  await back('撤销',0);
  const undone=await has('single undo restores both logical revisions',false,false);
  assert.deepEqual(undone.marks,initial.marks);
  await shot('track-filter-undo');
  await back('重做',1);
  const redone=await has('single redo preserves unselected changes',true,false);
  assert.deepEqual(redone.marks,restored.marks);
  const bytes=await d.save(/^word\/document\.xml$/u);
  const xml=strFromU8(bytes['word/document.xml']);
  for(const id of ['612','620','621','622','623'])assert.ok(!xml.includes('w:id="'+id+'"'),id);
  for(const id of ['610','611','613','614','631','632','633','634','636','637','638','639']){
    assert.ok(xml.includes('w:id="'+id+'"'),id);
  }
  const reopened=await has('reopened all unselected marks and move pairs',true,false);
  assert.deepEqual(reopened.marks,restored.marks);
  passed('UI-E083');
}
