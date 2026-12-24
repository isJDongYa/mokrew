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
// DOCX UI-T241..255, T263. Interactions go through the visible ribbon in an
// isolated Electron renderer. The host API is used for read-only assertions.
import assert from 'node:assert/strict';
import {strFromU8} from 'fflate';
import {setup} from './check-docx-region-transfer-desktop.mjs';
const D008='docx-01-operations-handbook.docx',D012='docx-05-tracked-changes-comments.docx';
const D036='docx-25-relief-valve-review.docx',D037='docx-26-tide-gate-revision-batches.docx',D038='docx-27-spillway-relay-comment-threads.docx';
export const commentFixtures=[D008,D038,D012],resolveFixtures=[D012,D036],batchFixtures=[D037];
export const trackingFixtures=[D012],displayFixtures=[D036,D037,D038];
const ribbon='.document-ribbon:not([hidden])',tab=name=>ribbon+' [data-office-tab="'+name+'"]';
const action=name=>ribbon+' button[aria-label="'+name+'"]';
const paper='.document-body .office-page',pane='.word-local-review',form='.form-popover form';
const rev=id=>'[data-word-revision="'+id+'"]';
const locate='[data-word-revision-located]';
const ids=w=>w.revisions.map(r=>r.id);
const notes=w=>w.comments.map(({id,author,replyToCommentId,text,startOffset,endOffset,startParagraphId,endParagraphId})=>
  ({id,author,replyToCommentId,text,startOffset,endOffset,startParagraphId,endParagraphId}));
const revisions=w=>w.revisions.map(({id,author,text,type,pairedRevisionId,paragraphId})=>({id,author,text,type,pairedRevisionId,paragraphId}));
const line=id=>paper+' p[data-paragraph="'+id+'"]';
const main='word/document.xml';
async function start(context,name,tag,initialTab='review'){
  const d=await setup(context,name,tag);
  const {evaluate,until,mouseClick}=context;
  const paint=()=>evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
  const click=async selector=>{
    await d.observe(selector);
    await until(()=>evaluate('('+function(selector){
      const el=document.querySelector(selector);
      if(!el||el.disabled||!el.getClientRects().length)return false;
      const r=el.getBoundingClientRect();
      return el.contains(document.elementFromPoint(r.x+r.width/2,r.y+r.height/2));
    }+')('+JSON.stringify(selector)+')'),'reachable '+selector);
    await mouseClick(selector);await paint();
  };
  const close=async selector=>{
    await d.press('Escape','Escape',27);
    await until(()=>evaluate('!document.querySelector('+JSON.stringify(selector)+')'),'closed '+selector);
    await paint();
  };
  const marks=()=>evaluate('('+function(){
    const elements=[...document.querySelectorAll('.document-body [data-word-revision]')];
    const byId=nodes=>[...new Set(nodes.map(e=>e.dataset.wordRevision))];
    const selected=document.getSelection();
    return {all:byId(elements),visible:byId(elements.filter(e=>e.dataset.wordRevisionVisible!=='false')),
      badges:byId(elements.filter(e=>e.hasAttribute('data-word-revision-badge'))),
      located:byId(elements.filter(e=>e.hasAttribute('data-word-revision-located'))),
      selected:selected.toString(),collapsed:selected.isCollapsed,
      pages:document.querySelectorAll('.document-body .office-page').length};
  }+')()');
  await click(tab(initialTab));
  await d.step('file tree, edit, '+initialTab,{name,view:await evaluate(`({width:innerWidth,height:innerHeight,pixelRatio:devicePixelRatio,
    dark:matchMedia('(prefers-color-scheme: dark)').matches,zoom:document.querySelector('.document-zoom')?.textContent})`),
    marks:await marks(),revisions:revisions(d.original),comments:notes(d.original)});
  return {...d,click,close,paint,marks};
}
async function resolve(context,accept){
  const {evaluate,until,shot,passed,toggleMax}=context;
  const code=accept?'252':'254',caption=accept?'接受':'拒绝';
  for(const [index,name] of resolveFixtures.entries()){
    if(index)await toggleMax(false);
    const tag='t'+code+'-'+(index?'format':'text');
    const d=await start(context,name,tag);
    const original=d.original,first=original.blocks[4],format=w=>w.blocks.find(b=>b.id==='word:para:E000001A');
    const verify=async(label,n)=>{
      await d.paint();
      const current=await d.word(),view=await d.marks();
      const remaining=index?(n?ids(original).filter(id=>id!=='417'):ids(original)):ids(original).slice(n);
      assert.deepEqual(ids(current),remaining);
      assert.deepEqual(revisions(current),revisions(original).filter(r=>remaining.includes(r.id)));
      assert.deepEqual(notes(current),notes(original));
      assert.deepEqual([...view.all].sort(),[...remaining].sort());
      const b=index?format(current):current.blocks[4];
      const expected=index?format(original).text:first.text.replace('未复核',accept&&n>=1?'':'未复核').replace('复核通过',!accept&&n===2?'':'复核通过');
      const bold=index?Boolean(b.runs.find(r=>r.text.includes('signal plate'))?.bold):undefined;
      await d.step(label,{remaining,text:b.text,bold,view});
      assert.equal(b.text,expected);
      if(index)assert.equal(bold,!n||accept);
      return view;
    };
    await verify('before',0);
    await d.click(action('审阅窗格'));
    const targets=index?['417']:['10','11'];
    for(const [pos,id] of targets.entries()){
      if(pos)await d.click(action('下一条修订'));
      else await d.click(pane+' [data-change="'+id+'"]');
      await d.observe(rev(id)+locate);
      const text=index?'signal plate':original.revisions[pos].text;
      const selection=await d.marks();
      assert.equal(selection.selected,text);
      await d.step('locate '+id,selection);
      await shot(tag+'-before-'+id);
      await d.click(action(caption));await d.count(pos+1);
      const kept=index||(id==='11')===accept?text:'';
      await until(()=>evaluate('!document.querySelector("[data-word-revision-located]") && getSelection().toString()==='+JSON.stringify(kept)),'retained text '+kept);
      const resolved=await verify('main '+caption+' '+id,pos+1);
      assert.deepEqual(resolved.located,[]);assert.equal(resolved.selected,kept);
      assert.equal(resolved.collapsed,!kept);
      await shot(tag+'-after-'+id);
      await d.back('撤销',pos);await verify('undo '+id,pos);
      await d.back('重做',pos+1);await verify('redo '+id,pos+1);
    }
    const bytes=await d.save(/^word\/document\.xml$/u);
    const xml=strFromU8(bytes[main]);
    for(const id of targets)assert.ok(!new RegExp('<w:(?:ins|del|rPrChange)\\b[^>]*w:id="'+id+'"','u').test(xml));
    await verify('closed, reopened from saved file',targets.length);
  }
  passed('UI-T'+code);
}
export const checkRibbonResolve=context=>resolve(context,true);
export const checkRibbonReject=context=>resolve(context,false);

const commentsPane='.word-comments',card=id=>'[data-word-comment-thread="'+id+'"]';
const current=id=>'[data-word-comment-locate="'+id+'"]';
const commentFiles=/^(?:word\/(?:document|comments\w*|people)\.xml|word\/_rels\/document\.xml\.rels|\[Content_Types\]\.xml)$/u;
export async function checkRibbonComments(context){
  const {evaluate,until,shot,passed,toggleMax}=context;
  const empty=await start(context,D008,'t242-empty');
  assert.equal(empty.original.comments.length,0);
  const del=action('删除当前批注');
  await empty.observe(del+':disabled');await empty.observe(action('删除批注')+':disabled');
  await empty.step('main and arrow disabled',{comments:0});
  const clean=await empty.status();assert.equal(clean.dirty,false);
  await shot('t242-empty');await toggleMax(false);
  const d=await start(context,D038,'t242-thread');
  await d.click(action('批注窗格'));await d.click(commentsPane+' button[aria-label=全部]');
  const baseline=notes(d.original);
  const verify=async(label,missing=[])=>{
    const w=await d.word();
    const entries=notes(w);
    await d.step(label,{entries});
    assert.deepEqual(entries,baseline.filter(c=>!missing.includes(c.id)));
    assert.deepEqual(w.blocks.map(b=>b.text),d.original.blocks.map(b=>b.text));
    assert.deepEqual(revisions(w),revisions(d.original));
  };
  await d.click(current('42'));
  await d.click('[data-word-comment-reply="43"] .word-comment-text');
  await d.observe('[data-word-comment-reply="43"] [aria-pressed=true]');
  await shot('t242-reply');
  await d.click(del);await d.count(1);
  const removed=['43'],thread=['42','43','44'];
  await verify('immediate reply deletion',removed);
  await d.back('撤销',0);await verify('reply undo');
  await d.back('重做',1);await verify('reply redo',removed);
  await d.click(current('42'));
  const confirm='[role=menuitem][aria-label^="确认删除线程"]';
  await d.click(del);await d.observe(confirm);
  const caption=await evaluate('document.querySelector('+JSON.stringify(confirm)+').ariaLabel');
  assert.equal(caption,'确认删除线程 · 1');
  await d.step('confirm only one thread',{caption});await shot('t242-cancel');
  const st=await d.status();await d.close(confirm);
  await verify('cancel',removed);
  assert.equal((await d.status()).revision,st.revision);await d.count(1);
  await d.click(del);await d.click(confirm);await d.count(2);
  await verify('remove 42 and its remaining reply 44',thread);
  await d.back('撤销',1);await verify('thread undo',removed);
  await d.back('重做',2);await verify('thread redo',thread);
  const bytes=await d.save(commentFiles);
  assert.ok(!strFromU8(bytes['word/comments.xml']).match(/<w:comment\b[^>]*w:id="4[234]"/u));
  await verify('thread reopened',thread);
  passed('UI-T242');
}
export const addCommentFixtures=[D012,D038];
export async function checkRibbonCommentAdd(context){
  const {evaluate,until,shot,passed,toggleMax,call}=context;
  for(const [i,name] of addCommentFixtures.entries()){
    if(i)await toggleMax(false);
    const tag='t241-'+(i?'D038':'D012');
    const d=await start(context,name,tag);
    const p=d.original.blocks[i?4:3],phrase=i?'relay card':'运维组',from=p.text.indexOf(phrase),to=from+phrase.length;
    const node=line(p.id),note='核对 '+phrase,reply='已核对 '+phrase;
    const base=notes(d.original);
    const field=form+' textarea';
    const type=async(selector,text)=>{
      await d.click(selector);await call('Input.insertText',{text});await d.paint();
    };
    const begin=async()=>{
      assert.equal(await d.select(node,node,from,to,Boolean(i)),phrase);
      await d.click(action('新建批注'));
      await d.observe(field);await type(field,note);
      assert.equal(await evaluate('document.querySelector('+JSON.stringify(field)+').value'),note);
    };
    const markers=()=>evaluate(`Array.from(CSS.highlights.get('word-comment-selected')??[],r=>{
      const range=new Range();
      range.setStart(r.startContainer,r.startOffset);range.setEnd(r.endContainer,r.endOffset);
      return range.toString();
    })`);
    const confirm=async(label,count,body=p.text)=>{
      const w=await d.word();
      const extras=notes(w).filter(row=>!base.some(item=>item.id===row.id));
      await d.step(label,{extras,text:w.blocks[i?4:3].text,highlight:await markers()});
      assert.deepEqual(notes(w).filter(row=>base.some(item=>item.id===row.id)),base);
      assert.equal(w.blocks[i?4:3].text,body);
      assert.equal(extras.length,count);
      if(count){
        const root=extras.find(c=>c.text===note);
        assert.equal(root.author,'mokrew');
        assert.deepEqual([root.startParagraphId,root.endParagraphId,root.startOffset,root.endOffset],[p.id,p.id,from,to]);
        if(count===2){
          const child=extras.find(c=>c.text===reply);
          assert.equal(child.replyToCommentId,root.id);assert.equal(child.author,'mokrew');
        }
        return root.id;
      }
    };
    const before=await d.status();
    await begin();await shot(tag+'-draft');await d.close(form);
    assert.equal((await d.status()).revision,before.revision);await d.count(0);
    await confirm('cancel',0);
    await begin();await d.click(form+' button[type=submit]');await d.count(1);
    const id=await confirm('insert root',1);
    await d.observe(card(id)+'[data-word-comment-active=true]');
    await until(async()=>JSON.stringify(await markers())===JSON.stringify([phrase]),'anchor highlights selected word');
    await shot(tag+'-root');
    await d.back('撤销',0);await confirm('undo root',0);
    await d.back('重做',1);await confirm('redo root',1);
    if(!await evaluate('document.querySelector(".word-comments:not([hidden])")!==null'))await d.click(action('批注窗格'));
    await d.click(current(id));
    await type(card(id)+' textarea',reply);
    await d.click(card(id)+' button[aria-label=发送回复]');await d.count(2);
    await confirm('reply',2);await shot(tag+'-reply');
    await d.back('撤销',1);await confirm('undo reply',1);
    await d.back('重做',2);await confirm('redo reply',2);
    await d.click(commentsPane+' button[aria-label=关闭批注]');
    await d.click(tab('home'));
    await d.clickGlyph(node,p.text.length-1);
    await d.typing('乙');await d.count(3);
    const edited=p.text.slice(0,-1)+'乙'+p.text.slice(-1);
    await confirm('continue typing on original paragraph',2,edited);
    await d.back('撤销',2);await confirm('undo typing',2);
    await d.back('重做',3);await confirm('redo typing',2,edited);
    const bytes=await d.save(commentFiles);
    assert.ok(strFromU8(bytes['word/comments.xml']).includes(note));
    assert.ok(strFromU8(bytes['word/comments.xml']).includes(reply));
    await confirm('reopened',2,edited);
  }
  passed('UI-T241');
}

const authorPanel='.office-word-review-authors';
const logical=rows=>rows.filter(r=>!(r.type==='move-to'&&r.pairedRevisionId));
const sorted=values=>[...values].sort();
async function isolateAuthor(d,author){
  const names=[...new Set(d.original.revisions.map(r=>r.author))];
  await d.click(action('修订作者'));
  for(const item of names.filter(name=>name!==author))await d.click(authorPanel+' input[type=checkbox][aria-label="'+item+'"]');
  await d.close(authorPanel);
}
async function batch(context,accept){
  const {evaluate,shot,valueOf,passed}=context;
  const code=accept?'253':'255',verb=accept?'接受':'拒绝';
  const d=await start(context,D037,'t'+code);
  const base=d.original,rows=base.revisions;
  const originalText=base.blocks.map(b=>b.text);
  assert.equal(logical(rows).length,7);
  assert.equal(base.trackChanges,false);
  const select=async()=>{
    const node=id=>paper+' '+rev(id)+':not([data-word-revision-badge])';
    const selected=await d.select(node('612'),node('621'),1,8,true);
    for(const id of ['613','614'])assert.ok(selected.includes(rows.find(r=>r.id===id).text));
    await d.step('reverse selection 621 to 612 crosses two intervening authors',{selected});
  };
  if(!accept)await select();
  await isolateAuthor(d,'Marta Chen');
  const affected={selection:['612','621','623'],visible:['610','612','621','623'],all:ids(base),stop:ids(base),current:['610']};
  const verify=async(label,removed=[],tracking=false)=>{
    const w=await d.word(),view=await d.marks();
    const remaining=rows.filter(r=>!removed.includes(r.id));
    const summary={physical:ids(w),logical:logical(w.revisions).map(r=>r.id),tracking:w.trackChanges,view};
    await d.step(label,summary);
    assert.deepEqual(revisions(w),revisions(base).filter(r=>!removed.includes(r.id)));
    assert.deepEqual(notes(w),notes(base));assert.equal(w.trackChanges,tracking);
    assert.deepEqual(summary.logical,logical(remaining).map(r=>r.id));
    for(const [a,b] of [['621','623'],['632','637']])assert.equal(ids(w).includes(a),ids(w).includes(b));
    if(removed.length<ids(base).length){
      const expected=originalText.map((text,n)=>{
        for(const r of rows.filter(r=>r.paragraphId===base.blocks[n].id&&removed.includes(r.id))){
          if((accept?['move-from','delete']:['move-to','insert']).includes(r.type))text=text.replace(r.text,'');
        }
        return text;
      });
      assert.deepEqual(w.blocks.map(b=>b.text),expected);
    }
    return w;
  };
  const order=accept?['current','visible','all','stop']:['selection','visible'];
  const scope=form+' select[aria-label="处理范围"]';
  const choose=async name=>{
    await d.click(action(verb+'修订'));await d.observe(scope);
    await valueOf(scope,name);await d.paint();
    const data=await evaluate('('+function(form){
      const node=document.querySelector(form),[scope,item]=node.querySelectorAll('select');
      return {scope:scope.value,revisions:[...item.options].map(o=>o.value),enabled:!item.disabled,
        choices:Object.fromEntries([...scope.options].map(o=>[o.value,o.textContent])),
        title:node.querySelector('button[type=submit]').textContent};
    }+')('+JSON.stringify(form)+')');
    await d.step('preview '+name,data);
    assert.deepEqual(sorted(data.revisions),['610','612','621']);
    assert.equal(data.scope,name);assert.equal(data.enabled,name==='current');
    assert.equal(data.choices.all,'文档全部修订（含隐藏） · 7');
    assert.equal(data.choices.visible,'所有可见修订 · 3');
    if(name==='selection')assert.equal(data.choices.selection,'选区内可见的修订 · 2');
    assert.equal(data.choices.stop,name==='stop'?'全部修订并停止修订 · 7':undefined);
    assert.equal(data.title,'确认'+verb+' · '+logical(rows.filter(r=>affected[name].includes(r.id))).length);
    await shot('t'+code+'-'+name);
  };
  await verify('filtered');
  const before=await d.status();
  await choose(order[0]);await d.close(form);
  assert.equal((await d.status()).revision,before.revision);await d.count(0);
  await verify('cancel');
  for(const name of order){
    const n=Number(name==='stop');
    if(n){await d.click(action('修订'));await d.count(1);await verify('record enabled',[],true)}
    if(name==='selection')await select();
    await choose(name);
    await d.click(form+' button[type=submit]:enabled');await d.count(n+1);
    const expected=await verify('apply '+name,affected[name]);
    await d.back('撤销',n);await verify('undo '+name,[],Boolean(n));
    await d.back('重做',n+1);await verify('redo '+name,affected[name]);
    if(name!==order.at(-1)){
      await d.back('撤销',0);await verify('restore before next example');
    }else{
      const bytes=await d.save(/^word\/(?:document|settings)\.xml$/u);
      const final=await verify('reopened '+name,affected[name]);
      assert.deepEqual(final.blocks.map(b=>b.text),expected.blocks.map(b=>b.text));
      const raw=strFromU8(bytes[main]);
      for(const id of affected[name])assert.ok(!new RegExp('<w:(?:ins|del|moveFrom|moveTo)\\b[^>]*w:id="'+id+'"','u').test(raw));
    }
  }
  passed('UI-T'+code);
}
export const checkRibbonBatch=context=>batch(context,true);
export const checkRibbonBatchReject=context=>batch(context,false);

async function displayMode(context,d,caption,mode){
  const button=await context.evaluate(`[...document.querySelectorAll('button[aria-label="修订显示"]')].find(b=>!b.disabled&&b.getClientRects().length)?.closest('.document-reading-controls')?'.document-reading-controls':'.document-ribbon'`);
  await d.click(button+' button[aria-label="修订显示"]');
  await d.click('[role=menuitem][aria-label="'+caption+'"]');
  await d.observe('.document-body[data-word-review-mode="'+mode+'"]');
  await d.paint();
}
export async function checkRibbonTracking(context){
  const {valueOf,shot,passed}=context;
  const d=await start(context,D012,'t247');
  const base=d.original;
  const [heading,first,,note]=base.blocks;
  const author='Local QA';
  const format=base.blocks[12];
  assert.equal(base.trackChanges,false);
  const pick=async(p,text)=>{
    const node=line(p.id),index=p.text.indexOf(text);
    assert.notEqual(index,-1);
    await d.clickGlyph(node,index);
    assert.equal(await d.select(node,node,index,index+text.length),text);
  };
  const summary=w=>({tracking:w.trackChanges,changes:revisions(w),text:w.blocks.map(b=>b.text),
    format:w.blocks[12].runs.map(r=>[r.text,!!r.bold]),plain:w.blocks[7].runs.map(r=>[r.text,!!r.bold])});
  const edit=async(label,n,fn,check)=>{
    const before=summary(await d.word());
    await fn();await d.count(n);
    const w=await d.word(),after=summary(w);
    await d.step(label,{...after,marks:await d.marks()});
    assert.deepEqual(notes(w),notes(base));check(w);
    await d.back('撤销',n-1);assert.deepEqual(summary(await d.word()),before);
    await d.back('重做',n);assert.deepEqual(summary(await d.word()),after);
  };
  const authorInput=form+' input[aria-label="本机修订作者"]';
  const authorForm=async()=>{
    await d.click(action('修订选项'));
    await d.click(menuItem('更改用户名…'));
    await d.observe(authorInput);
    return context.evaluate('document.querySelector('+JSON.stringify(authorInput)+').value');
  };
  const previous=await authorForm();
  assert.ok(previous&&previous!==author);
  await valueOf(authorInput,'Discarded QA');await d.close(form);
  assert.equal(await authorForm(),previous);
  await valueOf(authorInput,author);
  await d.click(form+' button[type=submit]');
  assert.equal(await authorForm(),author);await d.close(form);
  await d.step('cancel and apply local author',{previous,author,existing:revisions(base)});
  await d.count(0);
  const checkTracking=async(on,apply=false)=>{
    await d.observe(action('修订')+'[aria-pressed="'+on+'"]');
    await d.click(action('修订选项'));
    const choice=checkItem('修订')+'[aria-checked="'+on+'"]';
    await d.observe(choice);
    if(apply)await d.click(choice);else await d.close(choice);
  };
  await edit('enable through tracking menu',1,()=>checkTracking(false,true),w=>assert.equal(w.trackChanges,true));
  await checkTracking(true);
  const extra=w=>w.revisions.filter(r=>!ids(base).includes(r.id));
  const track=(w,kind,text)=>{
    const item=extra(w).find(r=>r.type===kind);assert.ok(item,kind);
    assert.equal(item.author,author);if(text)assert.equal(item.text,text);
  };
  await edit('record insertion',2,async()=>{
    await d.clickGlyph(line(first.id),2);await d.typing('新增');
  },w=>track(w,'insert','新增'));
  await edit('record deletion',3,async()=>{
    await pick(note,'运维组');await d.press('Backspace','Backspace',8);
  },w=>track(w,'delete','运维组'));
  await edit('record formatting',4,async()=>{
    await d.click(tab('home'));await pick(format,'END');await d.click(action('加粗'));
  },w=>track(w,'run-format'));
  await d.click(tab('review'));
  const tracked=await d.word();
  assert.equal(extra(tracked).length,3);
  await shot('t247-tracked');
  await displayMode(context,d,'最终稿','final');
  await d.count(4);assert.deepEqual(summary(await d.word()),summary(tracked));
  await displayMode(context,d,'标记视图','markup');
  await d.count(4);await d.click(tab('review'));
  await edit('tracking off via shortcut',5,async()=>{
    await d.clickGlyph(line(heading.id),1);
    await d.press('E','KeyE',69,modifier);
  },w=>assert.equal(w.trackChanges,false));
  await d.click(tab('review'));await checkTracking(false);
  const direct=w=>{
    assert.equal(w.trackChanges,false);assert.deepEqual(revisions(w),revisions(tracked));
  };
  await edit('direct insertion',6,async()=>{
    await d.clickGlyph(line(heading.id),1);await d.typing('常规');
  },w=>{direct(w);assert.ok(w.blocks[0].text.includes('常规'))});
  const plain=base.blocks[8];
  await edit('direct deletion',7,async()=>{
    await pick(plain,'读数');await d.press('Backspace','Backspace',8);
  },w=>{direct(w);assert.equal(w.blocks[8].text,plain.text.replace('读数',''))});
  await edit('direct formatting',8,async()=>{
    await d.click(tab('home'));await pick(base.blocks[7],'接班');await d.click(action('加粗'));
  },w=>{direct(w);assert.ok(w.blocks[7].runs.some(r=>r.text==='接班'&&r.bold))});
  const final=summary(await d.word());
  const data=await d.save(/^word\/(?:settings|document)\.xml$/u);
  assert.ok(strFromU8(data[main]).includes('Local QA'));
  assert.deepEqual(summary(await d.word()),final);
  assert.deepEqual(notes(await d.word()),notes(base));
  assert.deepEqual(revisions(await d.word()).filter(r=>ids(base).includes(r.id)),revisions(base));
  await d.step('reopened',final);passed('UI-T247','UI-L100','UI-L102');
}

const sampleTags=['D036','D037','D038'];
export async function checkRibbonDisplay(context){
  const {evaluate,shot,passed,toggleMax}=context;
  for(const [index,name] of displayFixtures.entries()){
    if(index)await toggleMax(false);
    const tag='t249-'+sampleTags[index];
    const d=await start(context,name,tag),base=d.original;
    const before=await d.status(),anchor=base.blocks.find(b=>b.type==='paragraph'&&b.text?.length>6);
    const query=line(anchor.id),chosen=await d.select(query,query,1,5,true);
    assert.equal(chosen,anchor.text.slice(1,5));
    const inspect=async (mode,suffix=mode)=>{
      const view=await d.marks();
      const current=await d.word(),state=await d.status();
      const render=await evaluate('('+function(){
        const p=[...document.querySelectorAll('.document-body .office-page p[data-paragraph]')];
        const text=p.map(el=>el.textContent).join('|');
        const word=p.find(el=>el.textContent.includes('signal plate'));
        let bold;
        if(word){
          const it=document.createTreeWalker(word,NodeFilter.SHOW_TEXT);
          while(it.nextNode())if(it.currentNode.textContent.includes('signal plate')){
            bold=Number(getComputedStyle(it.currentNode.parentElement).fontWeight)>=600;break;
          }
        }
        return {mode:document.querySelector('.document-body').dataset.wordReviewMode,text,bold,
          cards:[...document.querySelectorAll('.word-local-review [data-change]')].map(el=>el.dataset.change),
          comments:[...document.querySelectorAll('[data-word-comment-marker]:not([hidden])')].map(el=>el.dataset.wordCommentMarker),
          sourceMarks:document.querySelectorAll('[data-word-original-visible]').length};
      }+')()');
      await d.step(mode,{...render,view,revision:state.revision,track:current.trackChanges});
      assert.equal(render.mode,mode);
      assert.equal(view.selected,chosen);
      assert.deepEqual(revisions(current),revisions(base));
      assert.deepEqual(notes(current),notes(base));
      assert.equal(current.trackChanges,base.trackChanges);
      assert.equal(state.revision,before.revision);assert.equal(state.dirty,false);
      await d.count(0);assert.ok(view.pages>0);
      const original=mode==='original'||mode==='original-markup';
      if(index===0){
        assert.equal(render.text.includes('Dawn window 06:10'),mode!=='final');
        assert.equal(render.text.includes('Midday window 11:45'),!original);
        assert.equal(render.bold,!original);
      }
      if(index===1){
        assert.equal(render.text.includes('Use the west access door.'),mode!=='final');
        assert.equal(render.text.includes('Use the upper access door.'),!original);
      }
      if(mode==='markup'){
        assert.equal(view.selected,chosen);
        assert.equal(render.sourceMarks,0);
      }else assert.deepEqual(view.all,[]);
      if(mode==='original-markup'&&index<2){
        assert.deepEqual(sorted(render.cards),sorted(logical(base.revisions).map(r=>r.id)));
      }
      if(index===2){
        if(mode==='final'||mode==='original')assert.equal(render.comments.length,0);
        else assert.ok(render.comments.length>0);
      }
      await shot(tag+'-'+suffix);
      return {text:render.text,pages:view.pages};
    };
    const initial=await inspect('markup','before');
    const frames={};
    for(const [caption,mode] of [['最终稿','final'],['原稿','original'],['显示标记的原始状态','original-markup'],['标记视图','markup']]){
      await displayMode(context,d,caption,mode);
      frames[mode]=await inspect(mode);
    }
    assert.deepEqual(frames.markup,initial);
    assert.deepEqual(frames.original,frames['original-markup']);
    if(index===2)assert.deepEqual(frames.original,frames.final);
  }
  passed('UI-T249');
}

export async function checkRibbonFilters(context){
  const {evaluate,until,shot,passed,toggleMax,valueOf}=context;
  const kinds='.word-review-filter';
  for(const [index,name] of displayFixtures.entries()){
    if(index)await toggleMax(false);
    const tag='t250-'+sampleTags[index];
    const d=await start(context,name,tag);
    const original=d.original,initial=await d.status();
    const authors=sorted(new Set([...original.revisions,...original.comments].map(r=>r.author)));
    const checks=selector=>evaluate('Array.from(document.querySelectorAll('+JSON.stringify(selector+' input[type=checkbox]')+'),el=>[el.ariaLabel,el.checked])');
    const toggle=async(kind,names,all=false)=>{
      const menu=kind?kinds:authorPanel;
      await d.click(action(kind?'修订类型':'修订作者'));
      await d.observe(menu);
      const before=await checks(menu);
      if(!kind)assert.deepEqual(sorted(before.map(([name])=>name)),authors);
      if(all)await d.click(menu+' button[aria-label="显示所有标记"]');
      else for(const name of names)await d.click(menu+' input[type=checkbox][aria-label="'+name+'"]');
      const after=await checks(menu);
      await d.step('filters',{before,after});
      for(const [value,checked] of before)assert.equal(new Map(after).get(value),all||names.includes(value)?all||!checked:checked);
      await d.close(menu);
    };
    const verify=async(label,expected,threads)=>{
      await d.paint();
      const view=await d.marks(),w=await d.word(),status=await d.status();
      const comments=await evaluate(`[...new Set(Array.from(document.querySelectorAll('[data-word-comment-marker]:not([hidden])'),m=>m.dataset.wordCommentMarker))].sort()`);
      const cards=await evaluate(`Array.from(document.querySelectorAll('[data-word-comment-thread]'),m=>m.dataset.wordCommentThread).sort()`);
      await d.step(label,{view,comments,cards,revision:status.revision});
      assert.deepEqual(revisions(w),revisions(original));assert.deepEqual(notes(w),notes(original));
      assert.equal(status.revision,initial.revision);assert.equal(status.dirty,false);
      await d.count(0);
      if(expected)assert.deepEqual(sorted(view.visible),sorted(expected));
      if(threads)assert.deepEqual(comments,sorted(threads));
      if(index===2&&threads)assert.deepEqual(cards,sorted(threads));
    };
    if(index===0){
      await toggle(false,['Marta Chen']);
      await verify('Luis changes and Dena comments',['411','416','413','415'],['0']);
      await toggle(true,['插入文字','段落格式','批注']);
      await verify('author plus insertion, format and comment filters',['416','413'],[]);
      await d.click(action('下一条修订'));await d.observe(rev('416')+locate);
      await d.click(action('下一条修订'));await d.observe(rev('413')+locate);
      await d.observe(action('下一条修订')+':disabled');
      await d.click(action('上一条修订'));await d.observe(rev('416')+locate);
      await d.observe(action('上一条修订')+':disabled');
      await shot(tag+'-visible');
      await toggle(true,[],true);
      await verify('show all',ids(original),['0']);
      const author='Local reviewer';
      await d.click(action('修订选项'));
      await d.click('[role=menuitem][aria-label="更改用户名…"]');
      await valueOf(form+' input[aria-label="本机修订作者"]',author);
      await d.click(form+' button[type=submit]');
      await d.click(action('修订'));await d.count(1);
      await d.back('撤销',0);await d.back('重做',1);
      const paragraph=original.blocks.find(b=>b.type==='paragraph'&&b.text?.length>6);
      await d.clickGlyph(line(paragraph.id),2);await d.typing('QA');await d.count(2);
      const find=w=>w.revisions.find(r=>r.author===author&&r.text==='QA');
      const changed=await d.word(),added=find(changed);assert.ok(added);
      await d.back('撤销',1);assert.deepEqual(revisions(await d.word()),revisions(original));
      await d.back('重做',2);assert.ok(find(await d.word()));
      await d.click(tab('review'));await d.click(action('修订作者'));
      const result=await checks(authorPanel);
      assert.equal(new Map(result).get(author),true);
      await d.step('new author visible immediately',{result,added});
      await shot(tag+'-new');await d.close(authorPanel);
      await d.save(/^word\/(?:settings|document)\.xml$/u);
      assert.deepEqual(revisions(await d.word()),revisions(changed));
    }else if(index===1){
      await toggle(false,['Sam Iqbal','marta chen','Luis Reed']);
      await verify('case-specific author', ['610','612','621','623'],[]);
      await toggle(true,['插入文字']);
      await verify('one move with two members',['621','623'],[]);
      await d.click(action('下一条修订'));
      await d.observe(rev('621')+locate);
      await d.observe(action('下一条修订')+':disabled');await d.observe(action('上一条修订')+':disabled');
      await shot(tag+'-paired');
      await toggle(true,[],true);
      await toggle(true,['删除文字']);
      const all=(await d.marks()).all;
      await verify('hide deletion only',all.filter(id=>id!=='611'),['0']);
      await toggle(true,[],true);await verify('all restored',all,['0']);
    }else{
      await d.click(action('批注窗格'));await d.click(commentsPane+' button[aria-label=全部]');
      const roots=['7','14','42','90'];
      await verify('comments only',[],roots);
      await d.click(current('42'));
      await toggle(false,['Dara Voss','Jules Patel','Asha Reed','Inez Silva']);
      await verify('only Miles Hart reply, retained anchor',[],['42']);
      assert.deepEqual(await evaluate('Array.from(document.querySelectorAll("[data-word-comment-reply]"),n=>n.dataset.wordCommentReply)'),['43']);
      await shot(tag+'-reply');
      await toggle(true,['批注']);await verify('all comments hidden',[],[]);
      await d.observe(action('下一条批注')+':disabled');
      assert.equal(await evaluate("CSS.highlights.get('word-comment-selected')?.size??0"),0);
      await toggle(true,[],true);await verify('all comments restored',[],roots);
      await d.click(action('下一条批注'));await d.observe('[data-word-comment-active=true]');
      await shot(tag+'-all');
    }
  }
  passed('UI-T250');
}

const D085='docx-54-editable-ranges.docx',D118='docx-76-protected-inspection-form.docx',D119='docx-76-xml-control-mapping.docx';
export const protectFixtures=[D085,D119,D118];
export async function checkRibbonProtect(context){
  const {evaluate,valueOf,shot,toggleMax,passed,until}=context;
  const protection=w=>w.settings?.documentProtection?.enforcement?w.settings.documentProtection.edit:null;
  const summary=w=>({mode:protection(w),track:!!w.trackChanges,ranges:w.editableRanges??[],
    text:w.blocks.map(p=>p.text),comments:notes(w),changes:revisions(w),
    bold:w.blocks.map(p=>p.runs?.filter(r=>r.bold).map(r=>r.text))});
  const marks=()=>evaluate(`Array.from(CSS.highlights.get('word-editable-range')??[],r=>{
    const range=new Range();range.setStart(r.startContainer,r.startOffset);
    range.setEnd(r.endContainer,r.endOffset);return range.toString();
  })`);
  const keys=process.platform==='darwin'?4:2;
  const edit=async(d,n,label,fn,check)=>{
    const before=summary(await d.word());
    await fn();await d.count(n);await d.paint();
    const current=await d.word(),after=summary(current);
    await d.step(label,{...after,allowed:await marks()});check(current);
    await d.back('撤销',n-1);assert.deepEqual(summary(await d.word()),before);
    await d.back('重做',n);assert.deepEqual(summary(await d.word()),after);
  };
  const set=async(d,n,mode)=>edit(d,n,'protection '+mode,async()=>{
    if(!mode){await d.click(action('停止保护'));return}
    await d.click(action('设置保护'));
    await valueOf(form+' select',mode);await d.click(form+' button[type=submit]');
  },w=>assert.equal(protection(w),mode));
  const choose=async(d,p,term)=>{
    const start=p.text.indexOf(term),node=line(p.id);
    assert.ok(start>=0);
    assert.equal(await d.select(node,node,start,start+term.length),term);
  };
  const locked=async(d,p,term,n,tag)=>{
    await d.click(tab('home'));await choose(d,p,term);
    const target=action('加粗')+':disabled';
    await d.observe(target);
    const hint=await evaluate('document.querySelector('+JSON.stringify(target)+').title');
    assert.match(hint,/只读|批注/u);
    const before=summary(await d.word()),state=await d.status();
    await d.press('b','KeyB',66,keys);
    await d.paint();await d.count(n);
    assert.deepEqual(summary(await d.word()),before);
    assert.equal((await d.status()).revision,state.revision);
    await d.step(tag+' bold disabled and shortcut ignored',{term,hint,allowed:await marks()});
    await shot('t263-'+tag);
  };
  const checkRange=async()=>{
    const d=await start(context,D085,'t263-D085');
    const p=d.original.blocks.find(p=>p.text?.startsWith('Protected text.'));
    const text='Flow setting',from=p.text.indexOf(text);
    assert.deepEqual(await marks(),[]);
    await choose(d,p,text);
    await edit(d,1,'editable exception',()=>d.click(action('允许编辑选区')),w=>{
      const [r]=w.editableRanges;
      assert.deepEqual([r.start.offset,r.end.offset,r.group],[from,from+text.length,'everyone']);
    });
    await set(d,2,'readOnly');
    assert.deepEqual(await marks(),[text]);
    await locked(d,p,'Protected',2,'read-only');
    await choose(d,p,text);
    await d.observe(action('加粗')+':enabled');
    const replacement='Approved flow';
    await edit(d,3,'authorized input',()=>d.typing(replacement),w=>{
      assert.equal(w.blocks.find(b=>b.id===p.id).text,p.text.replace(text,replacement));
      assert.equal(w.editableRanges[0].end.offset,from+replacement.length);
    });
    assert.deepEqual(await marks(),[replacement]);
    await shot('t263-exception');
    const final=summary(await d.word());
    const bytes=await d.save(/^word\/(?:document|settings)\.xml$/u);
    assert.match(strFromU8(bytes[main]),/<w:permStart\b[^>]*w:edGrp="everyone"[\s\S]*Approved flow[\s\S]*?<w:permEnd\b/u);
    assert.match(strFromU8(bytes['word/settings.xml']),/w:edit="readOnly"/u);
    assert.deepEqual(summary(await d.word()),final);
    await d.step('readOnly reopened',final);
  };
  const checkModes=async()=>{
    const d=await start(context,D119,'t263-D119');
    const p=d.original.blocks[1];
    assert.deepEqual(await marks(),[]);
    await set(d,1,'comments');
    await locked(d,p,'Complete',1,'comments-only');
    await d.click(tab('review'));await choose(d,p,'Complete');
    await d.observe(action('修订')+':disabled');
    const text='Local note';
    await edit(d,2,'authorized comment',async()=>{
      await d.click(action('新建批注'));await d.click(form+' textarea');await d.typing(text);
      await d.click(form+' button[type=submit]');
    },w=>{assert.equal(w.comments.at(-1).text,text);assert.equal(w.blocks[1].text,p.text)});
    await set(d,3,null);
    await set(d,4,'trackedChanges');
    await d.observe(action('修订')+':disabled');
    await d.observe(action('接受')+':disabled');
    await edit(d,5,'mandatory revision',async()=>{
      await d.clickGlyph(line(p.id),2);await d.typing('追踪');
    },w=>{assert.equal(w.trackChanges,true);assert.equal(w.revisions.at(-1).text,'追踪')});
    await shot('t263-tracked');
    const final=summary(await d.word());
    const bytes=await d.save(/^(?:word\/(?:settings|document|comments\w*|people)\.xml|word\/_rels\/document\.xml\.rels|\[Content_Types\]\.xml)$/u);
    assert.match(strFromU8(bytes['word/settings.xml']),/w:edit="trackedChanges"/u);
    assert.match(strFromU8(bytes[main]),/<w:ins\b[\s\S]*?追踪/u);
    assert.deepEqual(summary(await d.word()),final);
    await d.step('trackedChanges reopened',final);
  };
  const checkForm=async()=>{
    const d=await start(context,D118,'t263-D118','developer');
    assert.equal(protection(d.original),'forms');
    assert.deepEqual(await marks(),[]);
    assert.equal(await evaluate('!!document.querySelector('+JSON.stringify(tab('home'))+')'),false);
    await set(d,1,null);
    await d.click(tab('review'));
    await set(d,2,'forms');
    await d.click(tab('developer'));
    const fill='Local operator';
    await edit(d,3,'fillable only',async()=>{
      await d.click(action('填写允许编辑的控件'));
      const menu=await evaluate('[...document.querySelectorAll("[role=menuitem]")].map(b=>b.ariaLabel)');
      assert.ok(!menu.includes('Supervisory approval'));assert.ok(menu.includes('Shift operator'));
      await d.step('authorized controls',{menu});await shot('t263-forms');
      await d.click('[role=menuitem][aria-label="Shift operator"]');
      await valueOf(form+' [aria-label="Shift operator"]',fill);
      await d.click(form+' button[type=submit]');
    },w=>{assert.ok(w.blocks[2].text.includes(fill));assert.ok(w.blocks[4].text.includes('Fixed review record'))});
    const final=summary(await d.word());
    const bytes=await d.save(/^(?:word\/(?:settings|document)\.xml|customXml\/item76\.xml)$/u);
    assert.match(strFromU8(bytes['customXml/item76.xml']),/<fac:operator>Local operator<\/fac:operator>/u);
    assert.match(strFromU8(bytes['word/settings.xml']),/w:edit="forms"/u);
    assert.deepEqual(summary(await d.word()),final);
    await d.step('forms reopened',final);
  };
  await checkRange();await toggleMax(false);
  await checkModes();await toggleMax(false);
  await checkForm();
  passed('UI-T263');
}

async function jumpMove(d,group,side){
  await d.click(action('成组处理移动'));
  const target='[data-word-move-group="'+group+'"] button[aria-label="定位移动'+side+'"]';
  await d.click(target);
}
export async function checkRibbonNavigation(context){
  const {evaluate,passed,shot}=context;
  const d=await start(context,D037,'t256-257');
  const initial=await d.status(),base=d.original;
  const prev=action('上一条修订'),next=action('下一条修订');
  await d.click(action('审阅窗格'));
  const check=async(label,id,expected,page=1)=>{
    const view=await d.marks();
    const panels=await evaluate(`(()=>{
      const list=[...document.querySelectorAll('.word-local-review [data-change]')];
      const hit=document.querySelector('[data-word-revision-located]');
      return {ids:list.map(el=>el.dataset.change),current:list.filter(el=>el.ariaPressed==="true").map(el=>el.dataset.change),
        page:Number(hit?.closest('[data-document-page]')?.dataset.documentPage),inView:hit?.getBoundingClientRect().bottom>0&&hit.getBoundingClientRect().top<innerHeight};
    })()`);
    await d.step(label,{id,view,panels});assert.deepEqual(view.located,[id]);
    assert.equal(panels.page,page);assert.ok(panels.inView);
    assert.deepEqual(panels.ids,expected);
    const logicalId=id==='637'?'632':id;
    assert.deepEqual(panels.current,[logicalId]);
    await d.observe(prev+(logicalId===expected[0]?':disabled':':enabled'));
    await d.observe(next+(logicalId===expected.at(-1)?':disabled':':enabled'));
    const current=await d.word(),state=await d.status();
    assert.deepEqual(revisions(current),revisions(base));assert.deepEqual(notes(current),notes(base));
    assert.deepEqual(current.blocks.map(b=>b.text),base.blocks.map(b=>b.text));
    assert.equal(state.revision,initial.revision);assert.equal(state.dirty,false);
    await d.count(0);
  };
  const all=logical(base.revisions).map(r=>r.id);
  await jumpMove(d,'632','目标');
  await check('initial move target','637',all,2);
  await shot('t256-move-end');
  await d.click(prev);await check('previous across pages','621',all);
  await shot('t256-move-prev');
  await isolateAuthor(d,'Marta Chen');
  const filtered=['610','612','621'];
  await d.click(prev);await check('skip 613 and 614','612',filtered);
  await d.click(prev);await check('first visible','610',filtered);
  await shot('t256-first');
  await d.click(next);await check('skip hidden delete','612',filtered);
  await d.click(next);await check('last visible','621',filtered);
  await shot('t257-last-visible');
  await d.click(action('修订作者'));
  await d.click(authorPanel+' button[aria-label="显示所有作者"]');
  await d.close(authorPanel);
  await d.click(next);await check('last logical','632',all);
  await shot('t257-last');
  passed('UI-T256','UI-T257');
}

export async function checkRibbonMoves(context){
  const {shot,passed}=context;
  const d=await start(context,D037,'t258'),base=d.original;
  const verify=async(label,inline,block)=>{
    const w=await d.word();
    const projected=sorted(w.revisions.flatMap(r=>(r.moveMembers??[r]).map(m=>m.id)));
    const view=await context.until(async()=>{
      const shown=await d.marks();
      return sorted(shown.all).join(',')===projected.join(',')&&shown;
    },'paper shows only remaining move members '+label);
    const text=w.blocks.map(b=>b.text),cut=text.indexOf('Destination Positions');
    assert.ok(cut>0);
    const positions=phrase=>[text.slice(0,cut),text.slice(cut)].map(parts=>parts.join('\n').split(phrase).length-1);
    const inlineHits=positions('the counterweight transfer');
    const blockHits=['Inspect the downstream hinge for movement.','Photograph the handwheel before leaving the platform.'].map(positions);
    const missing=[...(inline?['621','623']:[]),...(block?['632','637']:[])];
    const expected=kind=>kind==='接受'?[0,1]:kind==='拒绝'?[1,0]:[1,1];
    await d.step(label,{remaining:ids(w),inlineHits,blockHits,text,view});
    assert.deepEqual(inlineHits,expected(inline));
    assert.deepEqual(blockHits,[expected(block),expected(block)]);
    assert.deepEqual(revisions(w),revisions(base).filter(r=>!missing.includes(r.id)));
    assert.deepEqual(notes(w),notes(base));
    for(const id of missing)assert.ok(!view.all.includes(id));
    if(block)assert.ok(!view.all.some(id=>/^63[1-46-9]$/u.test(id)));
    return text;
  };
  await verify('original');
  for(const [group,source,target,n] of [['621','621','623',1],['632','632','637',2]]){
    const before=n===1?[]:['接受'];
    const verb=n===1?'接受':'拒绝';
    const expected=[...before,verb];
    let first;
    for(const [side,id] of [['来源',source],['目标',target]]){
      await jumpMove(d,group,side);
      const location=await d.marks();assert.deepEqual(location.located,[id]);
      await d.step('locate '+id,location);await shot('t258-'+id);
      await d.click(action(verb));await d.count(n);
      const text=await verify(verb+' '+id,...expected);
      if(first)assert.deepEqual(text,first);
      first=text;
      await d.back('撤销',n-1);await verify('undo '+id,...before);
      await d.back('重做',n);await verify('redo '+id,...expected);
      if(side==='来源'){await d.back('撤销',n-1);await verify('restore pair '+group,...before)}
    }
  }
  const final=await verify('before save','接受','拒绝');
  const bytes=await d.save(/^word\/document\.xml$/u);
  assert.doesNotMatch(strFromU8(bytes[main]),/<w:move(?:From|To)/u);
  assert.deepEqual(await verify('reopened','接受','拒绝'),final);
  passed('UI-T258');
}

export const threadFixtures=[D038];
export async function checkRibbonCommentSteps(context){
  const {evaluate,shot,passed}=context;
  const d=await start(context,D038,'t243-245'),base=d.original,initial=await d.status();
  const selected='[data-word-comment-active="true"]';
  const all=['42','14','90','7'],prev=action('上一条批注'),next=action('下一条批注');
  const selectFilter=label=>d.click(commentsPane+' button[aria-label="'+label+'"]');
  const check=async(label,id,expected=all)=>{
    await d.observe(card(id)+selected);await d.paint();
    const current=await evaluate(`(()=>{
      const entries=[...document.querySelectorAll('[data-word-comment-thread]')];
      const active=entries.find(el=>el.dataset.wordCommentActive==='true');
      const marker=document.querySelector('[data-word-comment-marker][aria-pressed=true]');
      const message=active.querySelector(':scope > .word-comment-text');
      const bounds=message.getBoundingClientRect(),panel=active.parentElement.getBoundingClientRect();
      return {cards:entries.map(el=>el.dataset.wordCommentThread),active:active.dataset.wordCommentThread,
        marker:marker?.dataset.wordCommentMarker,page:Number(marker?.closest('[data-document-page]')?.dataset.documentPage),
        focused:document.activeElement?.closest('[data-word-comment-thread]')?.dataset.wordCommentThread,
        text:message.textContent,visible:bounds.top>=panel.top-1&&bounds.bottom<=panel.bottom+1&&message.scrollHeight<=message.clientHeight+1,
        ranges:Array.from(CSS.highlights.get('word-comment-selected')??[],r=>{
          const range=new Range();range.setStart(r.startContainer,r.startOffset);range.setEnd(r.endContainer,r.endOffset);
          return [r.startContainer.parentElement.closest('p[data-paragraph]').dataset.paragraph,range.toString()];
        })};
    })()`);
    await d.step(label,current);
    const item=base.comments.find(c=>c.id===id);
    assert.deepEqual(current.cards,expected);
    assert.equal(current.active,id);assert.equal(current.marker,id);assert.equal(current.focused,id);
    assert.equal(current.page,['42','14'].includes(id)?1:2);
    assert.equal(current.text,item.text);assert.equal(current.visible,true);
    const first=base.blocks.findIndex(p=>p.id===item.startParagraphId),last=base.blocks.findIndex(p=>p.id===item.endParagraphId);
    const spans=base.blocks.slice(first,last+1).map((p,i)=>[p.id,p.text.slice(i?0:item.startOffset,first+i===last?item.endOffset:undefined)]);
    assert.deepEqual(current.ranges,spans);
    const state=await d.status();
    assert.equal(state.revision,initial.revision);assert.equal(state.dirty,false);await d.count(0);
    assert.deepEqual(notes(await d.word()),notes(base));
  };
  await d.click(action('批注窗格'));await selectFilter('全部');await d.click(current('14'));
  await d.click(prev);await check('previous from second','42');await shot('t244-first');
  await d.click(prev);await check('first wraps to last','7');await shot('t244-wrap');
  await d.click(next);await check('last wraps to first','42');await shot('t245-wrap');
  await d.click(next);await check('second overlapping anchor','14');
  await d.click(next);await check('cross page','90');await shot('t245-next-page');
  await d.click(next);await check('two-paragraph anchor','7');
  await selectFilter('未解决');
  await d.click(next);await check('first unresolved','42',['42','90']);
  await d.click(next);await check('skip resolved','90',['42','90']);await shot('t245-filtered');
  await selectFilter('全部');
  const menu=label=>'[role=menuitem][aria-label="'+label+'"]';
  const confirm='[role=menuitem][aria-label^="确认删除线程"]';
  const revise=async(label,missing=[])=>{
    const w=await d.word();
    await d.step(label,{retained:notes(w)});
    assert.deepEqual(notes(w),notes(base).filter(c=>!missing.includes(c.id)));
    assert.deepEqual(w.blocks.map(b=>b.text),base.blocks.map(b=>b.text));
    assert.deepEqual(revisions(w),revisions(base));
  };
  const choose=async(label,total,tag,missing,finish=false)=>{
    await d.click(action('删除批注'));
    await d.observe(menu(label));
    const options=await evaluate('[...document.querySelectorAll("[role=menuitem]")].map(el=>[el.ariaLabel,el.disabled])');
    await d.step(label,{options});
    await shot('t243-'+tag+'-menu');
    await d.click(menu(label));await d.observe(confirm);
    const title=await evaluate('document.querySelector('+JSON.stringify(confirm)+').ariaLabel');
    assert.equal(title,'确认删除线程 · '+total);await d.step(label+' confirmation',{title});
    await shot('t243-'+tag+'-confirm');
    await d.close(confirm);await d.count(0);await revise('cancel '+tag);
    await d.click(action('删除批注'));await d.click(menu(label));await d.click(confirm);
    await d.count(1);await revise('apply '+tag,missing);
    await d.back('撤销',0);await revise('undo '+tag);
    await d.back('重做',1);await revise('redo '+tag,missing);
    if(!finish){await d.back('撤销',0);await revise('restore '+tag)}
  };
  await d.click(current('90'));
  await choose('删除当前线程',1,'current',['90']);
  await choose('删除全部批注',4,'all',base.comments.map(c=>c.id));
  await d.click(action('修订作者'));
  for(const author of ['Miles Hart','Asha Reed'])await d.click(authorPanel+' input[type=checkbox][aria-label="'+author+'"]');
  await d.close(authorPanel);
  await d.click(current('42'));
  await d.click(action('删除批注'));
  await d.observe(menu('删除当前线程')+':disabled');
  await d.close(menu('删除当前线程'));
  const removed=['14','18','90'];
  await choose('删除可见的完整线程',2,'visible',removed,true);
  const saved=await d.save(commentFiles);
  const xml=strFromU8(saved['word/comments.xml']);
  for(const row of base.comments)assert.equal(new RegExp('<w:comment\\b[^>]*w:id="'+row.id+'"','u').test(xml),!removed.includes(row.id));
  await revise('reopened',removed);
  passed('UI-T243','UI-T244','UI-T245');
}

export async function checkRibbonCommentPane(context){
  const {evaluate,resize,shot,passed}=context;
  const d=await start(context,D038,'t246'),initial=await d.status();
  const entry=card('42')+' textarea',draft='Local draft 42';
  const inspect=async(label)=>{
    await d.paint();
    const data=await evaluate(`(()=>{
      const body=document.querySelector('.document-body'),pane=document.querySelector('.word-comments');
      const box=el=>{if(!el)return;const {x,y,width,height}=el.getBoundingClientRect();return {x,y,width,height}};
      const active=pane.querySelector('[data-word-comment-active=true]');
      const leader=document.querySelector('[data-word-comment-leader]');
      const marker=document.querySelector('[data-word-comment-marker="42"]'),r=marker.getBoundingClientRect();
      const button=document.querySelector('.document-ribbon button[aria-label="批注窗格"]');
      return {dock:body.closest('.dock').offsetWidth,open:!pane.hidden,panel:box(pane),body:box(body),page:box(body.querySelector('.office-page')),
        marker:box(marker),leader:leader?.dataset.wordCommentLeader,lines:leader?[...leader.children].map(box):[],
        markerHit:document.elementFromPoint(r.x+r.width/2,r.y+r.height/2)?.closest('[data-word-comment-marker]')?.dataset.wordCommentMarker,
        current:active?.dataset.wordCommentThread,draft:active?.querySelector('textarea')?.value,
        hit:button?.offsetWidth,selection:getSelection().toString(),pages:body.querySelectorAll('.office-page').length,
        selected:Array.from(CSS.highlights.get('word-comment-selected')??[],r=>{
          const range=new Range();range.setStart(r.startContainer,r.startOffset);range.setEnd(r.endContainer,r.endOffset);
          return range.toString();
        })};
    })()`);
    await d.step(label,data);await shot('t246-'+label);
    assert.equal(data.dock,416);assert.equal(data.pages,2);
    assert.equal((await d.status()).revision,initial.revision);await d.count(0);
    assert.deepEqual(notes(await d.word()),notes(d.original));
    return data;
  };
  await d.click('.word-zoom-controls button[aria-label="适应整页"]');
  await resize(464,960);await d.paint();
  const heading=d.original.blocks[0],node=line(heading.id);
  const original=await d.select(node,node,1,7,true);
  assert.equal(original,heading.text.slice(1,7));
  const initialView=await inspect('closed');
  assert.equal(initialView.selection,original);
  const toggle=async()=>{
    const pane='button[aria-label="批注窗格"]';
    const mode=await evaluate('document.querySelector('+JSON.stringify(ribbon+' '+pane)+')?.closest(".office-group-slot")?.dataset.officeGroup');
    assert.ok(['inline','compact','hidden'].includes(mode),'批注窗格所在的功能组 '+mode);
    if(mode==='inline')await d.click(ribbon+' '+pane);
    else {
      if(mode==='compact')await d.click(ribbon+' .office-group-trigger[aria-label="批注"]');
      else {
        await d.click(ribbon+' .office-group-overflow:not([hidden])');
        await d.click(menuItem('批注'));
      }
      await d.click('.office-group-popup '+pane);
    }
    await d.paint();
  };
  await toggle();
  const opened=await inspect('opening');
  assert.equal(opened.selection,original);
  await toggle();
  const folded=await inspect('selection-hide');
  assert.equal(folded.open,false);assert.equal(folded.selection,original);
  await toggle();
  const revived=await inspect('selection-show');
  assert.equal(revived.open,true);assert.equal(revived.selection,original);
  await d.click(current('42'));
  const first=await inspect('open');
  await evaluate('document.querySelector('+JSON.stringify(entry)+').scrollIntoView({block:"center"})');
  await d.click(entry);await d.typing(draft);
  const typed=await inspect('draft');
  await d.click(commentsPane+' button[aria-label="关闭批注"]');
  const closed=await inspect('hide');
  await toggle();
  const again=await inspect('show');
  const c=d.original.comments.find(c=>c.id==='42');
  const text=d.original.blocks.find(b=>b.id===c.startParagraphId).text.slice(c.startOffset,c.endOffset);
  assert.equal(closed.open,false);assert.equal(closed.leader,undefined);
  assert.deepEqual(closed.selected,[text]);
  for(const v of [first,typed,again]){
    assert.equal(v.open,true);
    assert.equal(v.current,'42');assert.equal(v.leader,'42');assert.equal(v.markerHit,'42');
    assert.deepEqual(v.selected,[text]);
    assert.equal(v.lines.length,2);
    assert.ok(Math.abs(v.lines[0].y-v.marker.y-v.marker.height/2)<1);
    assert.ok(v.body.y+v.body.height<=v.panel.y+1||v.body.x+v.body.width<=v.panel.x+1);
  }
  assert.equal(typed.draft,draft);assert.equal(again.draft,draft);
  assert.deepEqual(closed.body,initialView.body);
  assert.deepEqual(again.body,first.body);
  passed('UI-T246');
}

export const reviewDefaults=[D008],reviewChanges=[D036],reviewComments=[D038];
const menuItem=name=>'[role=menuitem][aria-label="'+name+'"]';
const checkItem=name=>'[role=menuitemcheckbox][aria-label="'+name+'"]';
const modifier=(process.platform==='darwin'?4:2)|8;
const submit=form+' button[type=submit]:enabled';
async function markupChoice(d,name,checked){
  await d.click(action('显示标记'));
  const item=checked===undefined?menuItem(name):checkItem(name)+'[aria-checked="'+checked+'"]';
  await d.click(item);
}
export async function checkReviewDefaults(context){
  const d=await start(context,D008,'review-defaults');
  assert.deepEqual(ids(d.original),[]);
  for(const label of ['修订作者','审阅时间','接受','拒绝','接受修订','拒绝修订'])await d.observe(action(label)+':disabled');
  await d.click(action('显示标记'));
  for(const label of ['插入和删除','格式设置','批注'])await d.observe(checkItem(label)+'[aria-checked=true]');
  for(const label of ['审阅人','审阅时间'])await d.observe(menuItem(label)+':disabled');
  await context.shot('review-defaults');
  await d.close(checkItem('格式设置'));
  await d.click(action('修订选项'));
  await d.observe(menuItem('接受对文档所做的所有修订')+':disabled');
  await context.shot('review-defaults-shortcut');
  await d.step('No changes, no author or date filters, accept and reject disabled');
  await d.count(0);
}
const checkedAuthors=(context)=>context.evaluate('Array.from(document.querySelectorAll(".office-word-review-authors input[type=checkbox]"),e=>[e.ariaLabel,e.checked])');
async function verifyReview(context,d,label,changes,comments){
  await d.paint();
  const marks=await d.marks();
  const markers=await context.evaluate('Array.from(document.querySelectorAll("[data-word-comment-marker]:not([hidden])"),el=>el.dataset.wordCommentMarker)');
  const rows=await context.evaluate('Array.from(document.querySelectorAll(".word-local-review [data-change]"),el=>el.dataset.change)');
  await d.step(label,{marks,markers,rows});
  assert.deepEqual(sorted(marks.visible),sorted(changes));
  if(comments)assert.deepEqual(sorted(new Set(markers)),sorted(comments));
  const w=await d.word();
  assert.deepEqual(revisions(w),revisions(d.original));
  assert.deepEqual(notes(w),notes(d.original));
  assert.equal((await d.status()).dirty,false);
  await d.count(0);
  return rows;
}
export const reviewBalloons=[D008,D036];
const balloonModes=['在批注框中显示修订内容','以嵌入方式显示所有修订','在批注框中显示修订者信息','仅在批注框中显示批注与格式设置'];
const balloonDetails=['显示审阅者','显示审阅者头像','显示日期','显示时间','显示批注底纹'];
async function balloonChoice(context,d,mode,selected,flags=[true,true,true,true,true]){
  await d.click(action('显示标记'));
  await d.click(menuItem('使用批注框')+'[aria-haspopup=menu]');
  const radio=name=>'[role=menuitemradio][aria-label="'+name+'"]';
  await d.observe(radio(balloonModes[mode])+'[aria-checked=true] .menu-check-indicator .icon');
  const values=await context.evaluate('('+function(){
    const panel=document.querySelector('.menu-check-indicator .icon').closest('[role="menu"]');
    return Array.from(panel.querySelectorAll('button'),b=>[b.ariaLabel,b.role,b.ariaChecked,b.disabled]);
  }+')()');
  await d.step('balloon menu',{values,selected});
  assert.deepEqual(values,[...balloonModes.map((name,i)=>[name,'menuitemradio',String(mode===i),false]),
    ...balloonDetails.map((name,i)=>[name,'menuitemcheckbox',String(flags[i]),false])]);
  await d.click(selected<4?radio(balloonModes[selected]):checkItem(balloonDetails[selected-4]));
}
function readBalloons(){
  const doc=document.querySelector('.document-body'),side=document.querySelector('.word-review-balloons');
  const del=doc.querySelector('[data-word-revision="410"]'),insert=doc.querySelector('[data-word-revision="411"]');
  const p=del.closest('p'),sheet=p.closest('.office-page');
  const box=sheet.getBoundingClientRect(),style=getComputedStyle(sheet);
  const range=new Range();range.selectNodeContents(p);
  const lines=Array.from(range.getClientRects(),rect=>[rect.x-box.x,rect.y-box.y,rect.width,rect.height]);
  const cards=Array.from(document.querySelectorAll('[data-word-balloon]'),e=>{
    const k=e.dataset.wordBalloon,leader=side.querySelector('[data-word-balloon-line="'+k+'"]');
    const rect=e.getBoundingClientRect();
    return {k,visible:!e.hidden,line:leader.getAttribute('d'),text:e.querySelector('.word-balloon-text').textContent,
      name:e.querySelector('strong')?.textContent??'',avatar:e.querySelector('.word-balloon-avatar')?.textContent??'',
      timestamp:e.querySelector('time')?.dateTime??'',time:e.querySelector('time')?.textContent??'',
      top:rect.top,bottom:rect.bottom,left:rect.left};
  });
  return {frame:[box.width,box.height,style.paddingLeft,style.paddingRight,p.offsetWidth],lines,cards,
    right:box.right,mode:doc.dataset.wordReviewBalloons??'inline',width:side?.offsetWidth??0,
    deletion:[del.textContent,del.getBoundingClientRect().width],insertion:[insert.textContent,insert.getBoundingClientRect().width],
    shade:getComputedStyle(p,'::highlight(word-comment-mark)').backgroundColor};
}
export async function checkReviewBalloons(context){
  const d0=await start(context,D008,'balloon-empty');
  await balloonChoice(context,d0,1,0);
  assert.ok(!await context.evaluate('!!document.querySelector(".word-review-balloons")'));
  await verifyReview(context,d0,'empty',[],[]);
  await balloonChoice(context,d0,0,1);
  await context.toggleMax(false);
  const d=await start(context,D036,'balloon-marks'),all=ids(d.original);
  const state=async stage=>{
    await d.paint();
    const data=await context.evaluate('('+readBalloons.toString()+')()');
    await d.step(stage,data);
    return data;
  };
  const base=await state('inline');
  assert.equal(base.mode,'inline');assert.equal(base.width,0);assert.deepEqual(base.cards,[]);
  assert.equal(base.deletion[0],'Dawn window 06:10');assert.ok(base.deletion[1]>0);
  assert.equal(base.insertion[0],'Midday window 11:45');assert.ok(base.insertion[1]>0);
  const verify=async(stage,mode,ids,linked)=>{
    const row=await state(stage);
    assert.equal(row.mode,mode);assert.ok(row.width>0);assert.deepEqual(row.frame,base.frame);
    const expect=[...ids.map(id=>'change:'+id),'comment:0'];
    assert.deepEqual(sorted(row.cards.map(n=>n.k)),sorted(expect));
    const shown=row.cards.filter(n=>n.visible).sort((a,b)=>a.top-b.top);
    for(const key of linked){
      const node=shown.find(n=>n.k===key);
      assert.ok(node?.line,key+' linked');assert.match(node.line,/^M -[\d.]+ [\d.]+ H -[\d.]+ L 5 [\d.]+$/u);
      assert.ok(node.left>row.right,key+' outside the page');
    }
    shown.forEach((node,i)=>{if(i)assert.ok(node.top>=shown[i-1].bottom)});
    assert.ok(row.cards.find(c=>c.k==='comment:0').text.includes(d.original.comments[0].text));
    await context.shot('balloon-'+stage);
    return row;
  };
  await context.shot('balloon-inline');
  await balloonChoice(context,d,1,0);
  const content=await verify('content','content',['410','412','414','415','417'],['change:410','comment:0']);
  assert.deepEqual(content.deletion,[base.deletion[0],0]);assert.deepEqual(content.insertion,base.insertion);
  assert.ok(content.cards.find(n=>n.k==='change:410').text.includes(base.deletion[0]));
  assert.notDeepEqual(content.lines,base.lines);
  const target=d.original.blocks.find(b=>b.id===d.original.revisions.find(r=>r.id==='411').paragraphId);
  const offset=target.text.indexOf(base.insertion[0])+7;
  await d.clickGlyph(line(target.id),offset);await d.paint();
  const point=await d.cursor();await d.step('after collapsed deletion',{point});
  assert.equal(point.id,target.id);assert.equal(point.offset,offset);
  await balloonChoice(context,d,0,2);
  const authors=await verify('authors','authors',all,['change:410','change:411','comment:0']);
  assert.deepEqual(authors.lines,base.lines);
  const first=row=>row.cards.find(n=>n.k==='change:410');
  const original=first(authors);
  assert.equal(original.name,'Marta Chen');assert.equal(original.avatar,'MC');
  assert.equal(original.timestamp,d.original.revisions.find(r=>r.id==='410').date);
  assert.ok(original.time);assert.ok(!original.text.includes(base.deletion[0]));
  const flags=balloonDetails.map(()=>true);
  for(const i of [0,1,2,3,4,2,3,1,0,4]){
    await balloonChoice(context,d,2,4+i,flags);flags[i]=!flags[i];
    const current=await state('detail '+i+' '+flags[i]),row=first(current);
    assert.equal(row.name,flags[0]?original.name:'');assert.equal(row.avatar,flags[1]?original.avatar:'');
    assert.equal(row.timestamp,flags[2]||flags[3]?original.timestamp:'');
    assert.equal(!!row.time,flags[2]||flags[3]);
    if(flags[2]!==flags[3])assert.ok(original.time.includes(row.time)&&original.time!==row.time);
    assert.equal(current.shade,flags[4]?authors.shade:'rgba(0, 0, 0, 0)');
  }
  assert.notEqual(authors.shade,'rgba(0, 0, 0, 0)');
  await d.click('[data-word-balloon="change:411"]');await d.observe(rev('411')+locate);
  assert.equal((await d.marks()).selected,base.insertion[0]);
  await balloonChoice(context,d,2,3);
  const format=await verify('format','format',['415','417'],['comment:0']);
  assert.deepEqual(format.lines,base.lines);
  await markupChoice(d,'格式设置',true);
  assert.deepEqual((await state('format filter')).cards.map(n=>n.k),['comment:0']);
  await markupChoice(d,'格式设置',false);
  await context.evaluate('document.querySelector("[data-word-revision=\\"417\\"]").scrollIntoView({block:"center"})');
  await context.until(()=>context.evaluate('Boolean(document.querySelector(\'[data-word-balloon-line="change:417"][d]\'))'),
    'connect the visible formatting mark to its balloon after scrolling');
  await verify('format-located','format',['415','417'],['change:417']);
  await d.click('[data-word-balloon="change:417"]');await d.observe(rev('417')+locate);
  assert.equal((await d.marks()).selected,'signal plate');
  await balloonChoice(context,d,3,1);
  const done=await state('inline restored');
  assert.equal(done.mode,'inline');assert.equal(done.width,0);assert.deepEqual(done.cards,[]);
  assert.deepEqual(done.lines,base.lines);assert.deepEqual(done.frame,base.frame);
  await verifyReview(context,d,'unchanged after every display choice',all,['0']);
  assert.deepEqual((await d.word()).blocks,d.original.blocks);
  context.passed('UI-L111');
}

export async function checkReviewMarkup(context){
  const d=await start(context,D036,'review-markup'),all=ids(d.original);
  const format=['415','417'],words=all.filter(id=>!format.includes(id));
  const verify=(label,changes,comments=['0'])=>verifyReview(context,d,label,changes,comments);
  const bold=()=>context.evaluate('Array.from(document.querySelectorAll(".office-page p span")).some(s=>s.textContent.includes("signal plate") && +getComputedStyle(s).fontWeight>=600)');
  await verify('all changes',all);
  await markupChoice(d,'插入和删除',true);
  await verify('only formatting',format);
  await context.shot('review-markup-format');
  await markupChoice(d,'批注',true);
  await verify('only formatting without comments',format,[]);
  await markupChoice(d,'批注',false);
  await verify('comments restored independently',format);
  await markupChoice(d,'插入和删除',false);
  await verify('restore text and structure',all);
  await markupChoice(d,'格式设置',true);
  await verify('format marks hidden',words);
  assert.equal(await bold(),true);
  await context.shot('review-markup-text');
  await markupChoice(d,'格式设置',false);
  await verify('format marks restored',all);
  await d.click(action('审阅窗格'));
  await d.click(pane+' [data-change="417"]');
  await d.observe(rev('417')+locate);
  assert.equal((await d.marks()).selected,'signal plate');
  await context.shot('review-markup-location');
  await markupChoice(d,'审阅人');
  await d.click(authorPanel+' input[aria-label="Luis Reed"]');
  const before=await checkedAuthors(context);
  assert.equal(new Map(before).get('Luis Reed'),false);
  await d.close(authorPanel);
  const expect=sorted(d.original.revisions.filter(r=>r.author==='Marta Chen').map(r=>r.id));
  assert.deepEqual(sorted(await verify('Marta Chen only',expect)),expect);
  await d.click(action('修订作者'));
  assert.deepEqual(await checkedAuthors(context),before);
  await context.shot('review-markup-authors');
  await d.click(authorPanel+' input[aria-label="Luis Reed"]');
  await d.close(authorPanel);
  await markupChoice(d,'审阅人');
  assert.equal(new Map(await checkedAuthors(context)).get('Luis Reed'),true);
  await d.close(authorPanel);
  assert.deepEqual(sorted(await verify('authors restored',all)),sorted(all));
  context.passed('UI-L108','UI-L109','UI-L110','UI-L112');
}
export async function checkReviewCommentFilter(context){
  const d=await start(context,D038,'review-comments');
  await d.click(action('批注窗格'));
  await d.click(commentsPane+' button[aria-label=全部]');
  const roots=['7','14','42','90'];
  const read=()=>context.evaluate('Array.from(document.querySelectorAll("[data-word-comment-thread]"),el=>[el.dataset.wordCommentThread,Array.from(el.querySelectorAll("[data-word-comment-reply]"),n=>n.dataset.wordCommentReply)])');
  const before=await read();
  assert.deepEqual(sorted(before.map(([id])=>id)),sorted(roots));
  assert.ok(new Map(before).get('42').includes('43'));
  await verifyReview(context,d,'threads',[],roots);
  await markupChoice(d,'批注',true);
  await verifyReview(context,d,'comment anchors hidden',[],[]);
  assert.deepEqual(await read(),[]);
  await context.shot('review-comments-hidden');
  await markupChoice(d,'批注',false);
  await verifyReview(context,d,'anchors restored',[],roots);
  assert.deepEqual(await read(),before);
  await d.click(current('42'));
  await d.observe('[data-word-comment-leader]');
  await d.step('threads and replies restored',{before,after:await read()});
  await context.shot('review-comments-restored');
  context.passed('UI-L107');
}

export async function checkReviewOptions(context){
  const d=await start(context,D036,'review-options');
  const {valueOf,evaluate,shot}=context;
  const open=async()=>{
    await d.click(action('修订选项'));
    await d.click(menuItem('修订选项…'));
    await d.observe(form+' select[aria-label="修订显示方式"]');
  };
  const read=()=>evaluate('Array.from(document.querySelectorAll(".form-popover form input,.form-popover form select"),n=>n.value)');
  const original=await d.word(),all=ids(original);
  await open();
  const settings=await read();
  assert.equal(settings[1],'markup');
  const mode=form+' select[aria-label="修订显示方式"]';
  await valueOf(mode,'final');await d.close(form);
  await verifyReview(context,d,'cancel display',all,['0']);
  await open();
  assert.deepEqual(await read(),settings);
  await valueOf(mode,'final');await shot('review-options-draft');
  await d.click(submit);
  await d.observe('.document-body[data-word-review-mode="final"]');
  await verifyReview(context,d,'applied final',[],[]);
  const visible=await evaluate('Array.from(document.querySelectorAll(".office-page p[data-paragraph]"),p=>p.textContent).join("|")');
  assert.ok(visible.includes('Midday window 11:45')&&!visible.includes('Dawn window 06:10'));
  await shot('review-options-final');
  await displayMode(context,d,'标记视图','markup');
  await verifyReview(context,d,'reset options',all,['0']);
  assert.deepEqual((await d.word()).blocks.map(p=>p.text),original.blocks.map(p=>p.text));
  context.passed('UI-L101');
}

const dateOf=value=>new Intl.DateTimeFormat('sv-SE',{year:'numeric',month:'2-digit',day:'2-digit'}).format(new Date(value));
export async function checkReviewDates(context){
  const {shot,valueOf,evaluate}=context;
  const d=await start(context,D036,'review-dates');
  const base=d.original,all=ids(base);
  const days=sorted(new Set(base.revisions.map(r=>dateOf(r.date))));
  assert.equal(days.length,1);
  await d.click(action('修订'));await d.count(1);
  const p=base.blocks.find(p=>p.type==='paragraph'&&p.text?.length>6);
  await d.observe(action('修订')+'[aria-pressed="true"]');
  await d.paint();
  await d.clickGlyph(line(p.id),2);
  await context.until(async()=> (await d.cursor())?.id===p.id,'editable caret before the new revision');
  await d.step('tracking on, caret before typing',{tracking:(await d.word()).trackChanges,focus:await evaluate('document.activeElement.className')});
  await d.typing('QA');await d.count(2);
  const next=await d.word(),added=next.revisions.find(r=>!all.includes(r.id));
  assert.equal(added.text,'QA');
  const day=dateOf(added.date);
  assert.notEqual(day,days[0]);
  await d.step('two revision dates',{dates:next.revisions.map(({id,date})=>[id,date,dateOf(date)])});
  await d.back('撤销',1);assert.deepEqual(revisions(await d.word()),revisions(base));
  await d.back('重做',2);assert.deepEqual(revisions(await d.word()),revisions(next));
  await d.click(tab('review'));await d.click(action('审阅窗格'));
  const period=async(from,to,cancel=false)=>{
    await d.click(action('审阅时间'));
    const input=name=>form+' input[aria-label="'+name+'"]';
    await d.observe(input('起始日期'));
    await valueOf(input('起始日期'),from);
    await valueOf(input('结束日期'),to);
    if(cancel)await d.close(form);else await d.click(submit);
  };
  const verify=async(label,expected)=>{
    await d.paint();
    const view=await d.marks(),rows=await evaluate('Array.from(document.querySelectorAll(".word-local-review [data-change]"),el=>el.dataset.change)');
    await d.step(label,{view,rows});
    assert.deepEqual(sorted(view.visible),sorted(expected));assert.deepEqual(sorted(rows),sorted(expected));
    assert.deepEqual(revisions(await d.word()),revisions(next));await d.count(2);
  };
  await period(days[0],days[0]);
  await verify('inclusive original day',all);
  await shot('review-dates-original');
  await period(day,day,true);
  await verify('cancel replacement',all);
  await period(day,day);
  await verify('new day only',[added.id]);
  await shot('review-dates-new');
  await markupChoice(d,'审阅时间');
  await d.click(form+' button[aria-label="清除时间筛选"]');
  await verify('clear both endpoints',ids(next));
  await d.save(/^word\/(?:document|settings)\.xml$/u);
  const saved=await d.word();
  assert.deepEqual(revisions(saved),revisions(next));
  assert.deepEqual(saved.revisions.map(r=>r.date),next.revisions.map(r=>r.date));
  await d.step('reopened with both days',{days:saved.revisions.map(r=>r.date)});
  context.passed('UI-L113');
}

async function resolveScope(context,decision,scope,number){
  const tag='review-'+decision+'-'+scope,accept=decision==='accept',verb=accept?'接受':'拒绝';
  const d=await start(context,D036,tag),base=d.original;
  const all=ids(base),format=['415','417'],text=all.filter(id=>!format.includes(id));
  const single=accept?'411':'410',kept=base.revisions.find(r=>r.id===single).text;
  const selected=scope==='current'?[single]:scope==='formats'?format:scope==='visible'
    ?accept?base.revisions.filter(r=>r.author==='Marta Chen').map(r=>r.id):text:all;
  const verify=async(label,changed)=>{
    await d.paint();
    const current=await d.word(),removed=changed?selected:[];
    const body=current.blocks.map(b=>b.text).join('|');
    const bold=!!current.blocks.find(b=>b.text?.includes('signal plate')).runs.find(r=>r.text.includes('signal plate')).bold;
    const alignment=current.blocks.find(b=>b.text==='Panel status convention').paragraphFormat.alignment;
    const view=await d.marks();
    await d.step(label,{view,remaining:ids(current),body,bold,alignment,comments:notes(current)});
    assert.deepEqual(ids(current),all.filter(id=>!removed.includes(id)));
    assert.deepEqual(notes(current),notes(base));
    assert.equal(bold,accept||!removed.includes('417'));
    assert.equal(alignment,accept||!removed.includes('415')?'right':'left');
    assert.equal(body.includes('Dawn window 06:10'),!accept||!removed.includes('410'));
    assert.equal(body.includes('Midday window 11:45'),accept||!removed.includes('411'));
    if(!changed)assert.deepEqual(revisions(current),revisions(base));
    return view;
  };
  await verify('initial',false);
  if(scope==='current'){
    await d.click(action('审阅窗格'));
    await d.click(pane+' [data-change="'+single+'"]');
    await d.observe(rev(single)+locate);
    assert.equal((await d.marks()).selected,kept);
    await context.shot(tag+'-selected');
    await d.click(action(verb));
  }else{
    if(scope==='visible'&&!accept)await markupChoice(d,'格式设置',true);
    else if(scope!=='formats')await isolateAuthor(d,'Marta Chen');
    const visible=(await d.marks()).visible;
    if(scope==='visible')assert.deepEqual(sorted(visible),sorted(selected));
    if(scope==='all')assert.equal(visible.length,4);
    await d.step('scope before resolution',{visible,selected});
    if(scope==='all'&&accept){
      await d.click(action('修订选项'));
      const item=menuItem('接受对文档所做的所有修订');
      await d.observe(item+':enabled');
      await context.shot(tag+'-shortcut');
      await d.click(item);
      await d.count(1);await verify('menu includes hidden changes',true);
      await d.back('撤销',0);
      await verify('before keyboard',false);
      await d.clickGlyph(line(base.blocks.find(p=>p.type==='paragraph'&&p.text?.length>6).id),2);
      await d.press('&','Digit7',55,modifier);
    }else{
      const select=form+' select[aria-label="处理范围"]';
      await d.click(action(verb+'修订'));await d.observe(select);
      await context.valueOf(select,scope);await d.paint();
      const preview=await context.evaluate('document.querySelector('+JSON.stringify(submit)+')?.textContent');
      assert.equal(preview,'确认'+verb+' · '+selected.length);
      await context.shot(tag+'-scope');
      await d.click(submit);
    }
  }
  await d.count(1);
  const after=await verify('resolved',true);
  if(scope==='current'){
    assert.equal(after.selected,kept);assert.equal(after.collapsed,false);
    assert.ok(!after.all.includes(single));
    const next=all[all.indexOf(single)+1];
    await d.click(action('下一条修订'));
    await d.observe(rev(next)+locate);
    await d.step('next remaining change',await d.marks());
  }
  if(scope==='visible'){
    await markupChoice(d,'显示所有标记');
    const restored=await verify('remaining after removing filters',true);
    assert.deepEqual(sorted(restored.visible),sorted(all.filter(id=>!selected.includes(id))));
  }
  await context.shot(tag+'-after');
  await d.back('撤销',0);await verify('restored changes',false);
  await d.back('重做',1);await verify('replayed',true);
  const saved=await d.save(/^word\/document\.xml$/u);
  const xml=strFromU8(saved[main]);
  for(const id of selected)assert.ok(!new RegExp('<w:(?:ins|del|rPrChange|pPrChange)\\b[^>]*w:id="'+id+'"','u').test(xml));
  await verify('reopened',true);
  context.passed('UI-L'+number);
}
export const checkReviewAcceptCurrent=context=>resolveScope(context,'accept','current',115);
export const checkReviewAcceptFormats=context=>resolveScope(context,'accept','formats',116);
export const checkReviewAcceptVisible=context=>resolveScope(context,'accept','visible',117);
export const checkReviewAcceptAll=context=>resolveScope(context,'accept','all',118);
export const checkReviewRejectCurrent=context=>resolveScope(context,'reject','current',119);
export const checkReviewRejectFormats=context=>resolveScope(context,'reject','formats',120);
export const checkReviewRejectVisible=context=>resolveScope(context,'reject','visible',121);
export const checkReviewRejectAll=context=>resolveScope(context,'reject','all',122);

export const reviewProofing=['docx-64-cedar-well-proofreading.docx'];
async function proofingSelection(context,language){
  const tag=language?'review-language':'review-spelling';
  const d=await start(context,reviewProofing[0],tag);
  const {until,evaluate,shot,valueOf}=context;
  const p=d.original.blocks[1],node=line(p.id),typo='speling';
  const last=p.text.lastIndexOf(typo);
  assert.equal(p.text.indexOf(typo),0);assert.ok(last>0);
  const corrected=p.text.slice(0,last)+'spelling'+p.text.slice(last+typo.length);
  const view=async(label,changed)=>{
    const w=await d.word(),target=w.blocks[1],french=w.blocks[3];
    const spans=block=>block.runs.map(r=>({text:r.text,language:r.language,bold:r.bold,color:r.color}));
    await d.step(label,{runs:spans(target),french:spans(french)});
    assert.equal(target.text,changed&&!language?corrected:p.text);
    const [first,...rest]=target.runs;
    assert.equal(first.text,typo);
    assert.equal(first.language,changed&&language?'fr-CA':'en-US');
    assert.equal(first.bold,true);
    assert.deepEqual(first.color,p.runs[0].color);
    assert.ok(rest.every(r=>r.language==='en-US'&&!r.bold));
    assert.deepEqual(spans(french),spans(d.original.blocks[3]));
    assert.equal(french.runs[0].language,'fr-CA');
  };
  const marks=async(label)=>{
    const errors=await until(()=>evaluate('('+function(selector){
      const owner=document.querySelector(selector);
      const errors=[...CSS.highlights.get('word-spelling-error')??[]].filter(r=>owner?.contains(r.startContainer)&&r.toString()==='speling');
      if(errors.length!==2)return;
      return errors.map(r=>({word:r.toString(),lang:r.startContainer.parentElement.closest('[lang]')?.lang,
        width:r.getBoundingClientRect().width,style:getComputedStyle(r.startContainer.parentElement,'::highlight(word-spelling-error)').textDecorationStyle}));
    }+')('+JSON.stringify(node)+')'),'two marked misspellings in the target paragraph');
    await d.step(label,{errors});
    assert.ok(errors.every(r=>r.width>0&&r.style==='wavy'));
    return errors;
  };
  const localeField=form+' input[aria-label="语言标签"]';
  const inspect=async(index,end,locale,label)=>{
    const block=d.original.blocks[index],paragraph=line(block.id);
    assert.equal(await d.select(paragraph,paragraph,0,end),block.text.slice(0,end));
    await context.nativeTool('设置拼写检查语言…');await d.observe(localeField);
    const value=await evaluate('document.querySelector('+JSON.stringify(localeField)+').value');
    await d.step(label,{text:block.text.slice(0,end),locale:value});
    assert.equal(value,locale);
    await shot(tag+'-'+label);await d.close(form);
  };
  await view('before',false);
  if(language){
    const initial=await marks('initial errors');
    assert.deepEqual(initial.map(r=>r.lang),['en-US','en-US']);
    if(context.nativeTool)await inspect(3,9,'fr-CA','french');
    const choose=async(cancel)=>{
      assert.equal(await d.select(node,node,0,typo.length),typo);
      if(context.nativeTool)await context.nativeTool('设置拼写检查语言…');
      else await d.click(action('设置拼写检查语言'));
      const input=localeField;
      await d.observe(input);
      assert.equal(await evaluate('document.querySelector('+JSON.stringify(input)+').value'),'en-US');
      await valueOf(input,'fr-CA');
      await shot(tag+(cancel?'-cancel':'-apply'));
      if(cancel)await d.close(form);else await d.click(submit);
    };
    await choose(true);await d.count(0);await view('cancel',false);
    assert.deepEqual((await marks('after cancellation')).map(r=>r.lang),['en-US','en-US']);
    await choose(false);
  }else{
    const dialog='.word-spelling-dialog';
    const at=offset=>until(()=>evaluate('(()=>{const m=document.querySelector(".word-spelling-dialog mark");return m?.textContent==="speling"&&m.previousSibling?.textContent.length==='+offset+'})()'),'misspelling at '+offset);
    await d.clickGlyph(line(d.original.blocks[2].id),3);
    await d.press('F7','F7',118);
    await at(0);await shot(tag+'-f7');await d.close(dialog);
    if(context.nativeTool){
      const dictionary=await evaluate('window.mokrew.checkSpelling(["speling","spelling"],"en-US")');
      await d.step('native dictionary',{dictionary});
      assert.ok(dictionary.some(entry=>entry.word==='speling'&&entry.suggestions.includes('spelling')));
      assert.ok(!dictionary.some(entry=>entry.word==='spelling'));
      await context.nativeTool('拼写检查…');
    }else await d.click(action('拼写检查'));
    await at(0);await shot(tag+'-first');
    await d.click(dialog+' button[aria-label="忽略"]');
    await at(last);await d.count(0);
    const options=dialog+' select[aria-label="更改建议"]';
    await valueOf(options,'spelling');
    assert.equal(await evaluate('document.querySelector(".word-spelling-dialog input").value'),'spelling');
    await d.step('skip first occurrence, select replacement for second',{offset:last});
    await shot(tag+'-suggestion');
    await d.click(dialog+' button[aria-label="更改"]');
  }
  await d.count(1);await view('changed',true);
  if(context.nativeTool){
    if(language)await inspect(1,typo.length,'fr-CA','language-again');
    else{
      const selected=await evaluate('getSelection().toString()');
      await d.step('corrected selection',{selected});
      assert.equal(selected,'spelling');
    }
  }
  if(language)assert.deepEqual((await marks('errors after changing one language')).map(r=>r.lang),['fr-CA','en-US']);
  await d.back('撤销',0);await view('undone',false);
  await d.back('重做',1);await view('redone',true);
  const archive=await d.save(/^word\/document\.xml$/u);
  const xml=strFromU8(archive[main]);
  assert.match(xml,/<w:color w:val="0E628B"\/>[\s\S]*?<w:t(?:\s[^>]*)?>speling<\/w:t>/u);
  await view('reopened',true);
  context.passed(language?'UI-L099':'UI-L098');
}
export const checkReviewLanguage=context=>proofingSelection(context,true);
export const checkReviewSpelling=context=>proofingSelection(context,false);

export async function checkReviewPaneLayout(context){
  const batch=!!context.batchLayout,changeId=batch?'613':'411';
  const {call,shot,evaluate,until}=context,d=await start(context,batch?D037:D036,'review-layout');
  const change=async label=>{
    await d.click(action('审阅窗格选项'));
    await d.click(menuItem(label));
  };
  const measure=()=>evaluate('('+function(){
    const box=s=>{
      const el=document.querySelector(s);
      if(!el)return;
      const {x,y,width,height,right,bottom}=el.getBoundingClientRect();
      return {x,y,width,height,right,bottom};
    };
    return {pane:box('.word-local-review'),body:box('.document-body'),page:box('.document-body .office-page'),
      target:box('[data-word-revision-located]'),selection:getSelection().toString(),
      rows:[...document.querySelectorAll('.word-local-review [data-change]')].map(e=>e.dataset.change)};
  }+')()');
  const initial=await measure();
  await change('垂直审阅窗格');
  await d.observe(pane+'[data-orientation=vertical]');
  await d.click(pane+' [data-change="'+changeId+'"]');
  await d.observe(rev(changeId)+locate);
  const before=await measure();
  assert.ok(before.body.width<initial.body.width);
  assert.equal(before.selection,batch?'the early pressure check':'Midday window 11:45');
  if(batch)assert.deepEqual(before.rows,['610','611','612','613','614','621','632']);
  await d.step('vertical and selected',before);await shot('review-layout-vertical');
  await change('水平审阅窗格');await d.observe(pane+'[data-orientation=horizontal]');
  const horizontal=await measure();
  assert.ok(horizontal.body.height<initial.body.height);
  assert.equal(horizontal.selection,before.selection);
  const {right,bottom,height}=horizontal.pane;
  const point={x:right-4,y:bottom-4};
  await call('Input.dispatchMouseEvent',{type:'mousePressed',button:'left',buttons:1,clickCount:1,...point});
  for(let dy=4;dy<=56;dy+=4)await call('Input.dispatchMouseEvent',{type:'mouseMoved',button:'left',buttons:1,...point,y:point.y+dy});
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',button:'left',clickCount:1,...point,y:point.y+56});
  await d.paint();
  const resized=await measure();
  await d.step('horizontal resize',{horizontal,resized});
  assert.ok(resized.pane.height>=height+30);
  assert.equal(resized.selection,before.selection);
  assert.deepEqual(resized.rows,before.rows);
  await shot('review-layout-resized');
  await change('关闭审阅窗格');
  await until(()=>evaluate('!document.querySelector(".word-local-review")'),'review pane closed');
  const restored=await measure();
  await d.step('closed and selection retained',restored);
  assert.equal(restored.selection,before.selection);
  assert.deepEqual(restored.body,initial.body);
  assert.ok(restored.target.y>=restored.body.y&&restored.target.bottom<=restored.body.bottom);
  assert.equal(restored.page.width,initial.page.width);
  await d.count(0);assert.equal((await d.status()).dirty,false);
  await shot('review-layout-restored');
  assert.deepEqual(restored.rows,[]);
  context.passed(batch?'UI-T251':'UI-L114');
}
export const checkBatchLayout=c=>checkReviewPaneLayout({...c,batchLayout:true});
