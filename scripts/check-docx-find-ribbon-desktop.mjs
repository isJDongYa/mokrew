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
import {open,book,action,ribbon,page,q} from './check-docx-story-paper-desktop.mjs';

export {book};
export const cedar=['docx-50-cedar-well-find-replace.docx'];
export const guard=['docx-54-editable-ranges.docx'];
const panel='dialog.word-advanced-find[open]';
const button=label=>panel+' button[aria-label="'+label+'"]';
const menu=label=>'[role=menuitem][aria-label="'+label+'"]';
const sig=w=>w.blocks.map(b=>[b.text,b.styleId,b.runs?.map(r=>[r.text,r.bold,r.color,r.fontFamily,r.fontSize])]);
const text=w=>w.blocks.map(b=>b.text);
async function session(ctx,files,key){
  const {evaluate,until,shot}=ctx;
  const life=await open(ctx,files[0],key);
  const {d,click,idle,word,round,save,log}=life;
  const info=()=>evaluate(`(()=>{
    const n=document.querySelector('.word-find-status');
    return {total:+n.dataset.wordFindCount,available:+n.dataset.wordReplaceableCount,status:n.textContent,
      highlights:CSS.highlights.get('echo-word-find-all')?.size??0,results:[...document.querySelectorAll('.word-find-hit')].map(b=>b.dataset.wordFindResult)};
  })()`);
  const set=async(label,value)=>{
    const selector=panel+' [aria-label="'+label+'"]';
    await d.observe(selector);
    await evaluate(`(()=>{
      const n=document.querySelector(${q(selector)});
      n.value=${q(value)};
      n.dispatchEvent(new Event(${q(label==='特殊格式'?'change':'input')},{bubbles:true}));
    })()`);
    return info();
  };
  const preview=async(query,to,compact=false)=>{
    if(compact){
      await d.command('查找替换选项');
      await click(menu('替换'));
      await click(panel+' details:first-of-type summary');
    }else await d.command('替换文字');
    await set('查找范围','selection');
    await set('查找内容',query);
    await set('替换为',to);
    await click(button('预览替换范围'));
    await until(async()=>{const s=await info();return s.total>0 && s.highlights===s.total},'highlight each match on paper');
    const data=await info();
    assert.match(data.status,/当前选区/u);
    assert.equal(data.highlights,data.total);
    log('preview',data);await shot(key+(compact?'-compact-preview':'-preview'));
    return data;
  };
  const replace=async(n,skip=0,all=true)=>{
    const before=await d.word();
    await life.edit(()=>click(button(all?'全部替换':'替换所选')));
    await until(async()=>(await info()).status.includes('已替换 '+n+'，跳过 '+skip+'，失败 0'),'replacement report');
    const after=await d.word();
    log('replace',{...await info(),changes:after.blocks.flatMap((b,i)=>b.text===before.blocks[i]?.text?[]:[[i,b.text]])});
    await shot(key+(all?'-result':'-single-result'));
    await click(button('关闭'));
    await until(()=>evaluate('!document.querySelector(".word-find-outline")&&!CSS.highlights.has("echo-word-find-all")'),'search cleared');
    await round(async stage=>{
      assert.deepEqual(sig(await d.word()),sig(stage==='undo'?before:after));
      log(stage,{history:(await d.status()).cursor,sameFormatting:true});
    });
    return after;
  };
  const reopen=async after=>{
    const {b}=await save();
    assert.deepEqual(sig(await d.word()),sig(after));
    await shot(key+'-reopen');
    return strFromU8(b['word/document.xml']);
  };
  return {...life,info,set,preview,replace,reopen};
}

export const searchStory=['docx-90-spillway-separate-stories.docx'];
export const searchReview=['docx-05-tracked-changes-comments.docx'];
const setParagraph=(paragraphId,text)=>({kind:'word.setParagraph',paragraphId,runs:[{text}]});
export async function findStories(ctx){
  const life=await session(ctx,searchStory,'find-stories');
  const {d,click,log,word,set,info,test,edit,round,save}=life;
  const body=word.blocks[4].id,section=word.sections[0].id;
  const stories=(await test.read({scope:'stories'})).items;
  const drawingId=stories.find(s=>s.kind==='text-box').frames[0].drawingId;
  await edit(()=>test.edit({kind:'word.insertTable',afterParagraphId:word.blocks[0].id,rows:2,columns:2}));
  const cell=(await d.word()).blocks[1].rows[0].cells[0];
  const intro='X😀 Cafe\u0301 CAFÉ Ｃａｆé';
  await edit(()=>test.edit({kind:'document.batch',commands:[
    setParagraph(body,intro),setParagraph(cell.blocks[0].id,'Café'),
    {kind:'word.setHeaderFooter',sectionId:section,story:'header',type:'default',text:'Header café',alignment:'left'},
    {kind:'word.setTextBoxText',drawingId,text:'Box café'},
  ]}));
  const search=async params=>(await test.read({scope:'search',query:'Café',...params})).items;
  const all=await search({storyId:'*'}),width=await search({exactWidth:false}),exact=await search({matchCase:true});
  log('story hits',{all,width,exact});
  assert.equal(all.length,5);
  assert.deepEqual(all.filter(h=>!h.replacementCandidate).map(h=>h.storyKind).sort(),['header','text-box']);
  assert.equal(width.length,4);assert.equal(exact.length,2);
  assert.equal(exact.find(h=>h.cellId)?.cellId,cell.id);
  const first=exact.find(h=>!h.cellId);
  assert.deepEqual([first.startOffset,first.endOffset,first.expectedText],[4,9,'Cafe\u0301']);
  for(const h of all){
    const para=await test.read({scope:'paragraph',storyId:h.storyId,id:h.paragraphId});
    assert.equal(para.text.slice(h.startOffset,h.endOffset),h.expectedText);
  }
  await d.clickGlyph(d.line(body.slice(-8)),0);
  await d.command('替换文字');await set('查找内容','Café');await set('替换为','Harbor');
  const preview=async(label,count)=>{
    await click(button('预览替换范围'));
    const state=await info();log(label,state);
    assert.equal(state.total,count);assert.equal(state.available,count);
    assert.equal(state.highlights,count);
  };
  await preview('folded',4);
  await click(panel+' [aria-label="区分全半角"]');await preview('width',3);
  await click(panel+' [aria-label="区分大小写"]');await preview('case and width',2);
  await ctx.shot('find-stories-both');
  await edit(()=>click(button('全部替换')));await click(button('关闭'));
  const verify=async stage=>{
    const changed=stage!=='undo';
    const bodyText=(await test.read({scope:'paragraph',id:body})).text;
    const matches=await search({storyId:'*',exactWidth:false});
    log(stage,{bodyText,matches});
    assert.equal(bodyText,changed?'X😀 Harbor CAFÉ Ｃａｆé':intro);
    assert.equal(matches.length,changed?4:6);
    assert.equal((await search({query:'Harbor'})).filter(h=>h.cellId===cell.id).length,Number(changed));
    assert.deepEqual(matches.filter(h=>h.storyKind!=='body').map(h=>h.storyKind).sort(),['header','text-box']);
  };
  await verify('replace');await round(verify);await save();await verify('reopen');
  await ctx.shot('find-stories-saved');
  ctx.passed('ED-05-story');
}

export async function findReview(ctx){
  const {test,edit,log,d,round,save}=await open(ctx,searchReview[0],'find-review');
  const search=async(reviewMode,query)=>(await test.read({scope:'search',query,reviewMode})).items;
  const verify=async stage=>{
    const updated=stage!=='source'&&stage!=='undo';
    const original=await search('original','未复核'),final=await search('final','复核通过');
    const merged=await search('markup','未复核复核通过');
    const accepted=await search('original','复核通过');
    log(stage,{original,final,merged,accepted});
    assert.equal(original.length,1);assert.equal(final.length,1);
    assert.equal(merged.length,1);assert.equal(accepted.length,Number(updated));
    assert.ok([...original,...final,...merged].every(h=>!h.replacementCandidate));
    assert.ok([...original,...final].every(h=>h.restriction==='review-view'));
    assert.equal((await search('final','未复核')).length,0);
    const depth=(await d.status()).cursor;
    await assert.rejects(test.edit({kind:'word.replaceFoundRanges',ranges:final,replacement:'discard'}));
    assert.equal((await d.status()).cursor,depth);
  };
  await verify('source');await ctx.shot('find-review-markup');
  await edit(()=>test.edit({kind:'word.resolveRevision',revisionId:'11',resolution:'accept'}));
  await verify('accept');await round(verify);await save();await verify('reopen');
  await ctx.shot('find-review-saved');
  ctx.passed('ED-05-review');
}

export async function findScope(ctx){
  const {d,click,log,preview,replace,reopen,word,set,info}=await session(ctx,cedar,'find-scope');
  const a=d.line('00005002'),b=d.line('00005003');
  await d.clickGlyph(a,1);
  await d.command('高级查找');
  await click(panel+' summary');
  await set('查找内容','');
  await set('特殊格式','^p');
  const yes=await set('查找字体','Georgia');
  assert.equal(yes.total,2);
  assert.deepEqual(yes.results,[' ¶ ',' ¶ ']);
  assert.match(yes.status,/Georgia.*段落标记/);
  await click(panel+' .word-find-hit');
  assert.deepEqual(await ctx.evaluate('(()=>{const s=getSelection(),id=n=>n.parentElement.closest("p").dataset.paragraph;return [id(s.anchorNode),id(s.focusNode)]})()'),word.blocks.slice(3,5).map(b=>b.id));
  await ctx.shot('find-georgia-break');
  const none=await set('查找字体','Missing Family 1107');
  assert.match(none.status,/未找到匹配项/);
  await click(button('清除格式'));
  const cleared=await info();
  assert.equal(cleared.total,word.blocks.length-1);
  assert.doesNotMatch(cleared.status,/字体/);
  log('format',{yes,none,cleared});
  await click(button('关闭'));
  await d.select(a,b,0,word.blocks[2].text.length);
  const hits=await preview('Valve','Pump');
  assert.deepEqual([hits.total,hits.available],[6,6]);
  const after=await replace(6);
  assert.deepEqual(text(after),text(word).map((s,i)=>i===1||i===2?s.replace(/valve/giu,'Pump'):s));
  assert.deepEqual(after.blocks[3].runs,word.blocks[3].runs);
  assert.equal((await reopen(after)).match(/Pump/gu)?.length,6);
  ctx.passed('UI-T111');
}
export async function findGuard(ctx){
  const {d,click,idle,preview,replace,reopen,word}=await session(ctx,guard,'find-guard');
  const p=word.blocks.find(b=>b.text?.startsWith('Protected text.'));
  const a=d.line(p.id.slice(-8));
  await d.select(a,a,p.text.indexOf('Flow'),p.text.indexOf('. Locked'));
  await click(ribbon+' [role=tab][aria-label="审阅"]');
  await click(action('允许编辑选区'));
  await ctx.until(async()=>(await d.word()).editableRanges?.length,'allow editing');
  await click(action('设置保护'));
  await d.observe('.form-popover select');
  await ctx.evaluate('Promise.allSettled(document.querySelector(".form-popover").getAnimations().map(a=>a.finished))');
  await click('.form-popover button[type=submit]');
  await ctx.until(async()=>(await d.word()).settings.documentProtection?.enforcement,'protected');
  await ctx.until(()=>ctx.evaluate('!document.querySelector(".backdrop")'),'close protection');
  await idle();
  await d.select(a,a,0,p.text.length);
  const hits=await preview('e','E2');
  const n=p.text.match(/e/giu).length;
  assert.deepEqual([hits.total,hits.available],[n,1]);
  const after=await replace(1,n-1);
  assert.deepEqual(text(after),text(word).map(s=>s===p.text?s.replace('setting','sE2tting'):s));
  const xml=await reopen(after);
  assert.match(xml,/w:permStart/);assert.match(xml,/w:permEnd/);
  ctx.passed('UI-T113-guard');
}
export async function findRun(ctx){
  const {d,click,idle,log,preview,replace,reopen,word}=await session(ctx,book,'find-run');
  const query='交接  接班';
  const indices=word.blocks.flatMap((b,i)=>b.text?.includes(query)?[i]:[]);
  const from=d.line(word.blocks[indices[0]].id.slice(-8)),to=d.line(word.blocks[indices[2]].id.slice(-8));
  const select=async()=>{await d.select(from,to,2,8);await idle()};
  await select();
  const hits=await preview(query,'交班',true);
  assert.equal(hits.total,3);
  await click(panel+' .word-find-hit:nth-child(2)');
  assert.equal(await ctx.evaluate('getSelection().toString()'),query);
  const once=await replace(1,0,false);
  const change=i=>word.blocks[i].text.replace(query,'交班');
  assert.deepEqual(text(once),text(word).map((s,i)=>i===indices[1]?change(i):s));
  await d.history('撤销');
  await ctx.until(async()=>(await d.status()).cursor===0,'undo single');
  await d.expect(d.line(word.blocks[indices[1]].id.slice(-8)),word.blocks[indices[1]].text);
  await idle();
  await select();
  const all=await preview(query,'交班');
  assert.equal(all.total,3);
  const after=await replace(3);
  assert.deepEqual(text(after),text(word).map((s,i)=>indices.slice(0,3).includes(i)?change(i):s));
  for(const i of indices.slice(0,3)){
    const runs=after.blocks[i].runs;
    assert.equal(runs[0].bold,true);
    assert.ok(!runs.at(-1).bold);
  }
  log('runs',{indices,sample:sig(after)[indices[0]]});
  await reopen(after);
  ctx.passed('UI-H081');
}

export const sections=['docx-02-mixed-sections.docx'];
export const notes=['docx-12-footnotes-across-pages.docx'];
export const marks=['docx-16-character-formatting.docx'];
export const comments=['docx-27-spillway-relay-comment-threads.docx'];
async function go(ctx,files,kind,first='1'){
  const {evaluate,shot,until}=ctx;
  const {d,word,click,idle,log}=await open(ctx,files[0],'goto-'+kind);
  const start=word.blocks.find(b=>b.type==='paragraph'&&b.text);
  await d.clickGlyph(d.line(start.id.slice(-8)),1);
  await click(action('查找替换选项'));
  await click(menu('定位'));
  const go=panel+' .word-find-goto:not([hidden])';
  await d.observe(go);
  const target=async k=>evaluate(`(()=>{
    const n=document.querySelector('.word-find-goto select');n.value=${q(k)};n.dispatchEvent(new Event('change',{bubbles:true}));
    return n.value;
  })()`);
  const position=()=>evaluate(`(()=>{
    const s=getSelection(),n=s.focusNode,p=(n?.parentElement?.closest('p[data-paragraph]')??n?.closest?.('p[data-paragraph]'));
    if(!p)return null;
    const r=new Range();r.selectNodeContents(p);r.setEnd(n,s.focusOffset);
    const v=p.closest('.document-body').getBoundingClientRect(),b=p.getBoundingClientRect();
    return {id:p.dataset.paragraph,offset:r.toString().length,page:+p.closest('[data-document-page]').dataset.documentPage,
      visible:v.top<b.bottom&&b.top<v.bottom,collapsed:s.isCollapsed};
  })()`);
  async function route(kind,value,missing=false){
    assert.equal(await target(kind),kind);
    await evaluate(`(()=>{
      const n=document.querySelector('.word-find-goto input');
      n.value=${q(value)};n.dispatchEvent(new Event('input',{bubbles:true}));
    })()`);
    await click(go+' button[type=submit]');
    const message=await evaluate('document.querySelector(".word-find-goto output").textContent');
    await idle();
    log(value,{kind,message,selection:await position()});
    if(missing)assert.match(message,/找不到该位置/u);
    else assert.match(message,/^P[0-9]+ · /u);
    return message;
  }
  const sequence=async(k,f)=>{
    const a=await route(k,f);
    const b=await route(k,'+1');
    assert.notEqual(a,b);
    const c=await route(k,'−1');
    assert.equal(c,a);
    await shot('goto-'+k+'-valid');
    await route(k,'999999',true);
    await shot('goto-'+k+'-boundary');
    return {a,b};
  };
  if(kind==='page')await sequence('line','2');
  const {a,b}=await sequence(kind,first);
  await click(button('关闭'));
  await until(()=>evaluate('!document.querySelector(".word-find-goto")'),'close locator');
  await idle();
  const p=await position();
  log('close',{p,a,b});
  assert.ok(p?.collapsed&&p.visible,JSON.stringify(p));
  assert.equal(p.page,parseInt(a.slice(1),10));
  if(kind==='bookmark')assert.equal(p.id,word.bookmarks[0].startParagraphId);
  if(kind==='section')assert.equal(p.id,word.blocks[word.sections[0].startBlockIndex].id);
  if(kind==='page')assert.equal(p.page,2);
  assert.equal((await d.status()).cursor,0);assert.deepEqual(sig(await d.word()),sig(word));
  await shot('goto-'+kind+'-close');
  ctx.passed(kind==='page'?'UI-H082':'UI-T114-'+kind);
}
export const gotoPage=ctx=>go(ctx,book,'page','2');
export const gotoSection=ctx=>go(ctx,sections,'section');
export const gotoNote=ctx=>go(ctx,notes,'footnote');
export const gotoMark=ctx=>go(ctx,marks,'bookmark','CalibrationProcedure');
export const gotoComment=ctx=>go(ctx,comments,'comment');

import {clickWordRibbon} from './docx-ribbon-controls.mjs';
export const frames=['docx-71-spillway-textbox-dispatch.docx'];
const image='.document-body [data-word-picture="1"]';
const table='.document-body table[data-word-table]';
const docSelector='.document-body ';
async function scope(ctx,files,key){
  const life=await open(ctx,files[0],key);
  const {evaluate,shot,call,until}=ctx;
  const {click,d,idle,log}=life;
  const read=()=>evaluate(`(()=>{
    const s=getSelection(),root=document.querySelector('.document-body');
    const p=n=>(n instanceof Element?n:n?.parentElement)?.closest('[data-paragraph]')?.dataset.paragraph;
    return {first:p(s.anchorNode),last:p(s.focusNode),length:s.toString().length,text:s.toString().slice(0,240),
      count:document.querySelector('.word-count-status')?.textContent,collapsed:s.isCollapsed,
      mode:root.dataset.wordObjectBox,active:document.activeElement.className,
      ghost:!!document.querySelector('.word-group-box-preview'),
      matches:[...(CSS.highlights.get('word-copy-selection')??[])].map(range=>range.toString()),
      cells:[...root.querySelectorAll('[data-word-cell-selected]')].map(n=>n.textContent),
      picture:root.querySelector('[data-word-picture][data-selected]')?.dataset.wordPicture,
      pane:document.querySelector('[data-word-object-active="true"]')?.dataset.wordObject,
      names:[...document.querySelectorAll('.word-object-name')].map(n=>n.ariaLabel)};
  })()`);
  const stage=async name=>{await idle();const state=await read();log(name,state);await shot(key+'-'+name);return state};
  const home=async(label='选择')=>{
    await click(ribbon+' [data-office-tab="home"]');
    await clickWordRibbon(ctx,'button[aria-label="'+label+'"]');
    await d.observe(menu('选择窗格'));
    const names=await evaluate(`Array.from(document.querySelector('[role=menuitem][aria-label=选择窗格]').closest('[role=menu]').querySelectorAll('[role=menuitem]'),n=>n.ariaLabel)`);
    if(label==='选择'){
      const required=['全选','选择对象','虚框选择表格','选择格式相似的文本','选择窗格'];
      assert.deepEqual(names.filter(n=>required.includes(n)),required);
    }
    log('menu',{label,names});
  };
  const choose=async(label,group)=>{await home(group);await click(menu(label))};
  const escape=async()=>{await d.press('Escape','Escape',27);await idle()};
  const all=async()=>{await d.press('a','KeyA',65,await evaluate('navigator.platform.startsWith("Mac")')?4:2);await idle()};
  const scroll=async selector=>{await d.observe(selector);await evaluate('document.querySelector('+q(selector)+').scrollIntoView({block:"center",inline:"nearest",behavior:"instant"})');await idle()};
  const drag=async(a,b,abort=false)=>{
    const mouse=(type,pt,buttons)=>call('Input.dispatchMouseEvent',{type,...pt,button:'left',buttons,clickCount:1});
    await mouse('mouseMoved',a,0);await mouse('mousePressed',a,1);
    for(let i=1;i<=5;i++)await mouse('mouseMoved',{x:a.x+(b.x-a.x)*i/5,y:a.y+(b.y-a.y)*i/5},1);
    await d.observe('.word-group-box-preview');
    await stage(abort?'cancel-drag':'drag');
    if(abort)await escape();
    await mouse('mouseReleased',b,0);
    await idle();
  };
  const done=async id=>{
    assert.equal((await d.status()).cursor,0);assert.deepEqual(sig(await d.word()),sig(life.word));ctx.passed(id);
  };
  return {...life,read,stage,home,choose,escape,all,scroll,drag,done};
}
export async function scopeSelect(ctx){
  const {d,choose,all,escape,stage,done,word}=await scope(ctx,book,'scope-select');
  const body=d.line('E0000001');
  await d.clickGlyph(body,3);await choose('全选');
  const full=await stage('body');
  assert.ok(full.text.startsWith(word.blocks[0].text));assert.equal(full.last,word.blocks.at(-1).id);
  assert.equal(full.count,'字数 1079/1079');
  await escape();const caret=await stage('escape');
  assert.ok(caret.collapsed&&caret.last);
  await d.clickGlyph(table+' [data-word-cell] p',2);
  await choose('全选');
  const cells=await stage('table');
  assert.ok(cells.cells.includes('记录编号')&&cells.cells.includes('结案归档')&&cells.cells.includes('21.91'));
  assert.equal(cells.count,'字数 80/1079');
  await all();const upgraded=await stage('all');
  assert.equal(upgraded.first,full.first);assert.equal(upgraded.last,full.last);assert.equal(upgraded.count,full.count);
  await escape();await d.clickGlyph(table+' [data-word-cell] p',1);await all();
  assert.deepEqual((await stage('key-table')).cells,cells.cells);
  await escape();const restored=await stage('table-exit');
  assert.ok(restored.collapsed&&restored.last&&!restored.cells.length);
  await done('UI-H083');
}
export async function scopeFrame(ctx){
  const {d,choose,all,stage,done}=await scope(ctx,frames,'scope-frame');
  const line='.document-body .word-text-box[data-word-text-box="71"] .word-text-box-paragraph';
  await d.clickGlyph(line,2);
  await choose('全选');
  const a=await stage('story');
  assert.match(a.text,/Valve clearance.*Archive prior.*Record the approval date/su);
  assert.doesNotMatch(a.text,/Visitor|hand[o ]ver/iu);
  await all();const b=await stage('again');assert.equal(b.text,a.text);
  await done('UI-T115-linked');
}
export async function scopeMatch(ctx){
  const {d,choose,stage,done,escape,word}=await scope(ctx,book,'scope-match');
  const matched=async id=>{
    const a=d.line(id);await d.clickGlyph(a,1);await d.select(a,a,0,4);await choose('选择格式相似的文本');
    const s=await stage(id);
    await escape();const e=await stage(id+'-exit');
    assert.ok(e.collapsed&&!e.matches.length);
    return [s.text,...s.matches];
  };
  const headings=await matched('E0000003');
  for(const p of word.blocks.filter(b=>b.styleId==='Heading1'))assert.ok(headings.includes(p.text));
  assert.ok(!headings.includes('设备交接  '));
  const bold=await matched('E0000004');
  assert.ok(bold.some(t=>t==='交接备注  '||t==='数据核对  '));
  assert.ok(!bold.includes('数据核对'));
  await done('UI-H086');
}
export async function scopePicture(ctx){
  const {d,choose,read,stage,scroll,drag,escape,done}=await scope(ctx,book,'scope-picture');
  const begin=async()=>{
    await choose('选择对象');await scroll(image);
    assert.equal((await read()).mode,'objects');
    return ctx.evaluate(`(()=>{const b=document.querySelector(${q(image)}).getBoundingClientRect();
      return [{x:b.left-8,y:b.top-8},{x:b.right+8,y:b.bottom+8}]})()`);
  };
  const [a,b]=await begin();await drag(a,b,true);
  const canceled=await stage('escape');assert.ok(!canceled.mode&&!canceled.ghost&&!canceled.picture);
  const pair=await begin();await drag(...pair);
  const active=await stage('selected');
  assert.equal(active.picture,'1');assert.ok(!active.mode&&!active.ghost&&!active.length);
  await d.clickGlyph(d.line('E0000001'),2);
  const body=await stage('body');assert.ok(!body.picture&&!body.mode&&!body.ghost);
  await done('UI-H084');
}
export async function scopeTable(ctx){
  const {d,choose,stage,read,scroll,drag,done}=await scope(ctx,book,'scope-table');
  const begin=async()=>{
    await choose('虚框选择表格');await scroll(table);
    assert.equal((await read()).mode,'cells');
    return ctx.evaluate(`(()=>{
      const point=label=>{const c=[...document.querySelectorAll('[data-word-cell]')].find(n=>n.textContent===label);
        const r=c.getBoundingClientRect();return {x:r.x+r.width*.5,y:r.y+r.height*.5}};
      return [point('同批数据联合复核'),point('21.26')];
    })()`);
  };
  const [a,b]=await begin();await drag(a,b,true);
  const exit=await stage('escape');assert.ok(!exit.mode&&!exit.ghost&&!exit.cells.length);
  const pair=await begin();await drag(...pair);
  const s=await stage('merged');assert.ok(!s.mode&&!s.ghost&&!s.length);
  assert.deepEqual(s.cells,['21.26','巡检路线','同批数据联合复核']);
  await d.clickGlyph(d.line('E0000001'),2);
  const body=await stage('body');assert.ok(!body.cells.length&&!body.mode&&!body.ghost);
  await done('UI-H085');
}
export async function scopePane(ctx){
  const {choose,stage,click,done,d}=await scope(ctx,book,'scope-pane');
  let names;
  for(const group of ['选择','排列']){
    await choose('选择窗格',group);
    const pane=await stage(group+'-open');
    if(names)assert.deepEqual(pane.names,names);
    names=pane.names;assert.equal(names.length,1);
    await click('[data-word-object="1"] .word-object-name');
    const active=await stage(group+'-locate');
    assert.equal(active.picture,'1');assert.equal(active.pane,'1');
    await click('.office-properties button[aria-label="关闭窗格"]');
    const closed=await stage(group+'-close');assert.ok(!closed.pane&&!closed.picture);
    await d.clickGlyph(d.line('E0000001'),3);
  }
  await done('UI-H087+H109');
}
