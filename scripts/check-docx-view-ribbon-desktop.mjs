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
// DOCX view changes are transient. Check the actual editable surface and the
// original file, and exercise the normal history for outline mutations.
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {open,book,mixed,ribbon,action,q,sha} from './check-docx-story-paper-desktop.mjs';
import {clickWordRibbon} from './docx-ribbon-controls.mjs';
export {book,mixed};
export const longBook=['docx-08-long-document-breaks.docx'];
export const ruler=['docx-11-section-caret.docx'];
export const facing=['docx-13-facing-zoom-and-labels.docx'];
export const nav=[...book,'docx-51-heading-contents.docx'];
const tab=id=>ribbon+' [data-office-tab="'+id+'"]';
const button=title=>'button[aria-label="'+title+'"]';
const item=title=>'.menu [role^=menuitem][aria-label="'+title+'"]';
const page='.office-center>.document-body .office-page',body='.office-center>.document-body';
const query=selector=>'document.querySelector('+q(selector)+')';
const paragraph=id=>page+' p[data-paragraph="'+id+'"]';
const line=i=>paragraph('word:para:E'+i.toString(16).toUpperCase().padStart(7,'0'));
const flow=mode=>page+'[data-word-layout='+mode+']';
const select=title=>ribbon+' select[aria-label="'+title+'"]';
const zoom='.word-status-tools input[data-zoom]';
const navPane='.office-workspace > .office-nav';
const goto='.page-controls input[type=number]';
const model=w=>w.blocks.map(b=>[b.type,b.text,b.styleId,b.outlineLevel,b.numbering?.level,b.rows?.map(r=>r.cells.map(c=>c.blocks?.map(p=>p.text)))]);
const geometry=w=>w.sections.map(s=>[s.startBlockIndex,s.endBlockIndex,s.pageLayout]);
async function start(context,name,tag){
  const t=await open(context,name,tag),{d,word,click,wait,idle,log}=t,{evaluate,until}=context;
  const baseline=await d.status();
  const shot=key=>context.shot(tag+'-'+key);
  const active=async id=>evaluate(query(tab(id))+'?.ariaSelected==="true"');
  const tabTo=async id=>{if(!await active(id))await click(tab(id));await d.observe(tab(id)+'[aria-selected=true]')};
  const press=async title=>{await clickWordRibbon(context,button(title)+':enabled');await idle()};
  const view=async title=>{await tabTo('view');await press(title)};
  const esc=async()=>{await d.press('Escape','Escape',27);await idle()};
  const number=async value=>{await context.valueOf(goto,String(value));await idle()};
  const percent=()=>evaluate(query(zoom)+'.value');
  const noChange=async()=>{
    const after=await d.word(),status=await d.status();
    assert.equal(status.cursor,baseline.cursor);assert.equal(status.dirty,false);
    assert.deepEqual(model(after),model(word));assert.deepEqual(geometry(after),geometry(word));
    assert.equal(sha(readFileSync(join(context.project,name))),t.report.initial);
    log('unchanged',{cursor:status.cursor,dirty:status.dirty,digest:t.report.initial,paragraphs:after.blocks.length});
  };
  const step=async(title,run,project=model)=>{
    const before=project(await d.word()),cursor=(await d.status()).cursor;
    await run();await wait(cursor+1);
    const after=project(await d.word());log(title,{before,after,cursor:cursor+1});
    assert.notDeepEqual(after,before);
    await t.round(async(stage,n)=>{
      assert.deepEqual(project(await d.word()),n?after:before);log(title+' '+stage,{cursor:(await d.status()).cursor});
    });
  };
  const cold=async(key,project=model)=>{
    const before=project(await d.word()),status=await d.status();
    assert.equal(status.dirty,true);await context.saveDocument();
    const output=sha(readFileSync(join(context.project,name)));
    await context.reopenSavedOffice(name,'.office-page');await idle();
    const fresh=await d.status();assert.notEqual(status.id,fresh.id);assert.ok(!fresh.dirty);
    assert.deepEqual(project(await d.word()),before);
    assert.equal(sha(readFileSync(join(context.mediaFixture,'__echoink_document_fixtures__','docx',name))),t.report.source);
    log(key+' cold',{output,after:before});d.record(tag+'-output',name,{digest:output});await shot(key+'-cold');
  };
  const resume=async()=>{await click('button.document-mode[aria-label=编辑]');await d.observe(ribbon);await idle()};
  const caret=async(i,offset=2)=>{
    const p=paragraph((await d.word()).blocks[i].id);
    await d.clickGlyph(p,offset);await d.select(p,p,offset,offset);await idle();return d.cursor();
  };
  const outline=async()=>{
    await view('大纲视图');await d.observe(tab('word-outline')+'[aria-selected=true]');await d.observe(flow('outline'));
  };
  return {...t,shot,baseline,active,tabTo,press,view,esc,number,percent,noChange,step,cold,resume,caret,outline};
}

export async function viewWriting(context){
  const t=await start(context,longBook[0],'t269'),{d}=t;
  const {resize,evaluate,call,mousePoint}=context;
  const read=async stage=>{
    const state=await evaluate('('+function(){
      const visible=s=>!!document.querySelector(s)?.getClientRects().length;
      return {status:document.querySelector('[data-word-writing]')?.dataset.wordWriting??'off',
        ribbon:visible('.document-ribbon:not([hidden])'),nav:visible('.office-workspace>.office-nav'),
        inspector:visible('.office-inspector'),reveal:visible('.word-writing-reveal'),exit:visible('.word-writing-exit'),
        width:document.querySelector('.office-center').clientWidth};
    }+')()');
    t.log(stage,{state,point:await d.cursor()});return state;
  };
  for(const size of [1660,860]){
    await resize(size,900);await t.idle();
    const point=await t.caret(4,2);await t.tabTo('view');const before=await read('initial '+size);
    await t.press('写作模式');await d.observe('[data-word-writing=paper]');const hidden=await read('paper '+size);
    assert.ok(!hidden.ribbon&&!hidden.nav&&!hidden.inspector&&hidden.exit&&hidden.reveal,q(hidden));
    await t.shot(size+'-paper');
    const pos=await mousePoint('.word-writing-reveal');
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...pos,buttons:0});await d.observe('[data-word-writing=ribbon]');
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',x:pos.x,y:pos.y+220,buttons:0});
    const revealed=await read('reveal '+size);assert.ok(revealed.ribbon);await t.shot(size+'-tools');
    await t.esc();await d.observe('[data-word-writing=paper]');assert.equal((await read('first Escape')).status,'paper');
    await t.esc();await context.until(()=>evaluate('!document.querySelector("[data-word-writing]")'),'exit writing');
    const after=await read('second Escape');assert.deepEqual(after,before);
    await context.until(async()=>{const p=await d.cursor();return p?.id===point.id&&p.offset===point.offset},'restore writing caret');
  }
  await t.noChange();context.passed('UI-T269');
}

export async function viewPaper(context){
  const t=await start(context,mixed[0],'t270'),{d}=t;
  const point=await t.caret(12,2);
  const read=async label=>{
    const rows=await context.evaluate('('+function(selector){
      const pages=Array.from(document.querySelectorAll(selector));
      return pages.map((p,i)=>({section:p.dataset.wordSection,n:p.dataset.documentPage,
        width:p.offsetWidth,height:p.offsetHeight,top:getComputedStyle(p).getPropertyValue('--page-top'),
        gap:i?p.getBoundingClientRect().top-pages[i-1].getBoundingClientRect().bottom:0}));
    }+')('+q(page)+')');
    const caret=await d.cursor();t.log(label,{rows,caret});return {rows,caret};
  };
  const before=await read('paper');assert.ok(before.rows.length>=3);
  assert.equal(before.rows[point.page-1].section,'word:section:1');
  assert.ok(before.rows[point.page-1].gap>0);
  for(const [kind,label] of [['outline','大纲视图'],['web','网页布局']]){
    await t.view(label);await d.observe(flow(kind));await t.shot(kind);
    const p=await d.cursor();assert.equal(p.id,point.id);assert.equal(p.offset,point.offset);
    await t.view('页面视图');await d.observe(page+'[data-word-section]');await t.idle();
    const after=await read('from '+kind);assert.deepEqual(after,before);await t.shot('from-'+kind);
  }
  await t.noChange();context.passed('UI-T270');
}

const marker=id=>'.word-outline-group[data-word-outline-heading="'+id+'"] > summary > .word-outline-select';
const navHeading=id=>'[data-word-heading="'+id+'"]';
async function selectChapter(context,t,index,last){
  const w=await t.d.word(),id=w.blocks[index].id;
  const target=marker(id);
  await context.evaluate(query(target)+'.scrollIntoView({block:"center"})');await t.idle();
  await t.click(target);
  const sel=await context.evaluate('('+function(){
    const s=getSelection(),r=s.getRangeAt(0);
    const owner=n=>(n.nodeType===1?n:n.parentElement).closest('[data-paragraph]')?.dataset.paragraph;
    return {start:owner(r.startContainer),end:owner(r.endContainer),text:s.toString(),point:owner(s.focusNode)};
  }+')()');
  t.log('chapter selection '+index,{sel});
  assert.equal(sel.start,id);assert.equal(sel.point,id);
  assert.equal(sel.end,w.blocks[last].id);
  for(const b of w.blocks.slice(index,last+1))if(b.text?.trim())assert.ok(sel.text.includes(b.text.trim()),q(b.text));
  assert.ok(!sel.text.includes('选中第'));
}
export async function outlineDisplay(context){
  const t=await start(context,book[0],'outline-display'),{d,word}=t;
  const {evaluate,valueOf,resize}=context;
  const target=word.blocks[3],heading=paragraph(target.id),text=paragraph(word.blocks[4].id);
  const baseline=await t.caret(3);await t.outline();
  const point=await d.cursor();assert.equal(point.id,baseline.id);assert.equal(point.offset,baseline.offset);
  const state=async label=>{
    const info=await evaluate('('+function(body,heading){
      const root=document.querySelector('.word-flow'),t=document.querySelector(body),h=document.querySelector(heading);
      const shown=n=>!!n?.getClientRects().length;
      const visible=[...root.querySelectorAll('p[data-paragraph]')].filter(shown);
      const first=t.querySelector('span');
      return {visible:visible.map(p=>p.dataset.paragraph),table:shown(root.querySelector('table')),end:Array.from(root.querySelectorAll('table tr')).at(-1)?.textContent,
        width:root.clientWidth,flow:root.dataset.wordLayout,bodyMarker:getComputedStyle(t,'::before').content,
        lineHeight:t.clientHeight,scroll:t.scrollWidth,available:t.clientWidth,
        weight:first?getComputedStyle(first).fontWeight:'',headingColor:getComputedStyle(h.querySelector('span')??h).color,
        heading:h.textContent,body:t.textContent,
        levels:[...root.querySelectorAll('.word-outline-select')].map(n=>n.dataset.level),
        flags:[root.hasAttribute('data-first-line'),root.hasAttribute('data-hide-format')]};
    }+')('+q(text)+','+q(heading)+')');
    t.log(label,{info});return info;
  };
  const initial=await state('outline');assert.equal(initial.flow,'outline');assert.equal(initial.heading,'设备交接');
  assert.ok(initial.levels.length>=5&&initial.levels.every(x=>x==='1'));assert.notEqual(initial.bodyMarker,'none');
  assert.ok(initial.table&&initial.end.includes('NB-008'));assert.deepEqual(initial.flags,[false,false]);
  await t.shot('full');await selectChapter(context,t,3,11);await t.shot('selection');
  await t.caret(3);await t.press('折叠章节');
  const folded=await state('folded'),inside=word.blocks.slice(4,12).map(b=>b.id);
  assert.ok(inside.every(id=>!folded.visible.includes(id)));
  assert.ok(folded.visible.includes(word.blocks[12].id));await t.shot('fold');
  await t.press('展开章节');assert.deepEqual((await state('expanded')).visible,initial.visible);
  const levels=select('显示级别');assert.equal(await evaluate(query(levels)+'.value'),'10');
  for(let i=1;i<=10;i++){
    await valueOf(levels,String(i));await t.idle();
    const row=await state('level '+i);
    if(i<10){
      assert.deepEqual(row.visible,word.blocks.filter(b=>b.outlineLevel<i).map(b=>b.id));assert.ok(!row.table);
    }else assert.deepEqual(row.visible,initial.visible);
    if(i===1||i===10)await t.shot('level-'+i);
  }
  await resize(720,850);await t.idle();
  const narrow=await state('wrapped');assert.ok(narrow.width<initial.width);
  await t.press('只显示首行');const first=await state('first line');
  assert.equal(first.flags[0],true);assert.ok(first.lineHeight<narrow.lineHeight&&first.scroll>first.available,q(first));
  await t.shot('first-line');await t.press('只显示首行');
  const restored=await state('all lines');assert.equal(restored.lineHeight,narrow.lineHeight);assert.ok(restored.body.includes('便于下一班追踪'));
  await resize(1660,950);await t.idle();await t.press('显示格式');
  const simple=await state('unformatted');assert.notEqual(simple.headingColor,initial.headingColor);assert.notEqual(simple.weight,initial.weight);
  await t.shot('plain');await t.press('显示格式');const formatted=await state('formatted');
  assert.equal(formatted.weight,initial.weight);assert.equal(formatted.headingColor,initial.headingColor);
  await t.caret(3);await t.press('关闭大纲');await d.observe(page+'[data-word-section]');
  assert.equal((await d.cursor()).id,target.id);
  assert.equal(await evaluate('document.querySelectorAll(".word-outline-select,.word-outline-group").length'),0);
  await t.noChange();context.passed('UI-T271','UI-S051','UI-S056','UI-S057','UI-S058','UI-S059');
}

export async function outlineLevels(context){
  const t=await start(context,book[0],'outline-levels'),{d,word}=t;
  const {evaluate,valueOf}=context;
  await t.caret(3);await t.view('导航窗格');await t.click('[data-word-nav-tab=outline]');await t.outline();
  const current=select('段落级别'),target=word.blocks[4];
  const check=async(index,level)=>{
    const id=word.blocks[index].id;
    await t.caret(index);await t.tabTo('word-outline');
    await context.until(()=>evaluate(query(current)+'?.value==="'+level+'"'),'current level '+level);
    const info=await evaluate('('+function(p,nav){
      const node=document.querySelector(p),status=document.querySelector(nav);
      return {text:node.textContent,level:node.dataset.wordOutlineLevel??'10',left:node.getBoundingClientRect().left,
        nav:status?.getAttribute('aria-level')??'10'};
    }+')('+q(paragraph(id))+','+q(navHeading(id))+')');
    t.log('level '+level,{id,info});assert.equal(info.level,String(level));assert.equal(info.nav,info.level);
    assert.equal(info.text,word.blocks[index].text);return info;
  };
  await check(3,1);await check(4,10);
  const set=async level=>t.step('set level '+level,()=>valueOf(current,String(level)));
  await set(2);const second=await check(4,2);await t.shot('second');
  await set(3);await check(4,3);
  await t.step('promote',()=>t.press('提升大纲级别'));await check(4,2);
  await set(3);await check(4,3);
  await t.step('promote directly',()=>t.press('提升到首级'));const first=await check(4,1);
  assert.ok(first.left<second.left);await d.observe(action('提升到首级')+':disabled');await d.observe(action('提升大纲级别')+':disabled');
  await t.shot('first');await t.step('demote',()=>t.press('降低大纲级别'));await check(4,2);
  await t.step('body',()=>t.press('转为正文'));await check(4,10);await t.shot('body');
  await set(2);await check(4,2);
  await t.press('关闭大纲');await d.observe(page+'[data-word-section]');
  assert.equal((await d.cursor()).id,target.id);assert.equal(await evaluate('document.querySelectorAll(".word-outline-select,.word-outline-group").length'),0);
  assert.equal(await evaluate('document.querySelectorAll('+q(page)+').length'),6);
  assert.equal(await evaluate(query(page+' footer.word-page-story [data-word-page-field=PAGE]')+'.textContent'),'1');
  await t.shot('back');await t.cold('levels');
  context.passed('UI-S052','UI-S053','UI-S054','UI-S062');
}

export async function outlineMoves(context){
  const t=await start(context,book[0],'outline-move'),{word,d}=t;
  const initial=model(word),moved=[...initial.slice(0,3),...initial.slice(12,19),...initial.slice(3,12),...initial.slice(19)];
  assert.equal(initial[17][0],'table');assert.equal(initial[3][1],'设备交接');assert.equal(initial[12][1],'数据核对');
  const move=async(down,suffix)=>{
    const i=down?3:10,label=down?'下移章节':'上移章节';
    await t.caret(i);await t.outline();await selectChapter(context,t,i,i+8);
    await t.step(label,()=>t.press(label));
    const now=await d.word();assert.deepEqual(model(now),down?moved:initial);
    const groups=await context.evaluate('Array.from(document.querySelectorAll(".word-outline-group"),g=>({title:g.querySelector("summary p").textContent,table:!!g.querySelector("table"),body:g.querySelector(".word-outline-body").textContent}))');
    t.log(label+' groups',{groups});
    assert.equal(groups.find(g=>g.table)?.title,'数据核对');
    const chapter=groups.find(g=>g.title==='设备交接');for(const i of [8,9,10])assert.ok(chapter.body.includes(word.blocks[i].text));
    await t.shot(suffix);await t.press('关闭大纲');await t.cold(suffix);
  };
  await move(true,'down');await t.resume();await move(false,'up');
  context.passed('UI-S055');
}

export async function outlineToc(context){
  const t=await start(context,book[0],'outline-toc'),{d}=t;
  const read=w=>{
    const tables=w.contentsTables??[];
    const items=tables.map(t=>t.paragraphIds.map(id=>w.blocks.find(p=>p.id===id)?.text));
    const headings=w.blocks.filter(b=>b.outlineLevel<9).map(b=>b.text);
    return {items,headings};
  };
  assert.equal(read(t.word).items.length,0);
  await t.caret(1);await t.tabTo('reference');await t.press('目录');await d.observe(item('3 级目录'));
  await t.step('insert automatic table of contents',()=>t.click(item('3 级目录')),read);
  const inserted=await d.word();assert.equal(read(inserted).items.length,1);
  const position=inserted.blocks.findIndex(b=>b.text==='设备交接'&&b.outlineLevel===0);
  await t.caret(position);await t.outline();await t.caret(position,0);
  await t.step('amend title',()=>d.typing('复测'),read);
  await t.caret(position);await t.tabTo('word-outline');
  const changed=read(await d.word());assert.ok(changed.headings.includes('复测设备交接'));assert.ok(!changed.items[0].some(s=>s.startsWith('复测设备交接')));
  await t.press('更新目录');await d.observe('.form-popover select');await t.shot('refresh');
  const fields=await context.evaluate('Array.from(document.querySelectorAll(".form-popover select"),s=>s.value)');
  assert.equal(fields[1],'all');await t.step('full outline refresh',()=>t.click('.form-popover button[type=submit]'),read);
  const now=await d.word();assert.equal(read(now).items.length,1);assert.equal(read(now).items[0].filter(s=>s.startsWith('复测设备交接')).length,1);
  const source=now.blocks.findIndex(b=>b.text==='巡检路线'&&b.outlineLevel===0);
  const from=await t.caret(source);
  await t.tabTo('word-outline');await t.press('转到目录');await d.observe(action('返回大纲编辑处'));
  const to=await d.cursor();assert.ok(now.contentsTables[0].paragraphIds.includes(to.id)&&to.visible);
  t.log('go to contents',{from,to});await t.shot('destination');
  await t.press('返回大纲编辑处');await d.observe(tab('word-outline')+'[aria-selected=true]');
  const back=await d.cursor();assert.equal(back.id,from.id);assert.equal(back.offset,from.offset);assert.deepEqual(read(await d.word()),read(now));
  await t.press('关闭大纲');await t.cold('contents',read);context.passed('UI-S060','UI-S061');
}

async function each(context,group,key,run){
  for(const [i,name] of group.entries()){
    if(i)await context.toggleMax(false);
    const t=await start(context,name,key+'-'+(i+1));await run(t,i);
  }
}
export async function viewNavigation(context){
  await each(context,nav,'t273',async(t,i)=>{
    const {d}=t,{evaluate,resize}=context;
    await resize(1200,530);await t.idle();await t.view('导航窗格');
    const mode=id=>'[data-word-nav-tab='+id+']';
    const set=async label=>{await t.view('导航窗格选项');await t.click(item(label))};
    const state=async label=>{
      const info=await evaluate('('+function(s){
        const pane=document.querySelector(s),center=document.querySelector('.office-center');
        return {right:pane.getBoundingClientRect().left>center.getBoundingClientRect().left,
          mode:pane.querySelector('[data-word-nav-tab][aria-pressed=true]')?.dataset.wordNavTab,
          active:pane.querySelector('[data-word-heading][aria-current=true]')?.dataset.wordHeading,
          scroll:pane.scrollTop,extent:pane.scrollHeight-pane.clientHeight,find:pane.querySelector('.word-navigation-find input')?.value};
      }+')('+q(navPane)+')');
      t.log(label,{info});return info;
    };
    await d.observe(mode('outline'));await set('靠右');
    for(const key of ['outline','sections','bookmarks','find']){
      await t.click(mode(key));
      if(key==='find'){
        await t.click('.word-navigation-find input');await context.call('Input.insertText',{text:i?'A':'交接'});await t.idle();
      }
      await evaluate('('+query(navPane)+'.scrollTop=80)');await t.idle();
      const before=await state('before '+key);assert.equal(before.mode,key);assert.ok(before.right);
      await t.shot(key);await set('隐藏');await d.observe(navPane+'[hidden]');
      await t.view('导航窗格');await d.observe(mode(key)+'[aria-pressed=true]');assert.deepEqual(await state('after '+key),before);
    }
    await set('靠左');assert.ok(!(await state('left')).right);await t.view('导航窗格');await d.observe(navPane+'[hidden]');
    await t.noChange();
  });
  context.passed('UI-T273');
}
async function sheets(context,t,label){
  const info=await context.evaluate('('+function(s){
    const root=document.querySelector(s),v=root.getBoundingClientRect();
    return {width:root.clientWidth,height:root.clientHeight,overflow:root.scrollWidth-root.clientWidth,
      pages:[...root.querySelectorAll('.office-page')].map(p=>{
        const r=p.getBoundingClientRect();return {number:Number(p.dataset.documentPage),width:r.width,height:r.height,
          x:r.left-v.left,y:r.top-v.top,section:p.dataset.wordSection,center:(r.left+r.right-v.left-v.right)/2};
      }).filter(p=>p.width>0)};
  }+')('+q(body)+')');
  t.log(label,{info,percent:await t.percent()});return info;
}
export async function viewSingle(context){
  const t=await start(context,facing[0],'t282-283');
  await t.caret(1);await t.view('单页');
  const check=async n=>{
    await t.number(n);const o=await sheets(context,t,'single '+n);
    assert.equal(o.pages.length,1);const p=o.pages[0];
    assert.equal(n,p.number);assert.ok(Math.abs(p.center)<10&&p.y>=-1&&p.height+p.y<=o.height+2,q(o));
  };
  await check(1);await t.shot('single');await check(2);await check(1);
  await t.view('多页');const spread=await sheets(context,t,'spread');
  assert.equal(spread.pages.length,2);assert.ok(spread.pages[1].x>spread.pages[0].x);
  const cover='.page-mode-controls '+button('独立封面');await clickWordRibbon(context,cover);await t.idle();
  const front=await sheets(context,t,'cover');assert.deepEqual(front.pages.map(p=>p.number),[1]);await t.shot('cover');
  await t.number(2);const pair=await sheets(context,t,'book');assert.deepEqual(pair.pages.map(p=>p.number),[2,3]);await t.shot('pair');
  await context.resize(680,800);await t.idle();const narrow=await sheets(context,t,'narrow');
  assert.ok(narrow.overflow<3);assert.ok(narrow.pages[0].width<pair.pages[0].width);await t.shot('narrow');
  const target=await context.evaluate('Array.from(document.querySelectorAll('+q(page+'[data-document-page="3"] p[data-word-paper-text]')+')).find(p=>p.textContent.length>3)?.dataset.paragraph');
  assert.ok(target);await t.d.clickGlyph(paragraph(target),2);const point=await t.d.cursor();assert.equal(point.id,target);assert.equal(point.page,3);
  await t.view('单页');assert.equal((await t.d.cursor()).id,target);await check(3);
  await t.noChange();context.passed('UI-T282','UI-T283');
}

export async function viewWidth(context){
  const t=await start(context,mixed[0],'t281');
  await context.resize(1420,902);await t.caret(12);await t.view('页宽');
  const check=async label=>{
    await context.until(()=>context.evaluate('('+function(selector){
      const root=document.querySelector(selector);
      const widths=[...root.querySelectorAll('.office-page')].map(p=>p.getBoundingClientRect().width);
      return Math.abs(root.clientWidth-Math.max(...widths))<70;
    }+')('+q(body)+')'),'page-width adaptation');
    const o=await sheets(context,t,label);assert.ok(o.overflow<=2,q(o));
    assert.ok(o.pages[1].width>o.pages[0].width);await t.shot(label);return o;
  };
  const wide=await check('wide');
  await t.view('导航窗格');const left=await check('left');
  await t.view('属性窗格');const both=await check('both');
  assert.ok(wide.width>left.width&&left.width>both.width);
  await t.view('导航窗格');const right=await check('right');assert.ok(right.width>both.width);
  await t.view('属性窗格');assert.equal((await check('back')).width,wide.width);
  await t.noChange();context.passed('UI-T281');
}

const picture='docx-72-berth-route.png';
export const zoomObjects=[...facing,picture],webObjects=[...longBook,picture];
export const reviewSamples=['docx-05-tracked-changes-comments.docx','docx-17-paragraph-surfaces-and-tabs.docx'];
export const gridSamples=['docx-68-south-reach-grid-and-floating-table.docx',...book];
export const pair=['docx-60-north-aqueduct-paired-view.docx','docx-60-south-aqueduct-paired-view.docx'];
const pictureView=page+' [data-word-picture]';
const objectState=w=>w.blocks.map(p=>[p.type,p.text,p.runs?.map(run=>[run.text,run.drawingId,run.picture?.width])]);
async function addImage(t){
  await t.caret(1,3);await t.tabTo('insert');await t.press('图片');await t.d.observe(t.d.picker);
  await t.step('test picture in paragraph',()=>t.d.pick(picture),objectState);await t.d.observe(pictureView);
}
export async function viewWeb(context,native){
  const t=await start(context,longBook[0],'t272'),{d}=t;
  await addImage(t);const original=await sheets(context,t,'paper');
  const before=await d.status(),owner=t.word.blocks[1].id,sections=geometry(await d.word());
  if(native)await native('Web 版式',{页面:true});else await t.view('网页布局');await d.observe(flow('web'));
  const measure=async label=>{
    const o=await context.evaluate('('+function(selector){
      const root=document.querySelector(selector),image=root.querySelector('[data-word-picture]'),paragraph=image.closest('p');
      const p=paragraph.getBoundingClientRect(),r=image.getBoundingClientRect();
      return {count:document.querySelectorAll(selector).length,width:root.offsetWidth,height:root.scrollHeight,
        id:paragraph.dataset.paragraph,inside:r.left>=p.left-1&&r.right<=p.right+1,images:root.querySelectorAll('[data-word-picture]').length,
        heightText:[...root.querySelectorAll('p[data-word-paper-text]')].map(p=>p.offsetHeight).reduce((n,v)=>n+v,0)};
    }+')('+q(flow('web'))+')');
    t.log(label,{o});assert.ok(o.inside&&o.count===1&&o.id===owner&&o.images===1,q(o));await t.shot(label);return o;
  };
  const wide=await measure('wide');await context.resize(720,894);await t.idle();const narrow=await measure('narrow');
  assert.ok(wide.width>narrow.width&&wide.heightText<narrow.heightText,q({wide,narrow}));
  await context.resize(1790,1020);await t.idle();if(native)await native('页面',{'Web 版式':true});else await t.view('页面视图');await d.observe(page+'[data-word-section]');
  assert.equal((await sheets(context,t,'return')).pages.length,original.pages.length);
  assert.deepEqual(geometry(await d.word()),sections);assert.equal((await d.status()).cursor,before.cursor);
  await t.cold('web',objectState);context.passed(native?'UI-N044':'UI-T272');
}

const rulerX='.word-ruler-x:not([hidden])';
async function rulerOn(context,t){
  if(!await context.evaluate('!!'+query(rulerX)))await t.view('标尺');
  await t.d.observe(rulerX+' [data-word-tick=cm]');
}
async function rulerCheck(context,t,tag,percent){
  const read=()=>context.evaluate('('+function(){
    return ['x','y'].map(axis=>{
      const track=document.querySelector('.word-ruler-'+axis+':not([hidden])'),prop=axis==='x'?'width':'height';
      const ticks=[...track.querySelectorAll('[data-word-tick=cm]')].slice(0,4);
      return {axis,extent:track.getBoundingClientRect()[prop],unit:ticks.map(t=>t.textContent),positions:ticks.map(t=>parseFloat(t.style.getPropertyValue('--word-tick-position'))),
        stops:[...track.querySelectorAll('.word-section-ruler-divider')].filter(n=>n.getClientRects().length).map(n=>n.getBoundingClientRect().left+n.getBoundingClientRect().width/2),
        handles:[...track.querySelectorAll('[data-word-indent]')].filter(n=>!n.hidden).map(n=>n.dataset.wordIndent)};
    });
  }+')()');
  const target=96/2.54*percent/100;
  await context.until(async()=>Math.abs((await read())[0].positions[1]-target)<.1,'ruler scales with page '+percent);
  const result=await read();t.log('rulers '+tag,{result,percent});
  for(const {unit,positions} of result){
    assert.deepEqual(unit,['0','1','2','3']);positions.forEach((x,i)=>assert.ok(Math.abs(x-i*target)<.25,q({x,i,target})));
  }
  return result;
}
export async function viewRuler(context){
  const t=await start(context,ruler[0],'t274'),{d}=t;
  const indents=w=>w.blocks.map(b=>[b.paragraphFormat?.leftIndent,b.paragraphFormat?.rightIndent,b.paragraphFormat?.firstLineIndent]);
  const initial=indents(t.word);
  await t.caret(2);await rulerOn(context,t);await t.view('100%');await rulerCheck(context,t,'first',100);
  await t.view('标尺');await context.until(()=>context.evaluate('!'+query(rulerX)),'hide rulers');
  await rulerOn(context,t);await context.valueOf(zoom,'135%');await rulerCheck(context,t,'zoom',135);await t.shot('first');
  await t.caret(6);await t.tabTo('layout');await t.press('分栏');
  await t.step('two columns in section two',()=>t.click(item('两栏')),geometry);
  const current=await d.word();assert.deepEqual(current.sections.map(s=>s.pageLayout.columns.count),[1,2]);
  await t.caret(6);await d.observe(rulerX+' .word-section-ruler-divider');
  const right=await rulerCheck(context,t,'second',135);assert.equal(right[0].stops.length,1);
  const boundary=await context.evaluate('Array.from(document.querySelectorAll(".word-section-column-divider"),n=>n.getBoundingClientRect().left+n.getBoundingClientRect().width/2)');
  t.log('column divider',{boundary});assert.ok(boundary.some(x=>Math.abs(x-right[0].stops[0])<2));await t.shot('columns');
  await t.caret(2);const left=await rulerCheck(context,t,'back',135);assert.equal(left[0].stops.length,0);
  await t.view('标尺');assert.deepEqual(indents(await d.word()),initial);await t.cold('sections',geometry);assert.deepEqual(indents(await d.word()),initial);
  context.passed('UI-T274');
}
export async function viewZoom(context){
  const t=await start(context,facing[0],'t279-280'),{d}=t;
  const {evaluate,until}=context;
  const dialog='dialog.word-zoom-dialog[open]',entry=dialog+' input[type=number]';
  const viewport=()=>evaluate('['+query(body)+'.scrollLeft,'+query(body)+'.scrollTop,'+query(zoom)+'.value]');
  await t.caret(4);await rulerOn(context,t);await t.view('100%');const before=await viewport();
  await t.view('显示比例');await d.observe(entry);
  const options=await evaluate('Array.from(document.querySelectorAll("dialog.word-zoom-dialog [role=radio]"),b=>b.ariaLabel)');
  assert.deepEqual(options,['200%','150%','125%','100%','75%','页宽','文字宽度','整页']);
  for(const label of options){
    const option=dialog+' [role=radio][aria-label="'+label+'"]';await t.click(option);
    assert.equal(await evaluate(query(option)+'.ariaChecked'),'true');
  }
  const fill=async n=>evaluate('(()=>{const e='+query(entry)+';e.value="'+n+'";e.dispatchEvent(new Event("input",{bubbles:true}));return [e.min,e.max,e.checkValidity()]})()');
  const limits=[];
  for(const n of [9,10,400,401,500,501]){
    const state=await fill(n);assert.deepEqual(state,['10','500',n>=10&&n<=500]);limits.push([n,state]);
  }
  await t.shot('limits');await t.click(dialog+' '+button('取消'));
  const after=await viewport();assert.deepEqual(after,before);t.log('cancel',{before,after,options,limits});
  await addImage(t);await rulerOn(context,t);
  await evaluate(query(pictureView)+'.scrollIntoView({block:"center"})');await t.idle();await t.click(pictureView);
  const grip=pictureView+' .word-picture-handles [data-word-resize="1,1"]';
  const inspect=async n=>{
    await until(async()=>await t.percent()===n+'%','zoom '+n);
    await rulerCheck(context,t,'picture '+n,n);
    const image=await evaluate('('+function(p,g,s){
      const el=document.querySelector(p),r=el.getBoundingClientRect(),h=el.querySelector('[data-word-resize="1,1"]')?.getBoundingClientRect(),v=document.querySelector(s).getBoundingClientRect();
      return {width:r.width,visible:r.bottom>v.top&&r.top<v.bottom,x:h?h.x+h.width/2-r.right:null,y:h?h.y+h.height/2-r.bottom:null,handle:h?.width,selected:el.dataset.selected};
    }+')('+q(pictureView)+','+q(grip)+','+q(body)+')');
    t.log('picture '+n,{image});assert.ok(image.handle>0&&Math.abs(image.x)<4&&Math.abs(image.y)<4&&image.visible,q(image));
    await t.shot('zoom-'+n);return image.width;
  };
  await t.view('显示比例');await d.observe(entry);await fill(135);await t.click(dialog+' button[type=submit]');
  const width=await inspect(135);await t.view('100%');const normal=await inspect(100);
  assert.ok(Math.abs(width/normal-1.35)<.01);await t.cold('object',objectState);
  context.passed('UI-T279','UI-T280');
}
export async function viewMarkup(context){
  await each(context,reviewSamples,'t277',async(t,index)=>{
    const {d}=t;
    const state=async label=>{
      const row=await context.evaluate('('+function(root){
        const v=document.querySelector(root),paper=v.querySelector('.office-page');
        const ids=key=>Array.from(new Set([...v.querySelectorAll('['+key+']:not([hidden])')].map(n=>n.getAttribute(key))));
        const b=paper.getBoundingClientRect();
        return {mode:v.dataset.wordReviewMode,revisions:ids('data-word-revision'),comments:ids('data-word-comment-marker'),
          width:b.width,height:b.height,left:b.left,mark:document.querySelector('.document-ribbon button[aria-label="标记"]')?.ariaPressed};
      }+')('+q(body)+')');
      t.log(label,{row});return row;
    };
    await t.tabTo('view');
    const initial=await state('initial');assert.equal(initial.mode,'markup');await t.shot('initial');
    if(index){
      assert.ok(!initial.comments.length&&!initial.revisions.length&&initial.mark==='true');
      await t.press('标记');await d.observe(body+'[data-word-review-mode=final]');
      await d.observe(action('标记')+'[aria-pressed=false]');
      assert.equal((await state('empty final')).mark,'false');
      await d.observe(page+' p[data-word-paper-text]');
      await t.tabTo('review');await d.observe(action('修订显示')+'[data-word-review-current=final]');
      assert.ok(await context.evaluate(query(action('修订显示'))+'.textContent.includes("最终稿")'));
      await t.shot('empty-review');await t.view('标记');
      await context.until(()=>context.evaluate('document.querySelector("#notice").textContent.includes("该文档没有包含批注或修订。")'),'empty markup hint');
      await d.observe(action('标记')+'[aria-pressed=true]');
      assert.deepEqual(await state('empty restored'),initial);await t.shot('hint');
      await t.press('显示格式标记');const flags=await state('independent formatting marks');
      assert.equal(flags.mode,'markup');assert.equal(flags.width,initial.width);await t.shot('format');await t.press('显示格式标记');
    }else{
      assert.ok(initial.comments.length&&initial.revisions.length);
      await t.press('标记');await d.observe(body+'[data-word-review-mode=final]');
      const final=await state('final');assert.ok(!final.revisions.length&&!final.comments.length);await t.shot('hidden');
      assert.equal(final.width,initial.width);assert.equal(final.height,initial.height);
      await t.tabTo('review');await d.observe(action('修订显示')+'[data-word-review-current=final]');
      assert.ok(await context.evaluate(query(action('修订显示'))+'.textContent.includes("最终稿")'));await t.shot('review');
      await t.press('修订显示');await t.click(item('标记视图'));await d.observe(body+'[data-word-review-mode=markup]');
      await t.tabTo('view');await d.observe(action('标记')+'[aria-pressed=true]');
      const restored=await state('restored');assert.deepEqual(restored,initial);await t.shot('back');
    }
    await t.noChange();
  });
  context.passed('UI-T277');
}
export async function viewGrid(context){
  await each(context,gridSamples,'t276',async(t,index)=>{
    const {d}=t;
    await t.tabTo('view');
    if(index){
      await d.observe(action('页面网格线')+':disabled');await t.shot('disabled');
      assert.equal(await context.evaluate(query(body)+'.hasAttribute("data-word-show-grid")'),false);
    }else{
      const grid=async label=>{
        const value=await context.evaluate('('+function(s){
          const root=document.querySelector(s),node=root.querySelector('[data-word-grid-pitch]'),p=node?.closest('.office-page');
          const style=node&&getComputedStyle(node);
          return {visible:root.hasAttribute('data-word-show-grid'),stroke:style?.backgroundImage,pitch:style?.getPropertyValue('--word-grid-pitch'),
            scale:p&&p.getBoundingClientRect().width/p.offsetWidth};
        }+')('+q(body)+')');
        t.log(label,{value});return value;
      };
      await t.view('100%');await t.press('页面网格线');const initial=await grid('100%');assert.ok(initial.visible&&initial.stroke.includes('gradient'));
      await t.shot('on');await context.valueOf(zoom,'135%');await t.idle();const bigger=await grid('135%');
      assert.ok(bigger.scale/initial.scale>1.34&&bigger.pitch===initial.pitch);await t.shot('zoom');
      await t.press('页面网格线');const off=await grid('off');assert.ok(!off.visible&&off.stroke==='none');
      await t.shot('off');
    }
    await t.noChange();
  });
  context.passed('UI-T276');
}

const other='.word-paired-view .word-paired-body';
async function panes(context,t,label){
  const pair=await context.evaluate('['+query(body)+','+query(other)+'].map(v=>({x:v.getBoundingClientRect().left,y:v.getBoundingClientRect().top,width:v.clientWidth,height:v.clientHeight,top:v.scrollTop,range:v.scrollHeight-v.clientHeight,progress:v.scrollTop/Math.max(1,v.scrollHeight-v.clientHeight)}))');
  if(label)t.log(label,{pair});return pair;
}
const scroll=async(context,selector,fraction)=>context.evaluate('('+function(s,n){const v=document.querySelector(s);v.scrollTop=n*(v.scrollHeight-v.clientHeight);return v.scrollTop}+')('+q(selector)+','+fraction+')');
async function paneAnchor(context,t,selector,label){
  const point=await context.evaluate('('+function(selector){
    const view=document.querySelector(selector),y=view.getBoundingClientRect().top+1;
    const pages=[...view.querySelectorAll('.office-page')];
    const index=pages.findIndex(p=>p.getBoundingClientRect().bottom>y);
    const page=pages[index].getBoundingClientRect();
    return {index,offset:(y-page.top)/page.height,height:page.height};
  }+')('+q(selector)+')');
  t.log(label,{point});return point;
}
function samePaneLocation(origin,restored) {
  assert.equal(restored.index,origin.index);
  assert.ok(Math.abs(restored.offset-origin.offset)*restored.height<6,JSON.stringify({origin,restored}));
}
export async function viewSplit(context){
  const t=await start(context,longBook[0],'t287'),{d,word}=t;
  const {call,mousePoint,until,evaluate}=context;
  const options=async label=>{await t.view('拆分窗口选项');await t.click(item(label))};
  await options('垂直拆分');const bar='.word-split-bar[aria-orientation=vertical]:not([hidden])';await d.observe(bar);
  await d.observe(other+' p[data-paragraph]');await t.idle();
  const from=await mousePoint(bar),before=await panes(context,t,'split');
  for(const [type,dx,buttons] of [['mousePressed',0,1],['mouseMoved',118,1],['mouseReleased',118,0]]){
    await call('Input.dispatchMouseEvent',{type,x:from.x+dx,y:from.y,button:'left',buttons,clickCount:1});
  }
  const moved=await panes(context,t,'drag');assert.ok(moved[1].width>before[1].width+90&&moved[0].width<before[0].width-90);
  await scroll(context,body,1);await t.idle();const end=word.blocks.at(-1);
  const last=body+' p[data-paragraph="'+end.id+'"]';await d.observe(last);await d.clickGlyph(last,4);
  const down=await panes(context,t,'independent');assert.ok(down[0].top>2500&&Math.abs(down[1].top-moved[1].top)<3);await t.shot('right');
  const top=word.blocks[1];await d.clickGlyph(other+' p[data-paragraph="'+top.id+'"]',3);
  await until(async()=>{const p=await d.cursor();return p?.id===top.id&&p.offset===3},'switch pane caret');
  // The two viewports swap roles synchronously, but page scale follows the
  // resize observer. Compare scroll pixels only after the same width has
  // recovered the previous page extent.
  await until(async () => {
    const [, right] = await panes(context,t);
    return right.width === down[0].width && Math.abs(right.range + right.height - down[0].range - down[0].height) < 3;
  }, 'the right pane has adopted its new page scale');
  const active=await panes(context,t,'left active');assert.ok(active[0].x<active[1].x&&active[1].top>2500);
  const inactive=await paneAnchor(context,t,other,'right before editing left');
  await t.step('edit active pane',()=>d.typing('左窗'));
  const now=await d.word();assert.equal(now.blocks[1].text,top.text.slice(0,3)+'左窗'+top.text.slice(3));assert.equal(now.blocks.at(-1).text,end.text);
  await t.idle();
  const waiting=await paneAnchor(context,t,other,'right after editing left');
  samePaneLocation(inactive,waiting);
  const unchanged=await panes(context,t,'after history');
  assert.ok(Math.abs(unchanged[1].top-active[1].top)<3);
  await t.shot('left-edit');await t.view('切换窗口');
  await panes(context,t,'after switch');
  await until(async()=>(await panes(context,t))[0].top>2500,'activate bottom location');
  await t.idle();
  const chosen=await panes(context,t,'before close');
  const current=await paneAnchor(context,t,body,'active before close');
  samePaneLocation(waiting,current);
  await options('取消拆分');
  await d.observe('.word-paired-view[hidden]');await t.idle();
  const closed=await panes(context,t,'closed');
  const restored=await paneAnchor(context,t,body,'active after close');
  samePaneLocation(current,restored);
  assert.ok(closed[0].top>2500&&!closed[1].height);
  if (current.height===restored.height) assert.ok(Math.abs(closed[0].top-chosen[0].top)<2);
  await t.shot('closed');await t.cold('split');context.passed('UI-T287');
}

export async function viewCompare(context){
  const {activeDocument,evaluate,until}=context;
  const n=await start(context,pair[0],'paired-north');const northId=await activeDocument();
  await n.tabTo('view');await n.d.observe(action('并排比较')+':disabled');await n.d.observe(action('同步滚动')+':disabled');await n.shot('single');
  await context.toggleMax(false);
  const t=await start(context,pair[1],'paired-south'),{d}=t;
  // The originals have the same page count. Add one real break in a copy
  // to distinguish proportional scrolling from matching raw scrollTop.
  await t.caret(3,3);await t.tabTo('insert');await t.step('extend south',()=>t.press('分页符'));await t.cold('extended');await t.resume();
  const southId=await activeDocument(),w=await d.word();
  const p=' p[data-paragraph="word:para:00006002"]';
  const has=(root,text)=>evaluate('!!'+query(root+p)+'?.textContent.startsWith('+q(text)+')');
  await t.view('并排比较');await until(()=>has(other,'North'),'north on right');
  await t.idle();assert.ok(await has(body,'South'));
  await t.press('同步滚动');await d.observe(action('同步滚动')+'[aria-pressed=true]');
  for(const [side,target] of [[body,.32],[other,.77],[body,1],[other,0]]){
    await scroll(context,side,target);
    await until(async()=>(await panes(context,t)).every(v=>Math.abs(v.progress-target)<.003),'sync '+target);
    const rows=await panes(context,t,'sync '+target);assert.ok(rows[0].range>rows[1].range+100,q(rows));
  }
  await t.press('同步滚动');await d.observe(action('同步滚动')+'[aria-pressed=false]');
  await scroll(context,other,.4);await t.idle();
  const free=await panes(context,t,'unlinked');assert.equal(free[0].top,0);assert.ok(free[1].top>100);await t.shot('independent');
  await scroll(context,other,0);await t.idle();await d.clickGlyph(body+p,4);assert.equal((await d.cursor()).offset,4);
  await d.clickGlyph(other+p,5);
  await until(async()=>await activeDocument()===northId&&await has(body,'North')&&await has(other,'South')&&(await d.cursor())?.offset===5,'north owns right pane');
  const swapped=await panes(context,t,'north');assert.ok(swapped[0].x>swapped[1].x);await t.shot('active');
  await t.view('切换窗口');await until(async()=>await activeDocument()===southId&&await has(body,'South'),'switch south');
  await t.view('并排比较');await d.observe('.word-paired-view[hidden]');await d.observe(action('同步滚动')+':disabled');
  assert.deepEqual(model(await d.word()),model(w));
  const focus=await evaluate('!!document.activeElement.closest(".document-body")');t.log('focus after close',{focus});assert.ok(focus);
  await t.shot('closed');context.passed('UI-T288','UI-T289');
}

export const tableBook=['docx-20-reservoir-table-register.docx'];
const printPaper='.word-print-preview[open] .word-print-paper';
async function pdfScreens(context,t,label){
  const {collectDownloads}=await import('./check-docx-theme-print-desktop.mjs');
  const {createCanvas}=await import('@napi-rs/canvas');
  const {getDocument}=await import('pdfjs-dist/legacy/build/pdf.mjs');
  await context.evaluate('('+collectDownloads+')()');
  let bytes;
  try{
    await t.click('.word-print-preview[open] [data-word-print-export-pdf]:enabled');
    await context.until(()=>context.evaluate('typeof window.docxThemePdf==="string"'),'offline PDF ready '+label);
    bytes=Buffer.from(await context.evaluate('window.docxThemePdf'),'base64');
    assert.equal(bytes.subarray(0,5).toString(),'%PDF-');
  }finally{await context.evaluate('window.docxFinishTheme()')}
  const task=getDocument({data:new Uint8Array(bytes),verbosity:0,isEvalSupported:false});
  const hashes=[];
  try{
    const pdf=await task.promise;
    assert.ok(pdf.numPages>0);
    for(let index=1;index<=pdf.numPages;index++){
      const source=await pdf.getPage(index),viewport=source.getViewport({scale:2});
      const canvas=createCanvas(viewport.width,viewport.height),ctx=canvas.getContext('2d');
      await source.render({canvas,canvasContext:ctx,viewport}).promise;
      const pixels=ctx.getImageData(0,0,canvas.width,canvas.height).data;
      assert.ok(pixels.some(x=>x<100));
      hashes.push(sha(Buffer.from(pixels)));
    }
  }finally{await task.destroy()}
  t.log(label,{pdfDigest:sha(bytes),scale:2,hashes});return hashes;
}
export async function viewTableGrid(context){
  const t=await start(context,tableBook[0],'t275'),{d}=t;
  const table=w=>w.blocks.find(b=>b.type==='table');
  const border=w=>table(w).rows.at(-1).cells.map(c=>[c.blocks[0]?.text,c.borders]);
  const cell=table(t.word).rows.at(-1).cells[1];
  const p=paragraph(cell.blocks[0].id);
  await d.clickGlyph(p,2);await t.idle();await t.tabTo('table-style');
  await t.step('clear one cell',async()=>{
    await t.press('边框选项');await t.click(item('无框线'));
  },border);
  const inspect=async(label,container)=>{
    const row=await context.evaluate('('+function(selector){
      const rows=[...document.querySelectorAll(selector+' table[data-word-table] tr')];
      const row=rows.find(r=>r.cells[0]?.textContent.includes('Drain assembly'));
      return [...row.cells].map(td=>{
        const real=getComputedStyle(td),guide=getComputedStyle(td,'::after');
        const sides=['Top','Right','Bottom','Left'];
        return {text:td.textContent,marked:td.hasAttribute('data-word-grid-edges'),color:guide.borderColor,
          guides:sides.filter(k=>guide.content!=='none'&&guide['border'+k+'Style']==='dashed'&&parseFloat(guide['border'+k+'Width'])>0),
          borders:sides.map(k=>real['border'+k])};
      });
    }+')('+q(container)+')');
    t.log(label,{row});return row;
  };
  await t.tabTo('view');
  const history=(await d.status()).cursor;
  assert.ok((await inspect('default on',page))[1].guides.length);
  const toggle=async checked=>{
    if(context.tableGridMenu){await context.tableGridMenu(checked);await t.idle()}
    else await t.view('表格网格线');
    await context.until(async()=>await context.evaluate('!!document.querySelector("[data-word-table-gridlines]")')===!checked,'toggle table grid '+!checked);
  };
  await toggle(true);
  const before=await inspect('off',page);
  assert.equal(before[1].guides.length,0);
  const print=async key=>{
    await t.click('.office-file-menu');await t.click('[role=menuitem][aria-label="打印预览"]');await d.observe(printPaper+' table');
    const row=await inspect(key,printPaper);
    assert.ok(!row[1].marked&&!row[1].guides.length&&row[1].borders.every(v=>v.startsWith('0px')));
    await t.shot(key);const hashes=await pdfScreens(context,t,key);
    await t.esc();return hashes;
  };
  const off=await print('print-off');
  await toggle(false);
  const grid=await inspect('on',page);await t.shot('guides');
  assert.ok(grid[1].guides.length&&grid[1].marked&&!grid[2].guides.length);
  assert.deepEqual(grid.map(x=>x.borders),before.map(x=>x.borders));
  assert.ok(grid[2].borders.some(v=>!v.startsWith('0px')));
  const on=await print('print-on');
  assert.deepEqual(on,off);
  await toggle(true);assert.deepEqual(await inspect('off again',page),before);
  assert.equal((await d.status()).cursor,history);
  await t.cold('grid',border);context.passed('UI-T275');
}

export async function viewPanes(context){
  const t=await start(context,book[0],'t278');
  const point=await t.caret(4,3);
  await t.view('页宽');
  const pane=async stage=>{
    await context.until(()=>context.evaluate('Math.abs('+query('.office-center')+'.getBoundingClientRect().width-'+query(page)+'.getBoundingClientRect().width-58)<2'),'fit after pane change');
    const value=await context.evaluate('('+function(){
      const width=s=>document.querySelector(s)?.getBoundingClientRect().width??0;
      const active=document.activeElement;
      return {properties:width('.office-properties'),style:width('.word-style-pane'),
        title:document.querySelector('.office-properties .office-side-title span')?.innerText,
        center:width('.office-center'),paper:width('.office-center .office-page'),
        focus:active?.ariaLabel||active?.tagName,hiddenFocus:!active?.getClientRects().length};
    }+')()');
    const caret=await t.d.cursor();t.log(stage,{value,caret});
    assert.deepEqual(caret,point);assert.equal(value.focus,book[0]);assert.ok(!value.hiddenFocus);return value;
  };
  const open=async name=>{await t.view('任务窗格');await t.click(item(name));await t.idle()};
  const initial=await pane('initial');assert.equal(initial.properties+initial.style,0);
  for(const [key,name] of [['props','属性窗格'],['style','样式窗格'],['objects','选择窗格']]){
    await open(name);
    const shown=await pane(name);
    if(key==='style')assert.ok(!shown.properties&&shown.style>100);
    else assert.ok(!shown.style&&shown.properties>100&&shown.title===(key==='props'?'属性':'选择窗格'));
    assert.ok(shown.center<initial.center&&shown.paper<initial.paper);
    await t.shot(key);
    await t.click(key==='style'?'.word-style-pane '+button('关闭样式窗格'):'.office-properties '+button('关闭窗格'));
    const closed=await pane(name+' closed');assert.equal(closed.center,initial.center);
    await open(name);
    const again=await pane(name+' reopened');
    for(const k of ['properties','style','center','paper'])assert.ok(Math.abs(again[k]-shown[k])<1,k);
  }
  await open('属性窗格');assert.equal((await pane('from objects')).title,'属性');
  await open('属性窗格');assert.equal((await pane('return')).center,initial.center);
  await t.noChange();context.passed('UI-T278');
}

export const themeBook=['docx-73-south-reach-theme-schemes.docx',...book];
export async function viewTone(context){
  const {chooseWorkbenchTheme}=await import('./check-docx-visual-desktop.mjs');
  await each(context,themeBook,'t284',async(t,i)=>{
    const read=async(stage,sel=page)=>{
      const view=await context.evaluate('('+function(selector){
        const p=document.querySelector(selector);
        return {background:getComputedStyle(p).backgroundColor,authored:p.style.backgroundColor,
          theme:document.documentElement.dataset.theme,tone:document.querySelector('.office-workspace').dataset.wordPaperTone,
          ink:getComputedStyle(p.querySelector('p')).color};
      }+')('+q(sel)+')');
      t.log(stage,{view});return view;
    };
    const initial=await read('initial');assert.equal(initial.tone,'original');
    if(!i)assert.equal(initial.background,'rgb(224, 233, 244)');
    await t.view('护眼模式');
    for(const mode of ['dark','light']){
      await chooseWorkbenchTheme(context,mode);await t.idle();
      const active=await read(mode);assert.equal(active.theme,mode);assert.equal(active.tone,'warm');
      assert.equal(active.background,i?'rgb(245, 235, 207)':initial.background);
      assert.equal(active.authored,initial.authored);assert.equal(active.ink,initial.ink);
      await t.shot(mode);
    }
    await t.click('button.word-preview-button:enabled');await t.d.observe(printPaper);
    const check='.word-print-preview[open] [data-word-print-option=background]';
    if(!await context.evaluate(query(check)+'.checked'))await t.click(check);
    await t.d.observe(printPaper);const printed=await read('print',printPaper);
    assert.equal(printed.background,initial.background);await t.shot('print');
    await t.esc();await t.noChange();
    await context.reopenSavedOffice(themeBook[i],'.office-page');await t.idle();
    assert.notEqual(t.baseline.id,(await t.d.status()).id);
    const fresh=await read('reopened');assert.equal(fresh.tone,'original');
    assert.equal(fresh.background,initial.background);
    assert.equal(fresh.ink,initial.ink);await t.shot('reopen');
    await t.resume();await t.view('护眼模式');await t.view('护眼模式');
    const after=await read('restored');assert.equal(after.tone,'original');assert.equal(after.background,initial.background);
    await t.noChange();await t.shot('original');
  });
  context.passed('UI-T284');
}

export async function checkLocalWindowSplit(context){
  const t=await start(context,longBook[0],'local-window-split');
  const {d}=t,{mousePoint,call}=context;
  const options=async label=>{await t.view('拆分窗口选项');await t.click(item(label))};
  for(const axis of ['horizontal','vertical']){
    const horizontal=axis==='horizontal';
    await scroll(context,body,0);await t.idle();
    await options(horizontal?'水平拆分':'垂直拆分');
    const bar='.word-split-bar[aria-orientation='+axis+']:not([hidden])';
    await d.observe(bar);await d.observe(other+' p[data-paragraph]');await t.idle();
    const from=await mousePoint(bar),before=await panes(context,t,axis+' open');
    for(const [type,delta,buttons] of [['mousePressed',0,1],['mouseMoved',65,1],['mouseReleased',65,0]]){
      await call('Input.dispatchMouseEvent',{type,x:from.x+(horizontal?0:delta),y:from.y+(horizontal?delta:0),button:'left',buttons,clickCount:1});
    }
    const key=horizontal?'height':'width';
    const moved=await panes(context,t,axis+' drag');
    assert.ok(moved[1][key]>before[1][key]+50 && moved[0][key]<before[0][key]-50);
    await scroll(context,body,.62);await t.idle();
    const active=await panes(context,t,axis+' independent');
    assert.ok(active[0].top>1000 && Math.abs(active[1].top-moved[1].top)<3);
    const anchor=stage=>paneAnchor(context,t,body,axis+' '+stage);
    const origin=await anchor('anchor');
    await t.shot(axis);await options('取消拆分');await d.observe('.word-paired-view[hidden]');await t.idle();
    const closed=await panes(context,t,axis+' closed');assert.equal(closed[1].height,0);
    const restored=await anchor('restored');
    samePaneLocation(origin,restored);
    if(restored.height===origin.height)assert.ok(Math.abs(closed[0].top-active[0].top)<2);
    await t.noChange();
  }
  context.passed('DOCX-local-window-split');
}

export const chapter=['docx-51-heading-contents.docx'];
function chapterContents(w) {
  const fields=w.contentsTables??[];
  return fields.map(table=>table.paragraphIds.map(id=>w.blocks.find(b=>b.id===id)).filter(p=>p?.text).map(p=>[p.text,p.styleId]));
}
function chapterState(w){
  return {levels:w.blocks.filter(b=>typeof b.outlineLevel==='number'&&b.outlineLevel<9).map(p=>[p.text,p.outlineLevel]),
    body:model(w),rows:chapterContents(w),pages:geometry(w)};
}
async function chapterRefresh(context,t,from){
  const outline=from==='outline';
  await t.tabTo(outline?'word-outline':'reference');
  await t.press('更新目录');await t.d.observe('.form-popover select');
  const choices=await context.evaluate('Array.from(document.querySelectorAll(".form-popover select"),n=>[n.ariaLabel,n.value])');
  const current=await t.d.word();t.log('update '+from,{choices,rows:chapterContents(current)});
  assert.equal(choices.length,2);
  assert.ok(choices.some(([,value])=>value===current.contentsTables[0].id));
  const key='.form-popover select[aria-label="更新范围"]';
  if(await context.evaluate(query(key)+'.value')!=='all')await context.valueOf(key,'all');
  await t.shot('controls-'+from);
  await t.step('refresh '+from,()=>t.click('.form-popover button[type=submit]'),chapterState);
  return chapterContents(await t.d.word());
}
async function checkChapterPages(context,t){
  const now=await t.d.word();
  const titles=now.blocks.filter(b=>b.outlineLevel<2);
  const pages=await context.evaluate('('+function(selector,ids){
    return ids.map(id=>Array.from(document.querySelectorAll(selector)).find(n=>n.querySelector('[data-paragraph="'+id+'"]'))?.dataset.pageLabel);
  }+')('+q(page)+','+q(titles.map(b=>b.id))+')');
  assert.ok(pages.every(Boolean));
  const rows=chapterContents(now);
  t.log('printed labels',{pages,rows,titles:titles.map(b=>[b.text,b.outlineLevel])});
  assert.deepEqual(rows[0].map(([v])=>v),titles.map((b,i)=>b.text+'\t'+pages[i]));
  for(const [i,b] of titles.entries())assert.equal(rows[0][i][1],'TOC'+String(b.outlineLevel+1));
  return rows;
}
export async function chapterOrder(context){
  const t=await start(context,chapter[0],'chapter-order'),{word,d}=t;
  const before=chapterState(word),expected=[...before.body.slice(0,8),...before.body.slice(13),...before.body.slice(8,13)];
  assert.equal(word.blocks[8].text,'Check the tide board');
  assert.equal(word.blocks[13].text,'Issue access permit');
  await t.caret(8);await t.outline();
  const move=async(down,step)=>{
    const i=down?8:14;
    await t.caret(i);await t.tabTo('word-outline');
    await d.observe(action(down?'上移章节':'下移章节')+':disabled');
    await selectChapter(context,t,i,i+4);
    const name=down?'下移章节':'上移章节';
    await t.step(step,()=>t.press(name),chapterState);
    const now=await d.word();t.log(step+' contents',{rows:chapterContents(now)});
    assert.deepEqual(model(now),down?expected:before.body);
    assert.deepEqual(geometry(now),before.pages);
    assert.deepEqual(chapterContents(now),before.rows);
    const top=await context.evaluate('Array.from(document.querySelectorAll('+q('.word-outline-select[data-level="1"]')+'),n=>n.closest("summary").querySelector("p").textContent)');
    assert.deepEqual(top,(down?[13,8]:[8,13]).map(k=>word.blocks[k].text));await t.shot(step);
  };
  await move(true,'down');await move(false,'up');await move(true,'last-move');
  await t.caret(14);
  const fromOutline=await chapterRefresh(context,t,'outline');
  await t.tabTo('word-outline');await t.press('关闭大纲');await d.observe(page+'[data-word-section]');
  await checkChapterPages(context,t);
  const n=(await d.status()).cursor;
  await d.history('撤销');await t.wait(n-1);
  assert.deepEqual(chapterContents(await d.word()),before.rows);
  await t.caret(3);
  const fromReference=await chapterRefresh(context,t,'reference');
  assert.deepEqual(fromReference,fromOutline);
  assert.deepEqual(await checkChapterPages(context,t),fromOutline);
  await t.cold('reordered',chapterState);
  context.passed('UI-T298');
}

export async function chapterSection(c){
  const t=await start(c,mixed[0],'chapter-section'),{d,word}=t;
  const sections=geometry(word);
  assert.deepEqual(sections.map(row=>row.slice(0,2)),[[0,12],[12,15],[15,25]]);
  await t.caret(12);await t.outline();
  for(const i of [2,12,15]){
    await t.caret(i);await t.tabTo('word-outline');
    for(const command of ['上移章节','下移章节'])await d.observe(action(command)+':disabled');
    await t.shot('boundary-'+i);
  }
  await t.caret(6);await t.tabTo('word-outline');
  await t.step('new chapter',()=>t.press('提升到首级'),chapterState);
  const promoted=await d.word();assert.equal(promoted.blocks[6].outlineLevel,0);
  const initial=model(promoted);
  const displaced=[...initial.slice(0,2),...initial.slice(6,12),...initial.slice(2,6),...initial.slice(12)];
  const check=async(tag,expected)=>{
    const now=await d.word(),pages=geometry(now),rows=model(now);
    t.log(tag,{pages,order:now.blocks.map(b=>[b.id,b.text?.slice(0,14)])});
    assert.deepEqual(rows,expected);
    assert.deepEqual(pages,sections);
    assert.deepEqual(rows.slice(12),initial.slice(12));
    await t.shot(tag);
  };
  await t.caret(6);await t.tabTo('word-outline');
  await d.observe(action('下移章节')+':disabled');
  await t.step('up',()=>t.press('上移章节'),chapterState);await check('moved-up',displaced);
  await t.caret(2);await t.tabTo('word-outline');
  await d.observe(action('上移章节')+':disabled');
  await t.step('down',()=>t.press('下移章节'),chapterState);await check('moved-down',initial);
  await t.caret(6);await t.tabTo('word-outline');
  await t.step('up again',()=>t.press('上移章节'),chapterState);await check('final-order',displaced);
  await t.press('关闭大纲');await t.cold('section',chapterState);
  await check('reopened-section',displaced);
  c.passed('UI-T295');
}

export async function chapterHeading(c){
  const t=await start(c,chapter[0],'chapter-heading'),{d,word}=t;
  const target=word.blocks[15],before=word.blocks[13],child=word.blocks[17];
  const old=chapterContents(word);assert.equal(old[0].length,2);
  assert.equal(target.text,'Notify shift supervisor');assert.equal(child.outlineLevel,2);
  await t.caret(15);await t.view('导航窗格');await t.click('[data-word-nav-tab=outline]');await t.outline();
  const describe=async step=>{
    await t.caret(15);await t.tabTo('word-outline');
    const state=await c.evaluate('('+function(first,sub){
      const owner=id=>document.querySelector('p[data-paragraph="'+id+'"]').closest('.word-outline-group')?.dataset.wordOutlineHeading;
      const level=id=>document.querySelector('[data-word-heading="'+id+'"]')?.getAttribute('aria-level');
      const parent=id=>document.querySelector('p[data-paragraph="'+id+'"]').closest('.word-outline-group')?.parentElement.closest('.word-outline-group')?.dataset.wordOutlineHeading;
      return {owner:owner(first),parent:parent(first),level:level(first),childOf:parent(sub),childLevel:level(sub)};
    }+')('+q(target.id)+','+q(child.id)+')');
    const now=await d.word();t.log(step+' hierarchy',{state,levels:chapterState(now).levels});
    assert.deepEqual(chapterContents(now),old);
    assert.equal(now.blocks[16].text,word.blocks[16].text);assert.equal(now.blocks[17].text,child.text);
    await t.shot(step);return state;
  };
  const initial=await describe('before');
  assert.deepEqual(initial,{owner:target.id,parent:before.id,level:'2',childOf:target.id,childLevel:'3'});
  await t.step('raise',()=>t.press('提升大纲级别'),chapterState);
  const raised=await describe('promoted');assert.equal(raised.level,'1');assert.equal(raised.parent,undefined);assert.equal(raised.childOf,target.id);
  for(const cmd of ['提升到首级','提升大纲级别'])await d.observe(action(cmd)+':disabled');
  await t.step('lower',()=>t.press('降低大纲级别'),chapterState);
  assert.deepEqual(await describe('demoted'),initial);
  await t.step('body',()=>t.press('转为正文'),chapterState);
  const body=await describe('as-text');
  assert.equal(body.level,undefined);assert.equal(body.owner,before.id);assert.equal(body.childOf,before.id);assert.equal(body.childLevel,'3');
  for(const cmd of ['转为正文','降低大纲级别'])await d.observe(action(cmd)+':disabled');
  const updated=await chapterRefresh(c,t,'outline');
  await t.tabTo('word-outline');await t.press('关闭大纲');await d.observe(page+'[data-word-section]');
  assert.deepEqual(await checkChapterPages(c,t),updated);assert.equal(updated[0].length,3);
  assert.ok(!updated[0].some(([v])=>v.startsWith(target.text)));
  await t.cold('level',chapterState);c.passed('UI-T294');
}

export async function chapterJump(c){
  const name=chapter[0],t=await start(c,name,'chapter-jump'),{d}=t;
  const from=await t.caret(15);await t.outline();await t.press('转到目录');
  await d.observe(action('返回大纲编辑处'));
  const to=await d.cursor();
  assert.ok(t.word.contentsTables[0].paragraphIds.includes(to.id)&&to.visible);
  assert.equal(to.page,1);await t.shot('toc');await t.press('返回大纲编辑处');
  await d.observe(tab('word-outline')+'[aria-selected=true]');
  const restore=await d.cursor();assert.equal(restore.id,from.id);assert.equal(restore.offset,from.offset);
  await t.press('关闭大纲');await d.observe(page+'[data-word-section]');
  const closed=await d.cursor();t.log('destinations',{from,to,restore,closed});
  assert.deepEqual(closed,from);await t.shot('closed');await t.noChange();
  await c.toggleMax(false);
  const plain=await start(c,book[0],'chapter-empty');
  const saved=await plain.caret(3);await plain.outline();await plain.press('转到目录');
  const prompt='请先在引用页插入目录';
  await c.until(()=>c.evaluate('document.body.innerText.includes('+q(prompt)+')'),'missing contents hint');
  plain.log('no contents',{saved,prompt});await plain.shot('help');
  await plain.noChange();c.passed('UI-T299');
}

export async function chapterDisplay(c){
  const t=await start(c,longBook[0],'chapter-display'),{d,word}=t;
  const i=41,heading=word.blocks[i],first=word.blocks[i+1];
  const inspect=async tag=>{
    const state=await c.evaluate('('+function(title,line,viewport){
      const h=document.querySelector(title),p=document.querySelector(line);
      const box=document.querySelector(viewport),rect=box.getBoundingClientRect(),top=h.getBoundingClientRect().top-rect.top;
      const group=h.closest('.word-outline-group'),style=getComputedStyle(h.querySelector('span')??h);
      const ps=getComputedStyle(p.querySelector('span')??p);
      return {top,scroll:box.scrollTop,anchor:top>=0&&top<rect.height,open:group?.open,visible:!!p.getClientRects().length,
        text:p.textContent,height:p.offsetHeight,width:p.offsetWidth,scrollWidth:p.scrollWidth,color:style.color,
        weight:style.fontWeight,fontSize:ps.fontSize};
    }+')('+q(paragraph(heading.id))+','+q(paragraph(first.id))+','+q(body)+')');
    t.log(tag,{state});return state;
  };
  await t.caret(i);
  const original=await inspect('original');
  await t.outline();await t.caret(i);await t.tabTo('word-outline');
  const levels=select('显示级别'),choices=await c.evaluate('Array.from('+query(levels)+'.options,n=>[n.textContent,n.value])');
  t.log('choices',{choices});assert.deepEqual(choices.map(x=>x[1]),Array.from({length:10},(_,i)=>String(i+1)));
  await t.press('折叠章节');
  const folded=await inspect('folded');
  assert.ok(!folded.open&&!folded.visible&&folded.anchor);
  await t.shot('folded');
  await c.valueOf(levels,'1');await t.idle();
  const seen=await c.evaluate('Array.from(document.querySelectorAll(".word-flow p[data-paragraph]")).filter(n=>n.getClientRects().length).map(n=>n.dataset.paragraph)');
  assert.deepEqual(seen,word.blocks.filter(b=>b.outlineLevel===0).map(b=>b.id));
  assert.ok((await inspect('level1')).anchor);await t.shot('first-level');
  await c.valueOf(levels,'10');await t.idle();
  const all=await inspect('all');
  assert.ok(!all.open&&!all.visible&&all.anchor,JSON.stringify(all));
  assert.ok(Math.abs(all.top-folded.top)<2);
  await t.shot('all');await t.press('展开章节');assert.ok((await inspect('expanded')).visible);
  await c.resize(755,910);await t.idle();await t.caret(i);await t.tabTo('word-outline');
  const before=await inspect('narrow');
  const lines='只显示首行',style='显示格式';
  for(const [tag,cmd,clip,plain]of [['clip',lines,true,false],['plain-clip',style,true,true],['plain',lines,false,true],['restored',style,false,false]]){
    await t.press(cmd);const state=await inspect(tag);await t.shot(tag);
    assert.equal(state.text,before.text);assert.equal(state.color!==before.color,plain);
    if(clip)assert.ok(state.scrollWidth>state.width&&state.height<before.height);
    else assert.ok(state.height>25);
  }
  await c.resize(1790,1020);await t.idle();await t.press('关闭大纲');await d.observe(page+'[data-word-section]');
  await t.caret(i);const restored=await inspect('paper');
  for(const k of ['text','height','width','color','weight','fontSize'])assert.equal(restored[k],original[k],k);
  await t.shot('paper');await t.noChange();c.passed('UI-T296','UI-T297');
}

export const guideSample=gridSamples.slice(0,1);
export async function viewBoundaryMarks(context){
  const t=await start(context,guideSample[0],'g027'),{d}=t;
  const table=w=>w.blocks.find(b=>b.type==='table');
  const project=w=>table(w).rows.map(r=>r.cells.map(c=>[c.blocks[0]?.text,c.borders]));
  await d.clickGlyph(paragraph(table(t.word).rows[0].cells[0].blocks[0].id),2);await t.idle();await t.tabTo('table-style');
  await t.step('add solid top border',async()=>{
    await t.press('边框选项');await t.click(item('上框线'));
  },project);
  const cell=table(t.word).rows[1].cells[0];
  await d.clickGlyph(paragraph(cell.blocks[0].id),2);await t.idle();await t.tabTo('table-style');
  await t.step('clear middle cell',async()=>{
    await t.press('边框选项');await t.click(item('无框线'));
  },project);
  const history=(await d.status()).cursor;
  const inspect=async(label,container=body)=>{
    const info=await context.evaluate('('+function(selector){
      const root=document.querySelector(selector);
      const pitch=root.querySelector('[data-word-grid-pitch]');
      const sheet=root.querySelector('.office-page');
      return {grid:pitch&&getComputedStyle(pitch).backgroundImage,
        marks:selector.startsWith('.word-print')?!!root.querySelector('.word-format-mark'):!!document.querySelector('.word-format-mark'),
        scale:sheet?.getBoundingClientRect().width/sheet?.offsetWidth,
        cells:[...root.querySelectorAll('table[data-word-table] tr')].map(r=>{
          const cell=r.cells[0],real=getComputedStyle(cell),dash=getComputedStyle(cell,'::after');
          const sides=['Top','Right','Bottom','Left'];
          const stroke=cell.querySelector('[data-word-fine-stroke=top]');
          const fine=stroke&&{height:stroke.getBoundingClientRect().height,color:getComputedStyle(stroke).backgroundColor};
          return {text:cell.textContent,fine,lines:sides.map(side=>real['border'+side]),
            guides:sides.map(side=>dash.content!=='none'&&dash['border'+side+'Style']==='dashed'?parseFloat(dash['border'+side+'Width']):0)};
        })};
    }+')('+q(container)+')');
    t.log(label,{info});return info;
  };
  const print=async key=>{
    await t.click('.office-file-menu');await t.click('[role=menuitem][aria-label="打印预览"]');await d.observe(printPaper+' table');
    const paper=await inspect(key,printPaper);
    assert.ok(!paper.marks&&(!paper.grid||paper.grid==='none'));
    assert.ok(paper.cells.every(c=>c.guides.every(g=>!g)));
    await t.shot(key);const hashes=await pdfScreens(context,t,key);await t.esc();return hashes;
  };
  await t.view('100%');await t.view('表格网格线');
  const before=await inspect('off');await t.shot('off');
  assert.ok(before.grid==='none'&&!before.marks&&before.cells.every(c=>c.guides.every(g=>!g)));
  const off=await print('print-off');
  await d.clickGlyph(paragraph('word:para:00006802'),2);
  for(const mode of ['表格网格线','页面网格线','显示格式标记'])await t.view(mode);
  await d.observe('.word-format-mark');
  const on=await inspect('100%');await t.shot('on');
  assert.ok(on.grid.includes('repeating-linear-gradient')&&on.marks);
  assert.ok(on.cells[1].guides.includes(1)&&on.cells[1].lines.every(v=>v.startsWith('0px')));
  assert.ok(on.cells.some(c=>c.lines.some(v=>!v.startsWith('0px'))));
  assert.deepEqual(on.cells.map(c=>c.lines),before.cells.map(c=>c.lines));
  await context.valueOf(zoom,'135%');await t.idle();
  const big=await inspect('135%');await t.shot('zoom');
  assert.ok(big.scale/on.scale>1.34&&big.marks);assert.equal(big.grid,on.grid);
  assert.deepEqual(big.cells.map(c=>c.guides),on.cells.map(c=>c.guides));
  assert.deepEqual(big.cells.slice(1),on.cells.slice(1));
  // Zoomed pages paint the authored half-point rule over a transparent layout edge.
  assert.match(on.cells[0].lines[0],/^1px solid rgb\(0, 0, 0\)$/);
  const stroke=big.cells[0].fine;
  assert.equal(stroke.color,'rgb(0, 0, 0)');assert.ok(Math.abs(stroke.height-.5*4/3*big.scale)<.02);
  await d.clickGlyph(paragraph('word:para:00006806'),2);await t.idle();await t.shot('grid');
  assert.deepEqual(await print('print-on'),off);
  assert.equal((await d.status()).cursor,history);
  await t.cold('marks',project);context.passed('UI-G027');
}

export const markSample=['docx-38-intake-typography-log.docx'];
export async function viewCopyMarks(context){
  const {installMemoryClipboard}=await import('./docx-memory-clipboard.mjs');
  const t=await start(context,markSample[0],'e044'),{d}=t;
  const id='word:para:3810000B',p=paragraph(id),sample=w=>w.blocks.find(b=>b.id===id).text;
  const projection=w=>[w.blocks[0].text,sample(w)];
  await t.tabTo('home');await t.caret(0,2);
  await t.step('insert',()=>d.typing('验'),projection);
  const source=sample(await d.word());assert.equal(source,sample(t.word));
  // D051 has a Symbol-font W (U+F057) on the left edge of the tab.
  const text=source.replace('\uF057','Ω');assert.equal(text.length,source.length);
  const history=(await d.status()).cursor;
  const clip=await installMemoryClipboard(context);
  try{
    for(const show of [true,false]){
      await d.clickGlyph(p,2);await t.tabTo('home');await t.press('显示格式标记');
      if(show)for(const kind of ['space','tab','soft'])await d.observe('.word-format-mark[data-word-format-mark="'+kind+'"]');
      else await context.until(()=>context.evaluate('!document.querySelector(".word-format-marks,[data-word-format-target]")'),'no invisible overlay');
      const tag=show?'visible':'hidden';
      await t.shot(tag);
      for(const [kind,marker] of [['space',' '],['tab','\t'],['soft','\n']]){
        const at=text.indexOf(marker);assert.ok(at>0);
        for(const [label,from,to] of [['left',at-1,at],['right',at+1,at+2],['span',at-1,at+2]]){
          await clip.clear();
          const selected=await d.select(p,p,from,to,!show);
          await t.press('复制');
          const copied=await context.until(async()=>{const copy=await clip.read();return copy['text/plain']&&copy},'copy '+kind+label);
          const plain=copied['text/plain'];
          t.log(tag+' '+kind+' '+label,{from,to,selected,plain,expected:text.slice(from,to)});
          assert.equal(plain,text.slice(from,to));
        }
      }
      if(show){
        await t.click('.office-file-menu');await t.click('[role=menuitem][aria-label="打印预览"]');await d.observe(printPaper);
        assert.ok(await context.evaluate('!document.querySelector('+q(printPaper+' [data-word-format-mark]')+')'));
        await t.shot('preview');await t.esc();
      }
    }
  }finally{await clip.dispose()}
  assert.equal((await d.status()).cursor,history);
  await t.cold('copy',projection);context.passed('UI-E044');
}

// A split has a single active editor. Moving to the other pane transfers
// ownership of the insertion point, never a second copy of the document.
async function splitEdit(context,horizontal,native){
  const web=horizontal&&!native;
  const axis=horizontal?'horizontal':'vertical';
  const key=(native?'native-':web?'web-':'')+axis+'-edit';
  const t=await start(context,book[0],key),{d,word}=t;
  const {call,mousePoint,until,evaluate}=context;
  const options=async label=>{
    if(native)await native('拆分窗口',label);
    else{await t.view('拆分窗口选项');await t.click(item(label))}
  };
  const target=word.blocks[1],last=word.blocks.at(-1);
  const p=(root,block)=>root+' p[data-paragraph="'+block.id+'"]';
  const points=async(label,block,offset)=>{
    await t.idle();
    const point=await d.cursor();
    const editing=await evaluate(query(body)+'.contains(document.activeElement)');
    t.log(label,{point,editing});
    assert.equal(point?.id,block.id);assert.equal(point.offset,offset);assert.ok(point.visible&&editing);
  };
  if(web){await t.view('网页布局');await d.observe(flow('web'))}
  if(native){
    await options('dismiss');await t.idle();
    await d.observe('.word-paired-view[hidden]');await t.noChange();await t.shot('dismissed');
  }
  await options(horizontal?'水平拆分':'垂直拆分');
  const bar='.word-split-bar[aria-orientation='+axis+']:not([hidden])';
  await d.observe(bar);await d.observe(p(other,target));await t.idle();
  const layout=async label=>{
    const paper=await evaluate('['+query(body)+','+query(other)+'].map(v=>({web:v.querySelectorAll(".word-flow[data-word-layout=web]").length,pages:v.querySelectorAll(".office-page").length,editors:v.querySelectorAll("[data-word-paper-text][contenteditable=true]").length}))');
    t.log(label,{paper});
    assert.equal(paper[0].web,web?1:0);assert.equal(paper[1].web,web?1:0);
    assert.equal(paper[0].pages,paper[1].pages);assert.equal(paper[1].editors,0);
    assert.ok(web?paper[0].pages===1:paper[0].pages>1);
  };
  await layout('same layout');
  const from=await mousePoint(bar),first=await panes(context,t,'open');
  const coordinate=horizontal?'y':'x',size=horizontal?'height':'width';
  assert.ok(first[0][coordinate]>first[1][coordinate]);
  for(const [type,delta,buttons] of [['mousePressed',0,1],['mouseMoved',64,1],['mouseReleased',64,0]]){
    await call('Input.dispatchMouseEvent',{type,x:from.x+(horizontal?0:delta),y:from.y+(horizontal?delta:0),button:'left',buttons,clickCount:1});
  }
  await t.idle();
  const moved=await panes(context,t,'drag');
  assert.ok(moved[1][size]>first[1][size]+46&&moved[0][size]<first[0][size]-46);
  const endSide=horizontal?body:other,firstSide=horizontal?other:body;
  await scroll(context,endSide,1);await t.idle();
  await d.observe(p(endSide,last));
  const tail=horizontal?0:1;
  const edge=await panes(context,t,'bottom of viewport');
  assert.ok(edge[tail].progress>.98&&Math.abs(edge[1-tail].top-moved[1-tail].top)<3);
  // A short page in a horizontal print split can end in a full pane of
  // blank page margin. Locate the last line after verifying the true edge.
  if (horizontal&&!web) {
    await evaluate(query(p(endSide,last))+'.scrollIntoView({block:"center",behavior:"instant"});true');
    await t.idle();
  }
  const seen=await evaluate('('+function(a,b){
    return [a,b].map(selector=>{
      const n=document.querySelector(selector),r=n.getBoundingClientRect(),v=n.closest('.document-body').getBoundingClientRect();
      return {id:n.dataset.paragraph,visible:r.top<v.bottom&&r.bottom>v.top};
    });
  }+')('+q(p(endSide,last))+','+q(p(firstSide,target))+')');
  const split=await panes(context,t,'independent scroll');
  t.log('first and last',{seen});
  assert.ok(seen.every(n=>n.visible)&&split[tail].progress>.75&&Math.abs(split[1-tail].top-moved[1-tail].top)<3);
  await t.shot('extremes');
  await d.clickGlyph(p(firstSide,target),3);
  await points('active side',target,3);
  const active=await panes(context,t,'editing pane');
  assert.ok(horizontal?active[0].y<active[1].y:active[0].x>active[1].x);
  assert.ok(Math.abs(active[1].top-split[tail].top)<4);
  const insert=horizontal?'上窗':'右窗',updated=target.text.slice(0,3)+insert+target.text.slice(3);
  const expected=model(word);expected[1][1]=updated;
  const both=async(label,changed)=>{
    const value=changed?updated:target.text;
    const compare=()=>evaluate('['+query(p(body,target))+','+query(p(other,target))+'].map(p=>p?.textContent)');
    const rendered=await until(async()=>{const r=await compare();return r.every(v=>v===value)&&r},label+' same paragraph in both views');
    const current=await d.word();
    assert.deepEqual(model(current),changed?expected:model(word));assert.deepEqual(geometry(current),geometry(word));
    t.log(label,{rendered,depth:(await d.status()).cursor});await t.shot(label);
  };
  await t.edit(()=>d.typing(insert));await scroll(context,other,0);await t.idle();
  await both('synchronized',true);await layout('edited layout');
  await t.round(async(label,n)=>both(label,n===1));
  await points('before joining',target,3+insert.length);
  await options('取消拆分');await d.observe('.word-paired-view[hidden]');await t.idle();
  await points('after joining',target,3+insert.length);
  assert.equal(await evaluate(query(body)+'.querySelectorAll(".word-flow[data-word-layout=web]").length'),web?1:0);
  const joined=await panes(context,t,'joined');
  assert.ok(!joined[1].height&&joined[0].top<200);await t.shot('joined');
  await t.cold('split');
  context.passed(native?(horizontal?'UI-N298':'UI-N299'):(horizontal?'UI-L133':'UI-L134'));
}
export const webSplitEdit=c=>splitEdit(c,true);
export const verticalSplitEdit=c=>splitEdit(c,false);

export async function nativeWindowSplit(c){
  const {runNativeMenu}=await import('./check-docx-menu-pages-desktop.mjs');
  const key=process.env.MOKREW_DOCX_SCENARIO;
  const horizontal=key==='nativeWindowHorizontal';
  assert.ok(horizontal||key==='nativeWindowVertical');
  await runNativeMenu(c,key,async(press,rows)=>{
    const labels=['水平拆分','垂直拆分','取消拆分'];
    const enabled=async split=>c.until(()=>{
      const entries=rows('拆分窗口').filter(e=>e.type!=='separator');
      if(entries.length!==3)return;
      assert.deepEqual(entries.map(e=>e.route.at(-1)),labels);
      return entries[0].enabled&&entries[1].enabled&&entries[2].enabled===split&&
        entries[0].checked===(split&&horizontal)&&entries[1].checked===(split&&!horizontal);
    },'native split window state '+split);
    await splitEdit(c,horizontal,async(group,label)=>{
      await enabled(label==='取消拆分');
      await c.until(()=>c.evaluate('document.hasFocus()&&!document.getAnimations().some(a=>a.playState==="running"&&a.effect.getTiming().iterations!==Infinity)'),'stable foreground window');
      await press(group,label);
      if(label!=='dismiss')await enabled(label!=='取消拆分');
    });
  });
}
export const dualBook=[...book,...mixed];
export async function nativeWindowCompare(c){
  const {runNativeMenu}=await import('./check-docx-menu-pages-desktop.mjs');
  await runNativeMenu(c,'nativeWindowCompare',async(press,rows)=>{
    const first=await start(c,book[0],'compare-first');
    const entry=label=>rows('窗口').find(e=>e.route[1]===label);
    const compare='并排查看…',sync='同步滚动';
    await c.until(()=>entry(compare)?.enabled===false&&entry(sync)?.enabled===false,'one open file cannot be compared');
    await first.noChange();await first.shot('disabled');
    await c.toggleMax(false);
    const t=await start(c,mixed[0],'compare-second'),{d}=t;
    const readFirst=()=>c.host.runtime.dispatch('document.preview',{id:first.baseline.id});
    const current=async()=>model((await readFirst()).content.word);
    const initial=model(first.word);assert.deepEqual(await current(),initial);
    await press('窗口',compare,{[compare]:false});
    const candidate='.menu [role^=menuitem][aria-label$="'+book[0]+'"]';
    await d.observe(candidate);
    const choices=await c.evaluate('Array.from(document.querySelectorAll(".menu [role^=menuitem]"),b=>b.getAttribute("aria-label"))');
    t.log('choices',{choices});assert.equal(choices.length,1);assert.ok(choices[0].endsWith(book[0]));
    await t.shot('choices');await t.click(candidate);
    await d.observe(other+' p[data-paragraph]');await t.idle();
    const state=await panes(c,t,'paired');assert.ok(state.every(o=>o.range>200));
    await press('窗口',sync,{[sync]:false,[compare]:true});
    await c.until(()=>entry(sync)?.checked,'scroll synchronized');
    for(const [side,fraction] of [[body,.25],[other,.65],[body,1],[other,0]]){
      await scroll(c,side,fraction);
      await c.until(async()=>(await panes(c,t)).every(v=>Math.abs(v.progress-fraction)<.005),'native synchronized scroll '+fraction);
      await panes(c,t,'linked '+fraction);
    }
    await t.shot('linked');await press('窗口',sync,{[sync]:true});
    await c.until(()=>entry(sync)?.checked===false,'scroll unlinked');
    await scroll(c,other,.4);await t.idle();
    const independent=await panes(c,t,'unlinked');assert.equal(independent[0].top,0);assert.ok(independent[1].top>100);
    await t.shot('independent');
    await press('窗口',compare,{[compare]:true});await d.observe('.word-paired-view[hidden]');
    await c.until(()=>entry(sync)?.enabled===false,'single scroll restored');
    await t.noChange();assert.deepEqual(await current(),initial);
    const status=await c.host.runtime.dispatch('document.status',{id:first.baseline.id});
    assert.equal(status.dirty,false);assert.equal(status.revision,first.baseline.revision);
    assert.equal(sha(readFileSync(join(c.project,book[0]))),first.report.initial);
    await t.shot('closed');c.passed('UI-N140');
  });
}
