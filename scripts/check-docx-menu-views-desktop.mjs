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
// Resolve the real foreground application's menus via its guarded AX helper.
import assert from 'node:assert/strict';
import {runNativeMenu} from './check-docx-menu-pages-desktop.mjs';
import {setup,viewState,statusScreen} from './check-docx-status-reading-desktop.mjs';
import {book,mixed} from './check-docx-story-paper-desktop.mjs';
import {viewWeb,webObjects} from './check-docx-view-ribbon-desktop.mjs';
import {wordStoryFixtures} from './check-docx-stories-desktop.mjs';
export const noteRuleFiles=[...book,...wordStoryFixtures];
export {book,mixed,webObjects};
export const changes=['docx-25-relief-valve-review.docx'];

const paper='.document-body .office-page';
const p=b=>paper+' p[data-paragraph="'+b.id+'"]';
export async function checkNativeViews(c){
  const key=process.env.MOKREW_DOCX_SCENARIO;
  await runNativeMenu(c,key,async (press,rows)=>{
    const issue=(name,expected)=>press('视图',name,expected);
    const verify=async(name,value)=>{
      await c.until(()=>rows('视图').some(r=>r.route[1]===name&&r.checked===value),name+' '+value);
    };
    if(key==='nativeViewNoteRules')return noteRules(c,issue,verify);
    if(key==='nativeViewFlow')return viewWeb(c,issue);
    if(key==='nativeViewScreen')return statusScreen(c,issue);
    const changed=key==='nativeViewReview'||key==='nativeViewMarkup';
    const t=await setup(c,key==='nativeViewNoNote'?mixed[0]:changed?changes[0]:book[0],key,key==='nativeViewRuler'?indented:undefined);
    const act=async(name,expected)=>{
      await issue(name,expected);
      if(typeof expected?.[name]==='boolean')await verify(name,!expected[name]);
      await t.idle();
    };
    const run={nativeViewStory:story,nativeViewNote:note,nativeViewNoNote:emptyNote,nativeViewModes:modes,nativeViewPanels:panels,nativeViewRuler:ruler,nativeViewGrid:grid,nativeViewZoom:zoom,nativeViewReview:review,nativeViewMarkup:markup}[key];
    assert.ok(run,key);
    await run(c,t,act,verify,press,rows);await t.finish();
  });
}
async function select(c,t,target){
  const text=target.text.slice(0,3);
  const sel=p(target);await t.d.observe(sel);
  assert.equal(await t.d.select(sel,sel,0,3),text);
  await t.idle();return text;
}
async function modes(c,t,act,verify){
  const target=t.block('设备交接'),title=t.word.blocks[0];
  const text=await select(c,t,title);
  const base=await viewState(t,'front');assert.equal(base.selected,text);
  const boxes=async stage=>{
    const pages=await c.evaluate(`Array.from(document.querySelectorAll('.document-body .office-page[data-document-page]')).map((n,i,all)=>({
      id:n.dataset.documentPage,label:n.dataset.pageLabel,footer:n.querySelector('footer')?.innerText,
      width:n.offsetWidth,height:n.offsetHeight,
      gap:i?Math.round(n.getBoundingClientRect().top-all[i-1].getBoundingClientRect().bottom):0
    }))`);
    t.log(stage,{pages});return pages;
  };
  const original=await boxes('original');
  assert.equal(original.length,6);assert.ok(original.every((p,i)=>p.footer?.trim()&&(!i||p.gap>0)));
  await act('写作模式',{页面:true,写作模式:false});
  await t.d.observe('[data-word-writing=paper]');await verify('写作模式',true);
  const writing=await viewState(t,'writing');
  assert.equal(writing.selected,text);assert.ok(writing.rows.includes('writing'));
  await t.shot('writing');
  await t.d.press('F10','F10',121);await t.d.observe('[data-word-writing=ribbon]');
  await t.shot('writing-tools');
  await t.d.press('Escape','Escape',27);await t.d.observe('[data-word-writing=paper]');
  await t.d.press('Escape','Escape',27);
  await c.until(()=>c.evaluate('!document.querySelector("[data-word-writing]")'),'writing mode ended');
  await t.idle();const normal=await viewState(t,'after writing');
  assert.equal(normal.selected,text);assert.equal(normal.zoom,base.zoom);
  await verify('写作模式',false);
  const label=await select(c,t,target);
  await act('大纲',{页面:true,大纲:false});await t.d.observe(paper+'[data-word-layout=outline]');
  const outline=await viewState(t,'outline');assert.equal(outline.selected,label);assert.deepEqual(outline.rows,['outline']);
  const visible=()=>c.evaluate('Array.from(document.querySelectorAll(".word-flow p[data-paragraph]")).filter(n=>n.getClientRects().length).map(n=>n.dataset.paragraph)');
  const before=await visible();
  const levels=await c.evaluate('Array.from(document.querySelectorAll(".word-outline-select"),b=>[b.closest("[data-word-outline-heading]").dataset.wordOutlineHeading,b.dataset.level])');
  assert.deepEqual(levels,t.word.blocks.filter(b=>b.outlineLevel===0).map(b=>[b.id,'1']));
  await t.press('折叠章节','word-outline');
  const folded=await visible();assert.ok(t.word.blocks.slice(4,12).every(b=>before.includes(b.id)&&!folded.includes(b.id)));
  await t.shot('closed');await t.press('展开章节','word-outline');
  assert.deepEqual(await visible(),before);t.log('outline',{levels,before,folded});
  assert.equal((await t.read('after expansion')).selected,label);
  await act('页面',{页面:false,大纲:true});
  await t.d.observe(paper+'[data-word-section]');
  const back=await viewState(t,'return');assert.deepEqual(back.rows,['pages']);
  assert.equal(back.selected,label);assert.equal(back.zoom,base.zoom);
  assert.deepEqual(await boxes('restored'),original);
  await act('Web 版式',{页面:true});await t.d.observe(paper+'[data-word-layout=web]');
  assert.deepEqual((await viewState(t,'web')).rows,['web']);await t.shot('web');
  await act('页面',{'Web 版式':true});await t.d.observe(paper+'[data-word-section]');
  assert.deepEqual(await boxes('return from web'),original);
  assert.equal((await t.read('page')).selected,label);
  c.passed('UI-N041','UI-N042','UI-N043');
}
async function panels(c,t,act,verify){
  const selected=await select(c,t,t.word.blocks[0]);
  const read=async stage=>{
    await t.idle();
    const data=await c.evaluate(`(()=>{
      const dim=s=>{const n=document.querySelector(s);return [n?.offsetWidth||0,n?.offsetHeight||0]};
      return {side:dim('.office-properties'),center:dim('.office-center'),status:dim('.document-toolbar'),
        ribbon:dim('.document-ribbon'),title:document.querySelector('.office-properties .office-side-title span')?.innerText,
        focus:document.activeElement?.closest('[data-paragraph]')?.dataset.paragraph,
        visible:document.activeElement?.closest('.document-body')!=null};
    })()`);
    const state=await viewState(t,stage);
    t.log(stage,{data,state});await t.shot(stage);
    assert.equal(state.selected,selected);assert.ok(data.visible);
    return {...data,zoom:state.zoom};
  };
  const base=await read('initial');assert.ok(base.status[1]>0&&!base.side[0]);
  await act('任务窗格',{任务窗格:false,状态栏:true,显示文稿窗口面板:true});
  const side=await read('properties');assert.ok(side.side[0]>100&&side.center[0]<base.center[0]&&side.title==='属性');
  await act('任务窗格',{任务窗格:true});assert.deepEqual(await read('closed'),base);
  await act('任务窗格',{任务窗格:false});assert.deepEqual(await read('opened'),side);
  await act('显示文稿窗口面板',{显示文稿窗口面板:true});
  const hidden=await read('hidden');assert.equal(hidden.side[0],0);assert.equal(hidden.center[0],base.center[0]);
  assert.ok(hidden.ribbon[1]>0&&hidden.ribbon[1]<side.ribbon[1]&&hidden.center[1]>side.center[1]);
  await act('显示文稿窗口面板',{显示文稿窗口面板:false});assert.deepEqual(await read('panels'),side);
  await act('状态栏',{状态栏:true});
  const wider=await read('no-status');assert.equal(wider.status[1],0);assert.ok(wider.center[1]>side.center[1]);
  await act('状态栏',{状态栏:false});assert.deepEqual(await read('restore'),side);
  const labels=await t.read('labels');
  assert.equal(labels.page,'第 1 / 6');assert.equal(labels.count,'字数 3/1079');assert.equal(side.zoom,'100%');
  await verify('状态栏',true);await act('任务窗格',{任务窗格:true});assert.deepEqual(await read('returned'),base);
  c.passed('UI-N046','UI-N048','UI-N049');
}
function indented(xml){
  return xml.replace(/<w:p>(?!<w:pPr>)(?=<w:r>[\s\S]{0,130}这份测试手册)/u,
    '<w:p><w:pPr><w:ind w:left="720" w:firstLine="180"/></w:pPr>');
}
async function ruler(c,t,act){
  const axis='.word-ruler-x:not([hidden])';
  const absent=async()=>c.evaluate("!Array.from(document.querySelectorAll('.word-ruler-x,.word-ruler-y,[data-word-indent]')).some(n=>n.getClientRects().length)");
  assert.ok(await absent());
  const [heading,sub]=t.word.blocks;
  await t.place(heading,2);await act('标尺',{标尺:false});await t.d.observe(axis+' [data-word-indent=left]');
  const check=async(label,zoom)=>{
    const handles=await c.until(async()=>{
      const v=await c.evaluate(`(()=>{
        const x=document.querySelector('.word-ruler-x:not([hidden])');
        return {centimeter:parseFloat(x.querySelectorAll('[data-word-tick="cm"]')[1].style.getPropertyValue('--word-tick-position')),
          handles:Object.fromEntries(Array.from(x.querySelectorAll('[data-word-indent]:not([hidden])'),n=>[n.dataset.wordIndent,parseFloat(n.style.left)]))};
      })()`);
      return Math.abs(v.centimeter-zoom*96/2.54)<.25&&v;
    },label+' centimeter spacing');
    t.log(label,handles);await t.shot(label);return handles.handles;
  };
  const original=await check('title',1);
  await t.place(sub,2);const current=await check('indented',1);
  assert.ok(Math.abs(current.left-original.left-48)<.3);
  assert.ok(Math.abs(current.first-current.left-12)<.3);
  await c.valueOf('.word-status-tools input[data-zoom]','135%');
  const scaled=await check('zoom',1.35);
  for(const k of ['left','first','hanging'])assert.ok(Math.abs(scaled[k]-current[k]*1.35)<.4);
  await act('标尺',{标尺:true});await c.until(absent,'rulers and handles hidden');
  c.passed('UI-N050');
}
async function grid(c,t,act){
  await t.place(t.word.blocks[0],2);
  const read=async stage=>{
    const state=await c.evaluate(`(()=>{
      const pages=Array.from(document.querySelectorAll('.document-body .office-page[data-document-page]'),n=>{
        const s=getComputedStyle(n);
        return [s.backgroundImage,s.backgroundClip,n.offsetWidth,n.offsetHeight];
      });
      const cells=Array.from(document.querySelectorAll('.document-body .office-page table td'),n=>{
        const s=getComputedStyle(n);
        return [s.borderTop,s.borderLeft,n.offsetWidth,n.offsetHeight];
      });
      return {pages,cells};
    })()`);
    t.log(stage,state);await t.shot(stage);return state;
  };
  const preview=async stage=>{
    await t.click('button.word-preview-button:enabled');
    await t.d.observe('.word-print-preview[open] .word-print-paper');
    const papers=await c.evaluate(`Array.from(document.querySelectorAll('.word-print-sheets .word-print-paper'),
       n=>[getComputedStyle(n).backgroundImage,n.textContent,n.offsetWidth,n.offsetHeight])`);
    t.log(stage,{papers});await t.shot(stage);
    await t.d.press('Escape','Escape',27);await t.idle();return papers;
  };
  const initial=await read('base');assert.equal(initial.pages.length,6);
  assert.ok(initial.cells.length&&initial.cells.some(([border])=>border.includes('solid')));
  const printed=await preview('print-initial');assert.equal(printed.length,6);
  for(const [index,zoom] of [100,135].entries()){
    if(index)await c.valueOf('.word-status-tools input[data-zoom]',zoom+'%');
    const before=await read('before-'+zoom);
    await act('网格线',{网格线:false});const shown=await read('shown-'+zoom);
    assert.deepEqual(shown.cells,before.cells);
    for(const [image,clip,width,height] of shown.pages){
      assert.match(image,/repeating-linear-gradient/u);assert.equal(clip,'content-box, border-box');
      assert.ok(width>0&&height>0);
    }
    assert.deepEqual(await preview('print-'+zoom),printed);
    await act('网格线',{网格线:true});assert.deepEqual(await read('off-'+zoom),before);
  }
  c.passed('UI-N052');
}

async function zoom(c,t,act){
  const target=t.word.blocks[0];await t.place(target,2);
  const dialog='dialog.word-zoom-dialog[open]',field=dialog+' input[type=number]';
  const before=await viewState(t,'base');assert.equal(before.zoom,'100%');
  const measure=async title=>{
    const value=await c.evaluate(`(()=>{
      const d=document.querySelector('dialog.word-zoom-dialog[open]'),e=d.querySelector('input[type=number]'),sample=d.querySelector('.word-zoom-preview span');
      return {value:e.value,valid:e.checkValidity(),size:sample.hidden?null:parseFloat(sample.style.fontSize),draft:d.querySelector('output').value,
        active:d.querySelector('[role=radio][aria-checked=true]')?.ariaLabel};
    })()`);
    t.log(title,value);return value;
  };
  const preview=async value=>{
    await c.mouseClick(field);await c.evaluate('document.querySelector("dialog.word-zoom-dialog[open] input[type=number]").select()');
    await t.d.typing(String(value));await t.idle();return measure('input '+value);
  };
  const open=async()=>{
    await act('显示比例…');await t.d.observe(field);
    assert.deepEqual(await measure('opened'),{value:'100',valid:true,size:16,draft:'100%',active:'100%'});
  };
  await open();
  for(const n of [9,501]){
    const invalid=await preview(n);assert.ok(!invalid.valid&&invalid.size===null);assert.match(invalid.draft,/10.*500/u);
    await t.click(dialog+' [type=submit]');await t.d.observe(field);await t.shot('invalid-'+n);
  }
  const draft=await preview(138);assert.equal(draft.size,22.08);assert.equal(draft.draft,'138%');
  await t.shot('draft');
  await t.click(dialog+' .word-settings-footer button:first-child');
  assert.equal((await viewState(t,'cancel')).zoom,'100%');
  await open();await preview(135);await t.click(dialog+' [type=submit]');
  await c.until(()=>c.evaluate('document.querySelector(".word-status-tools input[data-zoom]").value==="135%"'),'135% applied');
  await t.place(target,3);assert.equal((await viewState(t,'confirmed')).zoom,'135%');await t.shot('confirmed');
  c.passed('UI-N060');
}
async function review(c,t,act,verify,press,rows){
  const pane='.word-local-review',active=id=>pane+' [data-change="'+id+'"][aria-pressed=true]';
  const mark=id=>'.document-body [data-word-revision="'+id+'"]';
  const state=async label=>{
    const value=await c.evaluate(`(()=>{
      const root=document.querySelector('.word-local-review');
      const body=document.querySelector('.document-body');
      const list=root?.querySelector('.word-local-review-list'),active=list?.querySelector('[aria-pressed=true]');
      const panel=root?.getBoundingClientRect(),frame=body.getBoundingClientRect();
      const area=list?.getBoundingClientRect(),row=active?.getBoundingClientRect();
      return {width:body.clientWidth,height:body.clientHeight,
        paneCount:document.querySelectorAll('.word-local-review').length,scroll:list?.scrollTop,
        aside:panel&&panel.left>=frame.right-1,below:panel&&panel.top>=frame.bottom-1,
        hit:active?.dataset.change,inView:row&&row.bottom>area.top&&row.top<area.bottom,
        selected:getSelection().toString(),layout:root?.dataset.orientation,active:root?.dataset.active,
        located:Array.from(body.querySelectorAll('[data-word-revision-located]'),n=>n.dataset.wordRevision),
        rows:root&&Array.from(root.querySelectorAll('[data-change]'),r=>r.dataset.change),
        markers:Array.from(body.querySelectorAll('[data-word-revision-visible=true]'),n=>[n.dataset.wordRevision,n.textContent])};
    })()`);
    t.log(label,value);await t.shot(label);return value;
  };
  const vertical='垂直审阅窗格',horizontal='水平审阅窗格';
  const orientation=(name,expected)=>press('审阅窗格',name,{[vertical]:expected===vertical,[horizontal]:expected===horizontal});
  const initial=await state('initial');
  await orientation(vertical);
  assert.deepEqual(rows('审阅窗格').filter(r=>r.route.length===3).map(r=>r.route[2]),[vertical,horizontal]);
  await t.d.observe(pane+'[data-orientation=vertical]');
  await t.click(pane+' [data-change="411"]');await t.d.observe(mark(411)+'[data-word-revision-located]');
  const first=await state('vertical');assert.ok(first.width<initial.width);
  assert.equal(first.selected,'Midday window 11:45');assert.equal(first.active,'411');
  assert.equal(first.paneCount,1);assert.ok(first.aside);assert.equal(first.hit,'411');assert.ok(first.inView);
  await orientation(horizontal,vertical);await t.d.observe(pane+'[data-orientation=horizontal]');
  const second=await state('horizontal');assert.ok(second.height<initial.height);
  assert.equal(first.selected,second.selected);
  assert.equal(second.paneCount,1);assert.ok(second.below);assert.equal(second.hit,'411');assert.ok(second.inView);
  assert.equal(second.scroll,first.scroll);
  const target=mark(410)+':not([data-word-revision-badge])';
  await c.evaluate('document.querySelector('+JSON.stringify(target)+').scrollIntoView({block:"center"})');
  await t.click(target);await t.d.observe(active(410));
  const fromBody=await state('body');assert.equal(fromBody.active,'410');assert.deepEqual(fromBody.located,['410']);
  await t.click(pane+' [data-change="411"]');await t.d.observe(active(411));
  assert.equal((await state('located')).selected,first.selected);
  await orientation(horizontal,horizontal);
  await c.until(()=>c.evaluate('!document.querySelector(".word-local-review")'),'active orientation toggles pane off');
  const last=await state('closed');
  assert.equal(last.height,initial.height);assert.equal(last.width,initial.width);assert.equal(last.selected,first.selected);
  assert.deepEqual((await t.d.word()).revisions,t.word.revisions);
  c.passed('UI-N047','UI-N155','UI-N156');
}
async function markup(c,t,act,verify){
  const state=async label=>{
    const value=await c.evaluate(`(()=>{
      const ids=(selector,key)=>Array.from(new Set(Array.from(document.querySelectorAll(selector)).filter(n=>n.getClientRects().length).map(n=>n.dataset[key]))).sort();
      return {mode:document.querySelector('.document-body').dataset.wordReviewMode,
        revisions:ids('.document-body [data-word-revision-visible=true]','wordRevision'),
        comments:ids('[data-word-comment-marker]','wordCommentMarker'),
        cards:ids('[data-word-comment-thread]','wordCommentThread')};
    })()`);
    const word=await t.d.word();assert.deepEqual(word.comments,t.word.comments);assert.deepEqual(word.revisions,t.word.revisions);
    t.log(label,value);await t.shot(label);return value;
  };
  const marker='[data-word-comment-marker="0"]:not([hidden])';
  await verify('标记',true);
  await t.click(marker);await t.d.observe('[data-word-comment-thread="0"]');
  const first=await state('with-comments');
  assert.ok(first.revisions.includes('411'));assert.deepEqual(first.comments,['0']);assert.deepEqual(first.cards,['0']);
  await act('标记',{标记:true});
  const hidden=await state('final');
  assert.deepEqual(hidden,{mode:'final',revisions:[],comments:[],cards:[]});
  await act('标记',{标记:false});
  const restored=await state('restored');assert.deepEqual(restored,first);
  await t.click('.document-body [data-word-revision="411"]');
  await t.to('review');
  await t.d.observe('.document-ribbon:not([hidden]) button[aria-label="接受"]:enabled');
  c.passed('UI-N058');
}
async function story(c,t,act,verify){
  const {d}=t,body=t.word.blocks[0],entry=p(body),tab='.document-ribbon:not([hidden]) ';
  const read=async key=>{
    await t.idle();
    const state=await c.evaluate(`(()=>{
      const root=document.querySelector('.document-body'),section=root.querySelector('[data-word-story-active]');
      const actual=[...root.querySelectorAll('[data-word-story]')];
      return {editing:section?.dataset.wordStory,dim:Number(getComputedStyle(document.querySelector(${JSON.stringify(entry)})).opacity),
        side:section?.closest('[data-document-page]')?.dataset.documentPage,
        boundary:actual.map(item=>getComputedStyle(item).outlineStyle),
        active:actual.filter(item=>item.hasAttribute('data-word-story-active')).length,
        selected:getSelection().toString()};
    })()`);
    t.log(key,state);await t.shot(key);return state;
  };
  const title='页眉页脚';
  await t.focus();assert.equal(await d.select(entry,entry,2,5,true),'观测站');
  const before=await read('before-story');assert.equal(before.dim,1);assert.equal(before.active,0);
  await act(title,{[title]:false});
  for(const side of ['header','footer']){
    if(side==='footer')await t.click(tab+'button[aria-label="转到页脚"]');
    await d.observe(paper+' [data-word-story='+side+'][data-word-story-active]');
    const cursor=await c.until(async()=>{const point=await d.cursor();return point?.id.includes('/'+side+'/')&&point},side+' editing position');
    t.log('boundary',{cursor});assert.equal(cursor.page,1);
    const state=await read(side);
    assert.equal(state.editing,side);assert.equal(state.side,'1');assert.equal(state.active,1);
    assert.ok(state.dim>0&&state.dim<.8);assert.equal(state.boundary.length,12);
    assert.ok(state.boundary.every(s=>s==='dashed'));
  }
  await act(title,{[title]:true});await verify(title,false);
  await c.until(()=>c.evaluate('getSelection().toString()==="观测站"'),'restored title range');
  const after=await read('after-story');assert.deepEqual(after,before);
  assert.equal(await c.evaluate('getSelection().direction'),'backward');
  c.passed('UI-N055');
}
async function note(c,t,act){
  const {d}=t;
  const marker='[data-word-note-ref="footnote:1"]';
  const ref=t.block('校准基线以复测记录为准');
  assert.ok(ref);await t.focus();
  const go=async(inside,label)=>{
    await act('脚注');
    const cursor=await c.until(async()=>{
      const point=await d.cursor();
      return point?.id===(inside?'word:footnote:1/paragraph/0':ref.id)&&point;
    },label);
    const state=await t.read(label);t.log(label+'-caret',{cursor});await t.shot(label);
    assert.equal(state.at,cursor.id);assert.equal(cursor.page,5);
    if(inside){
      assert.equal(cursor.offset,0);
      const text=await t.property(paper+' [data-word-note-key="footnote:1"]','textContent');
      assert.match(text,/Fixture note 01 records the source calibration window/);
    }
    return cursor;
  };
  await go(true,'from-heading');const back=await go(false,'back-heading');
  assert.equal(back.offset,ref.text.indexOf('。')+1);
  await d.observe(paper+' '+marker);await d.clickGlyph(p(ref),back.offset);await t.idle();
  assert.equal((await d.cursor()).offset,back.offset);
  await go(true,'from-marker');assert.deepEqual(await go(false,'back-marker'),back);
  c.passed('UI-N056');
}
function readNoteRules(selector){
  const pages=[...document.querySelectorAll(selector)];
  return pages.flatMap((p,i)=>Array.from(p.querySelectorAll('[data-word-note-key]'),entry=>{
    const key=entry.dataset.wordNoteKey;
    const bar=entry.previousElementSibling?.querySelector('.word-note-rule[data-note-separator-mark="separator"]');
    const ref=pages.map(page=>page.querySelector('[data-word-note-ref="'+key+'"]')).find(Boolean);
    const style=bar&&getComputedStyle(bar);
    return {key,page:i+1,text:entry.querySelector('.word-note-content').textContent.trim(),
      ref:ref?.textContent,back:entry.querySelector('.word-note-back').textContent,
      bounds:[entry.offsetTop,entry.offsetHeight,bar?.offsetTop,bar?.offsetWidth],
      border:style?.borderTopStyle,visibility:style?.visibility};
  }));
}
async function noteRules(c,issue,verify){
  const {collectWordPrint,checkPrintedSheets}=await import('./check-docx-print-parity-desktop.mjs');
  const label='显示脚注和尾注分隔线';
  await c.evaluate('('+collectWordPrint.toString()+')()');
  for(const [index,file] of noteRuleFiles.entries()){
    if(index)await c.toggleMax(false);
    const key='nativeViewNoteRules-'+index;
    const t=await setup(c,file,key);
    const notes=w=>[w.footnotes,w.endnotes,w.noteSpecialStories];
    const expected=Object.fromEntries(['footnote','endnote'].flatMap(type=>
      t.word[type+'s'].map(n=>[type+':'+n.id,n.text.trim()])));
    assert.deepEqual(Object.keys(expected),index?['footnote:9','endnote:11']:['footnote:1']);
    const read=async(stage,visible,printing=false)=>{
      const query=printing?'.word-print-sheets .word-print-paper':paper+'[data-document-page]';
      const result=await c.evaluate('('+readNoteRules.toString()+')('+JSON.stringify(query)+')');
      t.log(stage,{result});
      assert.equal(result.length,Object.keys(expected).length);
      assert.deepEqual(Object.fromEntries(result.map(n=>[n.key,n.text])),expected);
      for(const n of result){
        assert.ok(n.ref);assert.equal(n.back,n.ref);
        assert.equal(n.border,'solid');assert.ok(n.bounds[1]>0&&n.bounds[3]>0);
        assert.equal(n.visibility,visible?'visible':'hidden');
      }
      return result.map(({visibility,...rest})=>rest);
    };
    const print=async stage=>{
      await t.click('button.word-preview-button:enabled');
      const sheets='.word-print-sheets .word-print-paper';
      await t.d.observe('.word-print-preview[open] '+sheets);
      const preview=await read(stage,true,true);
      const count=await c.evaluate('document.querySelectorAll("'+sheets+'").length');
      const {items,hash}=await checkPrintedSheets(c,key+'-'+stage,t.report,Array.from({length:count},(_,i)=>[i+1]));
      const compact=text=>text.replace(/\s+/gu,'');
      for(const n of preview){
        const text=items[n.page-1].text.map(part=>part.s).join('');
        assert.ok(compact(text).includes(compact(n.text)),n.key);
      }
      t.log(stage+'-printed',{hash});
      await t.d.press('Escape','Escape',27);await t.idle();
      return {preview,items};
    };
    await t.focus();await verify(label,true);
    const initial=await read('initial',true);
    await issue(label,{[label]:true});await verify(label,false);
    await issue('脚注');
    const target='word:'+Object.keys(expected)[0]+'/paragraph/0';
    await c.until(async()=>(await t.d.cursor())?.id===target,'enter footnote with separator hidden');
    await t.idle();await t.shot('hidden');
    assert.deepEqual(await read('hidden',false),initial);
    const hidden=await print('print-hidden');
    await issue(label,{[label]:false});await verify(label,true);
    await t.idle();await t.shot('restored');
    assert.deepEqual(await read('restored',true),initial);
    assert.deepEqual(await print('print-restored'),hidden);
    assert.deepEqual(notes(await t.d.word()),notes(t.word));
    await t.finish();
  }
  c.passed('UI-N057');
}

async function emptyNote(c,t,act){
  await t.focus();const before=await t.d.cursor();
  assert.equal(await c.evaluate("document.querySelectorAll('.document-body [data-word-note-ref]').length"),0);
  await act('脚注');
  const message=await c.until(async()=>{
    const text=await t.property('#notice','textContent');return text?.includes('没有可定位的脚注')&&text;
  },'no available target');
  const after=await t.d.cursor();t.log('missing',{before,after,message});await t.shot('missing');
  assert.deepEqual(after,before);c.passed('UI-N056-empty');
}
