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
// Reference ribbon. Write through visible Electron controls and verify the live
// AST, history, native package, and the reopened tree copy independently.
import assert from 'node:assert/strict';
import {strFromU8} from 'fflate';
import {setup} from './check-docx-region-transfer-desktop.mjs';
import {probe} from './check-docx-page-geometry-desktop.mjs';
import {bibliographyFixtures as citationFixtures,bibliographyResults} from './docx-bibliography-cases.mjs';
export {citationFixtures};
import {captionChapters} from './docx-caption-note-cases.mjs';
import {clickWordRibbon} from './docx-ribbon-controls.mjs';

const D008='docx-01-operations-handbook.docx',D023='docx-12-footnotes-across-pages.docx';
const D080='docx-49-reference-handbook.docx',D082='docx-51-heading-contents.docx',D083='docx-52-caption-note-register.docx';
export const chapterFixtures=[D083];
export const tocFixtures=[D082,D008],levelFixtures=[D082],footFixtures=[D023],endFixtures=[D083];
export const noteFixtures=[D008],captionFixtures=[D083,D008],xrefFixtures=[D008,D080,D083];
const ribbon='.document-ribbon:not([hidden]) ',button=name=>'button[aria-label="'+name+'"]';
const tab=id=>ribbon+'[data-office-tab="'+id+'"]',item=label=>'[role^=menuitem][aria-label="'+label+'"]';
const paper='.document-body .office-page',para=id=>paper+' p[data-paragraph="'+id+'"]';
const modal='dialog.word-settings[open]',form='.form-popover form';
const input=key=>modal+' [name="'+key+'"]',submit=panel=>panel+' button[type=submit]';
const unpack=(data,path='word/document.xml')=>strFromU8(data[path]);
const main=/^(?:word\/(?:document|settings|styles|numbering)\.xml|word\/_rels\/document\.xml\.rels|\[Content_Types\]\.xml)$/u;
const noteParts=/^(?:word\/(?:document|settings|footnotes|endnotes|styles)\.xml|word\/_rels\/document\.xml\.rels|\[Content_Types\]\.xml)$/u;
async function begin(context,name,tag,prepareCopy){
  const d=await setup(context,name,tag,prepareCopy);
  const {evaluate,until,mouseClick}=context;
  const paint=()=>evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
  const click=async node=>{
    await d.observe(node);
    await until(()=>evaluate('('+function(selector){
      const e=document.querySelector(selector);
      if(!e||e.disabled||!e.getClientRects().length)return false;
      const b=e.getBoundingClientRect();
      return e.contains(document.elementFromPoint(b.x+b.width/2,b.y+b.height/2));
    }+')('+JSON.stringify(node)+')'),'reachable '+node);
    await mouseClick(node);await paint();
  };
  const escape=async selector=>{
    await d.press('Escape','Escape',27);
    await until(()=>evaluate('!document.querySelector('+JSON.stringify(selector)+')'),'closed '+selector);await paint();
  };
  const point=async(p,from=2,to=from)=>{
    const node=para(p.id);
    await d.clickGlyph(node,from);
    return d.select(node,node,from,to);
  };
  const reference=async()=>{
    if(!await evaluate('document.querySelector('+JSON.stringify(tab('reference'))+').ariaSelected==="true"'))await click(tab('reference'));
  };
  const press=async label=>{
    await reference();await clickWordRibbon(context,button(label)+':enabled');await paint();
  };
  const history=async(n,label,fn,project)=>{
    const before=project(await d.word());
    await fn();await d.count(n);await paint();
    const after=project(await d.word());
    await d.step(label,{before,after});
    assert.notDeepEqual(after,before);
    await d.back('撤销',n-1);assert.deepEqual(project(await d.word()),before);
    await d.back('重做',n);assert.deepEqual(project(await d.word()),after);
    return after;
  };
  const values=()=>evaluate(`Object.fromEntries(Array.from(document.querySelectorAll('dialog.word-settings[open] [name]'),f=>[f.name,f.type==='checkbox'?f.checked:f.value]))`);
  await reference();
  await d.step('file tree and reference ribbon',{name,view:await evaluate('({width:innerWidth,height:innerHeight,dock:document.querySelector(".document-body").closest(".dock").offsetWidth,pages:document.querySelectorAll(".document-body .office-page").length})')});
  return {...d,click,escape,pressTool:press,point,paint,historyStep:history,values,reference};
}

async function noteFlow(context,foot){
  const {evaluate,until,shot,passed}=context;
  const type=foot?'footnote':'endnote',kind=type+'s',other=foot?'endnotes':'footnotes',title=foot?'脚注':'尾注';
  const tag=foot?'t211-213':'t214-216';
  const d=await begin(context,foot?D023:D083,tag);
  const base=d.original,first=base.blocks[1],text=foot?'脚注记录':'尾注记录';
  const source=w=>[...w[kind],...w[other]].map(n=>[n.id,n.paragraphId,n.text.slice(0,35),n.text.length]);
  const added=w=>w[kind].find(n=>!base[kind].some(item=>item.id===n.id));
  const position=()=>evaluate(`(()=>{
    const active=getSelection(),anchor=active?.anchorNode,el=anchor?.nodeType===1?anchor:anchor?.parentElement;
    const body=document.querySelector('.document-body').getBoundingClientRect();
    const note=el?.closest('[data-word-note-key]');
    const p=el?.closest('[data-paragraph]');
    if(!p||!active.isCollapsed)return {};
    const page=e=>Number(e.closest('[data-document-page]').dataset.documentPage);
    const ref=[...p.querySelectorAll('[data-word-note-ref]')].find(m=>{
      const r=active.getRangeAt(0).cloneRange();
      if(r.comparePoint(m,0)<0)return false;
      r.setEndBefore(m);return !r.toString().replace(/[\u200b\ufeff]/g,'');
    });
    const rect=(ref??note??p).getBoundingClientRect();
    return {id:note?.dataset.wordNoteKey??ref?.dataset.wordNoteRef,page:page(p),story:note?'note':'reference',visible:rect.bottom>=body.top&&rect.top<=body.bottom};
  })()`);
  const at=async key=>until(async()=>{const state=await position();return state.id===key&&state.visible&&state},'caret at '+key);
  const step=async(direction,key,boundary=false)=>{
    const before=await d.status();
    await d.pressTool(direction+title);
    const message=boundary?await until(()=>evaluate('document.querySelector("#notice")?.textContent'),'note boundary'):undefined;
    if(boundary)assert.equal(message,direction==='上一条'?'已到第一条注释。':'已到最后一条注释。');
    const pos=await at(key);
    await d.step(direction+title,{pos,message});
    assert.equal((await d.status()).revision,before.revision);
    return pos;
  };
  const navigate=async(a,b)=>{
    await d.point(first,1);
    const start=await step('下一条',a);
    const last=await step('下一条',b);
    assert.equal(last.story,foot?'reference':'note');
    if(foot)assert.ok(last.page>start.page);
    await step('下一条',b,true);await shot(tag+'-last');
    assert.deepEqual(await step('上一条',a),start);
    await step('上一条',a,true);await shot(tag+'-first');
    if(foot){
      await step('下一条',b);
      const marker='a[data-word-note-ref="'+b+'"]',body='a[data-word-note-back="'+b+'"]';
      for(const [from,to] of [[marker,body],[body,marker]]){
        await scroll(d,context,from);await d.click(from);
        await until(()=>evaluate('document.activeElement===document.querySelector('+JSON.stringify(to)+')'),'focus follows '+to);
        await d.step('follow note link',{from,to});
      }
      await d.count(0);
    }
  };
  if(foot)await navigate('footnote:1','footnote:2');
  await d.point(first,5);
  await d.pressTool('插入'+title);await d.count(1);
  const note=added(await d.word()),key=type+':'+note.id;
  assert.equal(note.paragraphId,first.id);
  const ref='[data-word-note-ref="'+key+'"]',back='[data-word-note-back="'+key+'"]';
  const inspect=async label=>{
    const frame=await evaluate('('+function(key){
      const page=e=>Number(e.closest('[data-document-page]').dataset.documentPage);
      const marker=document.querySelector('[data-word-note-ref="'+key+'"]');
      const back=document.querySelector('[data-word-note-back="'+key+'"]');
      const entries=[...document.querySelectorAll('[data-word-note-key="footnote:2"]')];
      return {marker:marker.textContent,number:back.textContent,page:page(marker),notePage:page(back),
        last:page([...document.querySelectorAll('.document-body .office-page')].at(-1)),align:getComputedStyle(marker).verticalAlign,
        continued:entries.filter(e=>e.hasAttribute('data-word-footnote-continuation')).length,pages:entries.map(page),
        long:entries.map(e=>e.querySelector('.word-note-content').textContent).join('')};
    }+')('+JSON.stringify(key)+')');
    const {long,...info}=frame;
    await d.step(label,{key,...info,length:long.length});
    assert.equal(frame.marker,foot?'1':'i');assert.equal(frame.number,frame.marker);
    assert.equal(frame.align,'super');assert.equal(frame.notePage,foot?frame.page:frame.last);
    if(foot){
      assert.ok(frame.continued>0&&new Set(frame.pages).size>1);
      for(const term of ['START-OF-LONG-NOTE.','END-OF-LONG-PARAGRAPH.','Continuation paragraph 5.','END-OF-LONG-NOTE.'])assert.equal(long.split(term).length,2);
    }
    return info;
  };
  assert.equal((await at(key)).story,'note');
  const originalLayout=await inspect('insert');await shot(tag+'-insert');
  await d.typing(text);await d.count(2);await d.paint();
  const final=await d.word();assert.ok(added(final).text.includes(text));
  await d.step('paper note input',{collection:source(final)});
  await d.back('撤销',1);assert.ok(!added(await d.word()).text.includes(text));
  await d.back('撤销',0);assert.deepEqual(source(await d.word()),source(base));
  await until(()=>evaluate('!document.querySelector('+JSON.stringify(ref+','+back)+')'),'clear old note marks');
  await d.back('重做',1);assert.ok(added(await d.word()));
  await d.back('重做',2);assert.deepEqual(source(await d.word()),source(final));
  await evaluate('document.querySelector('+JSON.stringify(back)+').scrollIntoView({block:"center"})');
  await d.click(back);await until(()=>evaluate('document.activeElement.dataset.wordNoteRef==='+JSON.stringify(key)),'back to reference');
  await d.step('return to marker',{key});await shot(tag+'-back');
  if(!foot)await navigate(key,'endnote:7');
  const bytes=await d.save(noteParts);
  assert.ok(unpack(bytes,'word/'+kind+'.xml').includes(text));
  const reopened=await d.word();assert.deepEqual(source(reopened),source(final));
  assert.equal(reopened.blocks[1].text,first.text);
  for(const group of [kind,other])for(const old of base[group])assert.equal(reopened[group].find(n=>n.id===old.id).text,old.text);
  assert.deepEqual(await inspect('cold open'),originalLayout);
  passed(...(foot?['UI-T211','UI-T212','UI-T213']:['UI-T214','UI-T215','UI-T216']));
}
export const checkRibbonFootnotes=context=>noteFlow(context,true);
export const checkRibbonEndnotes=context=>noteFlow(context,false);

const contents=w=>(w.contentsTables??[]).map(t=>({instruction:t.instruction,settings:t.headingOptions,leader:t.leader,right:t.alignRight,
  rows:w.blocks.filter(b=>t.paragraphIds.includes(b.id)&&b.text?.trim()).map(b=>({title:b.text.split('\t')[0],value:b.text,style:b.styleId,indent:b.paragraphFormat?.indentLeft}))}));
const indexBlocks=(w,t)=>w.blocks.filter(b=>t.paragraphIds.includes(b.id)&&b.text?.trim());
const titleOf=rows=>rows.map(r=>r.title);
async function updateToc(context,d,id,scope){
  await d.pressTool('更新目录');
  await d.observe(form+' [aria-label=更新范围]');
  await context.valueOf(form+' [aria-label=目录]',id);
  await context.valueOf(form+' [aria-label=更新范围]',scope);
  await d.click(submit(form));await context.waitForForm();
}
export async function checkRibbonToc(context){
  const {evaluate,until,shot,toggleMax,passed}=context;
  for(const [i,name] of tocFixtures.entries()){
    if(i)await toggleMax(false);
    const tag=i?'t206-D008':'t206-207-D082';
    const d=await begin(context,name,tag),b=d.original;
    const place=b.blocks[i?1:6],headings=b.blocks.filter(p=>p.type==='paragraph'&&p.outlineLevel<3);
    const menu=async()=>{
      await d.pressTool('目录');await d.observe(item('自定义目录'));
      const choices=await evaluate('Array.from(document.querySelectorAll("[role^=menuitem]"),e=>[e.ariaLabel,e.disabled])');
      await d.step('contents gallery',{choices});
      for(const label of ['1 级目录','2 级目录','3 级目录','自定义目录'])assert.ok(choices.some(([n])=>n===label));
    };
    const custom=async()=>{
      await menu();await d.click(item('自定义目录'));await d.observe(input('depth'));
    };
    await d.point(place);await menu();await shot(tag+'-gallery');
    await d.click(item('自定义目录'));await d.observe(input('depth'));
    await d.fill('pages',false);
    await d.observe(input('right')+':disabled');await d.observe(input('leader')+':disabled');
    await d.step('cancel',{values:await d.values()});await d.escape(modal);
    await d.count(0);assert.deepEqual(contents(await d.word()),contents(b));assert.equal((await d.status()).dirty,false);
    await d.point(place);await menu();
    const preset=await d.historyStep(1,'three-level preset',()=>d.click(item('3 级目录')),contents);
    const k=b.contentsTables?.length??0;
    assert.equal(preset.length,k+1);
    assert.deepEqual(titleOf(preset[k].rows),headings.map(h=>h.text));
    const selected=async()=>{
      const w=await d.word(),first=indexBlocks(w,w.contentsTables[k])[0];
      await d.select(para(first.id),para(first.id),1,1);
      await custom();
      const values=await d.values();
      await d.step('read existing settings',{values});
      assert.equal(values.depth,'3');assert.equal(values.pages,true);assert.equal(values.links,true);
      return values;
    };
    await selected();
    if(!i){
      await d.click(modal+' [aria-label="样式映射"]');await d.fill('style-Subtitle','2');
      const preview=await evaluate('Array.from(document.querySelectorAll("dialog .word-contents-preview > div"),r=>[r.firstElementChild.textContent,r.style.paddingInlineStart])');
      await d.step('mapped preview',{preview});
      const mapped=b.blocks[2];
      assert.deepEqual(preview.map(r=>r[0]),[mapped,...headings].map(h=>h.text));
      assert.equal(preview[0][1],'14pt');
      await shot('t207-preview');
      const rebuilt=await d.historyStep(2,'subtitle mapped to second level',d.submit,contents);
      assert.deepEqual(rebuilt[0],preset[0]);
      assert.deepEqual(titleOf(rebuilt[k].rows),preview.map(r=>r[0]));
      assert.deepEqual(rebuilt[k].rows.map(r=>r.style),['TOC2',...headings.map(h=>'TOC'+(h.outlineLevel+1))]);
      const values=await selected();
      assert.equal(values['style-Subtitle'],'2');
    }
    await shot(tag+'-settings');await d.escape(modal);
    const final=contents(await d.word());
    const bytes=await d.save(main);
    assert.ok(unpack(bytes).includes('PAGEREF '));
    const cold=await d.word();assert.deepEqual(contents(cold),final);
    if(!i){
      const entries=indexBlocks(cold,cold.contentsTables[k]);
      const render=await evaluate('('+function(ids){
        return ids.map(id=>{
          const p=document.querySelector('.document-body p[data-paragraph="'+id+'"]');
          const a=p.querySelector('a[data-word-bookmark-ref]');
          return [a.dataset.wordBookmarkRef,a.getBoundingClientRect().x];
        });
      }+')('+JSON.stringify(entries.map(e=>e.id))+')');
      await d.step('reopened entries',{render});
      assert.ok(render[0][1]>render[1][1]);assert.ok(Math.abs(render[0][1]-render[2][1])<1);
      const target=headings.at(-1),link=para(entries.at(-1).id)+' a[data-word-bookmark-ref]';
      await d.click(link);
      await until(()=>evaluate('(()=>{const b=document.querySelector('+JSON.stringify(para(target.id))+').getBoundingClientRect();return b.y>=0&&b.y<innerHeight/2})()'),'TOC link reaches third-level heading');
      await d.step('jump',{target:target.text});await shot('t207-jump');
    }
  }
  passed('UI-T206','UI-T207');
}
export async function checkRibbonLevels(context){
  const {evaluate,shot,passed,until}=context;
  const d=await begin(context,D082,'t210'),b=d.original;
  const chapter=b.blocks[8],body=b.blocks[9];
  const heading=p=>'.word-heading-tree [data-word-heading="'+p.id+'"]';
  const menu=async(label,expected)=>{
    await d.pressTool('目录级别');await d.observe(item('不收录'));
    const checked=await evaluate('Array.from(document.querySelectorAll("[role=menuitemradio][aria-checked=true]"),el=>el.ariaLabel)');
    await d.step(label,{checked});assert.deepEqual(checked,expected);await shot('t210-'+label);
  };
  const projection=w=>[chapter,body].map(p=>w.blocks.find(r=>r.id===p.id).outlineLevel??9);
  await d.click(tab('layout'));
  if(!await evaluate('!!document.querySelector("[data-word-nav-tab=outline]")?.offsetWidth'))await d.click(ribbon+button('章节导航'));
  await d.click('[data-word-nav-tab=outline]');await d.observe(heading(chapter)+'[aria-level="1"]');
  await d.point(body);await menu('body',['不收录']);await d.escape(item('不收录'));
  await d.point(chapter);await menu('heading',['第 1 级']);await d.escape(item('不收录'));
  await d.select(para(chapter.id),para(body.id),1,5,true);await menu('mixed',[]);
  const assign=await d.historyStep(1,'both to level 2',()=>d.click(item('第 2 级')),projection);
  assert.deepEqual(assign,[1,1]);
  for(const p of [chapter,body])await d.observe(heading(p)+'[aria-level="2"]');
  const rows=await d.historyStep(2,'refresh both',()=>updateToc(context,d,b.contentsTables[0].id,'all'),contents);
  for(const p of [chapter,body])assert.ok(rows[0].rows.some(r=>r.title===p.text&&r.style==='TOC2'));
  await d.point(body);await menu('level-two',['第 2 级']);
  const removed=await d.historyStep(3,'body excluded',()=>d.click(item('不收录')),projection);
  assert.deepEqual(removed,[1,9]);
  await until(()=>evaluate('!document.querySelector('+JSON.stringify(heading(body))+')'),'excluded paragraph leaves navigation');
  await d.observe(heading(chapter)+'[aria-level="2"]');
  const id=(await d.word()).contentsTables[0].id;
  const final=await d.historyStep(4,'refresh after exclusion',()=>updateToc(context,d,id,'all'),contents);
  assert.ok(!titleOf(final[0].rows).includes(body.text));assert.ok(titleOf(final[0].rows).includes(chapter.text));
  await d.save(main);
  assert.deepEqual(contents(await d.word()),final);assert.deepEqual(projection(await d.word()),removed);
  passed('UI-T210');
}

const noteInfo=w=>({foot:(w.footnotes??[]).map(n=>[n.id,n.paragraphId,n.text]),end:(w.endnotes??[]).map(n=>[n.id,n.paragraphId,n.text]),
  numbering:w.sections.map(s=>s.noteNumbering??null)});
const conversion=modal+'[aria-label="转换注释"]';
const noteInsert=modal+' [data-word-insert]';
export async function checkRibbonNoteOptions(context){
  const {evaluate,shot,passed}=context;
  const d=await begin(context,D008,'t218'),b=d.original;
  const open=async()=>{
    await d.point(b.blocks[1],4);await d.pressTool('脚注和尾注');await d.observe(input('footnoteStart'));
  };
  await open();const before=await d.status();
  await d.observe(submit(modal)+':disabled');await d.observe(noteInsert+':enabled');
  await d.step('defaults',{values:await d.values()});
  await d.click(modal+' [aria-label=尾注]');await d.observe(input('endnoteStart'));await shot('t218-end');
  await d.click(modal+' '+button('转换…'));await d.observe(conversion);
  const options=await evaluate('Array.from(document.querySelectorAll('+JSON.stringify(conversion+' option')+'),o=>[o.value,o.disabled])');
  await d.step('conversion options',{options});assert.deepEqual(options,[['footnote',false],['endnote',true],['swap',true]]);
  await shot('t218-convert');await d.escape(conversion);
  await d.observe(modal);await d.fill('endnoteStart','6');await d.escape(modal);
  assert.equal((await d.status()).revision,before.revision);await d.count(0);
  assert.deepEqual(noteInfo(await d.word()),noteInfo(b));
  await open();await d.fill('footnoteStart','4');
  await d.observe(submit(modal)+':enabled');await shot('t218-apply');
  const applied=await d.historyStep(1,'apply numbering only',d.submit,noteInfo);
  assert.deepEqual(applied.foot,noteInfo(b).foot);assert.deepEqual(applied.end,[]);
  assert.equal(applied.numbering[0].footnote.start,4);
  await open();assert.equal((await d.values()).footnoteStart,'4');
  await d.click(modal+' [aria-label=尾注]');
  const created=await d.historyStep(2,'insert one endnote',()=>d.click(noteInsert),noteInfo);
  assert.equal(created.end.length,1);assert.deepEqual(created.foot,applied.foot);
  const key='endnote:'+created.end[0][0];
  await d.observe('[data-word-note-ref="'+key+'"]');
  const files=await d.save(noteParts);
  assert.match(unpack(files,'word/document.xml'),/w:footnotePr[\s\S]*?w:numStart w:val="4"/u);
  assert.deepEqual(noteInfo(await d.word()),created);
  passed('UI-T218');
}

async function pageBreak(context,d,p,n){
  await d.point(p,4);await d.click(tab('insert'));
  return d.historyStep(n,'insert page break',()=>clickWordRibbon(context,button('分页符')+':enabled'),
    w=>w.blocks.find(b=>b.id===p.id).text);
}
export async function checkRibbonRefresh(context){
  const {shot,evaluate,until,toggleMax,passed}=context;
  for(const [i,name] of tocFixtures.entries()){
    if(i)await toggleMax(false);
    const tag=i?'t209-D008':'t209-D082';
    const d=await begin(context,name,tag),b=d.original;
    const heading=b.blocks[i?12:13],earlier=b.blocks[i?4:9];
    const pageOf=()=>evaluate('Number(document.querySelector('+JSON.stringify(para(heading.id))+').closest("[data-document-page]").dataset.documentPage)');
    let n=0;
    for(const block of i?[b.blocks[0],b.blocks[1]]:[b.blocks[6]]){
      await d.point(block);await d.pressTool('目录');
      await d.historyStep(++n,'insert second table',()=>d.click(item('2 级目录')),contents);
    }
    const both=contents(await d.word());
    assert.equal(both.length,2);
    await d.point(heading,1);
    const newText=await d.historyStep(++n,'rename heading',()=>d.typing('改'),w=>w.blocks.find(p=>p.id===heading.id).text);
    assert.equal(newText,heading.text.slice(0,1)+'改'+heading.text.slice(1));
    const page=await pageOf();
    await pageBreak(context,d,earlier,++n);
    await until(async()=>await pageOf()===page+1,'heading moves one page');
    await d.step('heading moved',{from:page,to:await pageOf(),newText});
    const table=async()=>(await d.word()).contentsTables[0].id;
    const request=async mode=>updateToc(context,d,await table(),mode);
    const numbered=await d.historyStep(++n,'page numbers only',()=>request('pages'),contents);
    assert.deepEqual(numbered[1],both[1]);
    assert.deepEqual(titleOf(numbered[0].rows),titleOf(both[0].rows));
    assert.ok(numbered[0].rows.some(r=>r.value.endsWith('\t'+(page+1))));
    await shot(tag+'-pages');
    const all=await d.historyStep(++n,'entire table',()=>request('all'),contents);
    assert.deepEqual(all[1],both[1]);
    const row=all[0].rows.filter(r=>r.title===newText);
    assert.equal(row.length,1);assert.ok(row[0].value.endsWith('\t'+(page+1)));
    const repeated=async scope=>{
      const before=await d.status();
      await request(scope);await d.paint();
      const current=await d.status(),expected=contents(await d.word());
      assert.deepEqual(expected,all);
      assert.equal(new Set(titleOf(expected[0].rows)).size,expected[0].rows.length);
      await d.step('repeat '+scope,{delta:current.cursor-before.cursor,tables:expected});
      if(current.cursor!==before.cursor){
        await d.back('撤销',n);assert.deepEqual(contents(await d.word()),all);
        await d.back('重做',++n);assert.deepEqual(contents(await d.word()),all);
      }
    };
    await repeated('all');await repeated('pages');
    const bytes=await d.save(main);
    assert.equal((unpack(bytes).match(/<w:docPartGallery w:val="Table of Contents"/gu)??[]).length,2);
    assert.deepEqual(contents(await d.word()),all);
    await d.step('two tables reopened',{tables:all});
  }
  passed('UI-T209');
}

const captions=w=>w.blocks.filter(p=>p.styleId==='Caption').map(p=>({text:p.text,fields:p.runs.filter(r=>r.field).map(r=>r.field)}));
async function scroll(d,context,selector){
  await d.observe(selector);
  await context.evaluate('document.querySelector('+JSON.stringify(selector)+').scrollIntoView({block:"center"})');
  await d.paint();
}
export async function checkChapterCaption(context){
  const {evaluate,shot,passed}=context;
  const d=await begin(context,D083,'chapter-caption',captionChapters);
  const point=n=>d.point(d.original.blocks.find(b=>b.id==='word:para:B000000'+n));
  const preview=()=>evaluate('document.querySelector("dialog .word-settings-preview").textContent');
  const fields=w=>w.fields.map(f=>[f.instruction,f.result,f.href]);
  let step=0;
  const add=async(n,text,number)=>{
    await point(n);
    await d.pressTool('题注');await d.observe(input('restartLevel'));
    await d.fill('restartLevel','1');await d.fill('text',text);
    const value=await preview();
    assert.equal(value,'图 '+number+' — '+text);
    await d.historyStep(++step,'insert '+value,d.submit,captions);
    assert.ok(captions(await d.word()).some(c=>c.text===value && c.fields[0]==='SEQ 图 \\s 1 \\* ARABIC'));
  };
  await add(3,'首图',1);await add(4,'次图',2);await add(6,'末图',1);
  const ref=async(n,mode,expected)=>{
    await point(n);await d.pressTool('交叉引用');await d.fill('kind','caption');
    const target=await evaluate('Array.from(document.querySelector("dialog [name=target]").options).find(o=>o.textContent.endsWith("次图")).value');
    await d.fill('target',target);await d.fill('mode',mode);
    await shot('chapter-'+mode);
    await d.historyStep(++step,'reference '+mode,d.submit,fields);
    const entry=(await d.word()).fields.find(f=>f.paragraphId==='word:para:B000000'+n);
    assert.equal(entry.result,expected);assert.ok(entry.href.startsWith('#'));
  };
  await ref(7,'captionNumber','2');await ref(8,'text','图 2 — 次图');
  await ref('A','labelNumber','图 2');await ref('B','description','次图');await ref('C','page','1');
  await add(2,'新增图',1);
  const values=await d.historyStep(++step,'renumber and update refs',()=>d.command('更新所有正文域'),fields);
  assert.deepEqual(values.map(v=>v[1]),['1','2','3','1','3','图 3 — 次图','图 3','次图','1']);
  const disk=await d.save(main);
  assert.equal((unpack(disk).match(/SEQ 图 \\s 1/gu)??[]).length,4);
  const live=await d.word();
  assert.deepEqual(fields(live),values);
  const marks=live.fields.filter(f=>f.href).map(f=>live.bookmarks.find(b=>b.name===f.href.slice(1)));
  assert.deepEqual(marks.map(b=>[b.startOffset,b.endOffset]),[[2,3],[0,8],[0,3],[6,8],[0,8]]);
  assert.ok(marks.every(b=>b.startParagraphId===marks[0].startParagraphId&&b.endParagraphId===b.startParagraphId));
  assert.match(live.fields.at(-1).instruction,/^PAGEREF /u);
  passed('WC-119 WC-120');
}

export async function checkRibbonCaption(context){
  const {evaluate,shot,passed,toggleMax,mouseClick}=context;
  for(const [i,name] of captionFixtures.entries()){
    if(i)await toggleMax(false);
    const tag='t222-'+(i?'D008':'D083');
    const d=await begin(context,name,tag),b=d.original;
    const picture=paper+' [data-word-picture]',table=paper+' table[data-word-table]';
    const open=async(type,expected)=>{
      await d.pressTool('题注');await d.observe(input('label'));
      const values=await d.values();
      const disabled=await evaluate('document.querySelector('+JSON.stringify(input('placement'))+').disabled');
      const preview=await evaluate('document.querySelector("dialog .word-settings-preview").textContent');
      await d.step(type+' defaults',{values,disabled,preview});
      assert.equal(values.label,type==='table'?'表':'图');
      assert.equal(values.placement,type==='table'?'before':'after');
      assert.equal(disabled,type==='empty');assert.equal(preview,expected);
      await shot(tag+'-'+type);
    };
    await d.point(b.blocks[1],0);
    await open('empty','图 1');await d.escape(modal);await d.count(0);
    await scroll(d,context,picture);await mouseClick(picture);await d.observe(picture+'[data-selected]');
    await open('picture','图 1');await d.fill('text','设备示意');
    await d.historyStep(1,'caption below picture',d.submit,captions);
    const image=await d.word();
    const position=image.blocks.findIndex(p=>p.text==='图 1 — 设备示意');
    assert.ok(position>0);assert.equal(image.blocks[position-1].type,'image');assert.equal(image.blocks[position-1].drawingId,b.blocks.find(p=>p.type==='image').drawingId);
    await scroll(d,context,table);
    await d.clickGlyph(table+' :is(td,th) p:first-child',1);
    await open('table','表 1');await d.fill('text','记录单');
    const final=await d.historyStep(2,'caption above table',d.submit,captions);
    const current=await d.word(),idx=current.blocks.findIndex(p=>p.type==='table');
    assert.equal(current.blocks[idx-1].text,'表 1 — 记录单');
    assert.ok(current.fields.some(f=>/^SEQ 表\b/u.test(f.instruction)||f.instruction.startsWith('SEQ 表 ')));
    assert.ok(current.fields.some(f=>f.instruction.startsWith('SEQ 图 ')));
    const bytes=await d.save(main);assert.ok(unpack(bytes).includes('SEQ 表 '));
    const cold=await d.word();assert.deepEqual(captions(cold),final);
    assert.deepEqual(cold.blocks.map(b=>b.type),current.blocks.map(b=>b.type));
  }
  passed('UI-T222');
}

export async function checkRibbonXref(context){
  const {evaluate,until,shot,call,toggleMax,passed}=context;
  for(const [index,name] of xrefFixtures.entries()){
    if(index)await toggleMax(false);
    const tag=['t225-D008','t225-226-D080','t226-D083'][index],d=await begin(context,name,tag),b=d.original;
    const dest=b.blocks[index===2?9:4],node=para(dest.id);
    const targets=()=>evaluate('Array.from(document.querySelectorAll("dialog [name=target] option"),o=>[o.value,o.textContent]).filter(a=>a[0])');
    const open=async at=>{
      await d.point(dest,at);await d.pressTool('交叉引用');await d.observe(input('target'));
    };
    if(index<2){
      await open(2);const initial=await d.values();
      assert.equal(initial.kind,'list');assert.equal(initial.mode,'page');assert.equal(initial.target,'');
      assert.equal(initial.link,true);
      await d.observe(submit(modal)+':disabled');
      await d.step('no numbered targets',{initial,targets:await targets()});await shot(tag+'-empty');
      for(const kind of ['heading','bookmark','footnote','endnote','list']){
        await d.fill('kind',kind);
        const rows=await targets(),values=await d.values();
        const expected=kind==='heading'?b.blocks.filter(p=>p.type==='paragraph'&&p.outlineLevel<9&&p.text?.trim()).length:
          kind==='list'?0:b[kind+'s']?.length??0;
        await d.step('switch '+kind,{rows,values});
        assert.equal(rows.length,expected);
        if(index===1&&kind==='bookmark'){
          assert.match(rows[0][1],/^PermitRange · Inspection route/u);
          const preview=await evaluate('document.querySelector("dialog .word-settings-preview").textContent');
          assert.ok(preview.includes(b.blocks[7].text)&&preview.endsWith(b.blocks[13].text));
        }
        assert.equal(values.target,rows[0]?.[0]??'');
        assert.equal(values.mode,kind==='list'?'page':['footnote','endnote'].includes(kind)?'note':'text');
        await d.observe(submit(modal)+(rows.length?':enabled':':disabled'));
        if(kind==='heading')await shot(tag+'-headings');
        await d.fill('target','');await d.observe(submit(modal)+':disabled');
      }
      await d.escape(modal);await d.count(0);assert.equal((await d.status()).dirty,false);
      assert.deepEqual((await d.word()).blocks,b.blocks);
      if(!index)continue;
    }
    const refs=w=>{
      const runs=w.blocks.find(p=>p.id===dest.id).runs;
      const results=new Map();
      for(const r of runs.filter(r=>r.field&&/^(PAGE)?REF /u.test(r.field))){
        assert.ok(r.fieldId);
        const field=results.get(r.fieldId)??{field:r.field,text:'',link:!!r.href};
        field.text+=r.text;
        results.set(r.fieldId,field);
      }
      return [...results.values()];
    };
    let n=0;
    const insert=async(kind,index,mode,link,at)=>{
      await open(at);
      if(kind!=='list')await d.fill('kind',kind);
      const rows=await targets();
      assert.ok(rows[index],kind);
      await d.fill('target',rows[index][0]);await d.fill('mode',mode);await d.fill('link',link);
      const values=await d.values(),preview=await evaluate('document.querySelector("dialog .word-settings-preview").textContent');
      await d.step('insert '+kind,{values,preview,rows});await shot(tag+'-'+kind+'-'+mode);
      const changed=await d.historyStep(++n,'field '+kind,d.submit,refs);
      const first=changed[0];
      assert.equal(first.field.startsWith(mode==='page'?'PAGEREF ':'REF '),true);
      assert.equal(first.link,link);assert.equal(first.field.includes('\\h'),link);
      assert.ok(first.text&&preview.endsWith(first.text),preview);
      return first;
    };
    const jump=async(target)=>{
      const selector=node+' a[data-word-bookmark-ref]';
      await scroll(d,context,selector);
      const point=await evaluate('(()=>{const a=document.querySelector('+JSON.stringify(selector)+').getBoundingClientRect();return {x:a.x+a.width/2,y:a.y+a.height/2}})()');
      for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',{type,...point,button:'left',
        buttons:type==='mousePressed'?1:0,clickCount:1,modifiers:process.platform==='darwin'?4:2});
      await until(()=>evaluate('getSelection().toString()==='+JSON.stringify(target.text)),'linked reference selects '+target.text);
      await d.step('follow reference',{id:target.id,text:target.text});await shot(tag+'-jump-'+n);
    };
    if(index===1){
      const numbered=b.blocks[1];
      await d.point(numbered);await d.click(tab('home'));
      const list=await d.historyStep(++n,'add numbered source',()=>clickWordRibbon(context,button('编号')+':enabled'),w=>w.blocks[1].listType??'plain');
      assert.equal(list,'number');
      const body=await insert('bookmark',0,'text',false,12);
      assert.equal(body.text,['',...b.blocks.slice(6,14).map(p=>p.text)].join('\n'));
      const bookmark=await insert('bookmark',0,'page',false,9);
      assert.equal(bookmark.field,'PAGEREF PermitRange');
      const number=await insert('list',0,'text',false,6);assert.equal(number.text,numbered.text);
      const heading=await insert('heading',0,'text',true,2);assert.equal(heading.text,b.blocks[0].text);
      await jump(b.blocks[0]);
    }else{
      const target=b.blocks[2],after=b.blocks[10];
      const caption=await insert('caption',0,'text',false,12);assert.equal(caption.text,b.blocks[3].text);
      const page=await insert('heading',0,'page',true,3);
      await jump(target);
      await pageBreak(context,d,after,++n);
      await d.point(target);await d.pressTool('移动引用源');await d.observe(input('destination'));
      await d.fill('operation','after');await d.fill('destination',after.id);
      await d.historyStep(++n,'move heading',d.submit,w=>w.blocks.findIndex(p=>p.id===target.id));
      const next=await evaluate('document.querySelector('+JSON.stringify(para(target.id))+').closest("[data-document-page]").dataset.documentPage');
      assert.notEqual(next,page.text);
      const updated=await d.historyStep(++n,'refresh fields',()=>d.command('更新所有正文域'),refs);
      assert.equal(updated[0].text,next);
      assert.equal(updated[1].text,caption.text);
      await jump(target);
    }
    const current=refs(await d.word()),files=await d.save(main);
    for(const f of current)assert.ok(unpack(files).includes(f.field));
    assert.deepEqual(refs(await d.word()),current);await d.step('reopened',{current});
  }
  passed('UI-T225','UI-T226');
}

export const ruleFixtures=[D023,D083];
const noteLabels=context=>context.evaluate(`Array.from(document.querySelectorAll('.document-body [data-word-note-ref]'),ref=>{
  const key=ref.dataset.wordNoteRef,back=document.querySelector('[data-word-note-back="'+key+'"]');
  const page=e=>Number(e?.closest('[data-document-page]')?.dataset.documentPage);
  return {key,text:ref.textContent,body:back?.textContent,page:page(ref),notePage:page(back),
    below:!!back?.closest('.word-page-notes')?.style.insetBlockStart};
})`);
const noteRules=w=>w.sections.map(s=>s.noteNumbering??null);
const stories=w=>(w.noteSpecialStories??[]).map(s=>[s.noteType,s.kind,s.blocks.map(b=>b.text).join('')]);
export async function checkRibbonNoteRules(context){
  const {toggleMax,shot,passed}=context;
  for(const [i,name] of ruleFixtures.entries()){
    if(i)await toggleMax(false);
    const tag=i?'t219-D083':'t217-219-D023';
    const d=await begin(context,name,tag),b=d.original;
    let n=0;
    const open=async()=>{await d.pressTool('脚注和尾注');await d.observe(input('footnoteStart'))};
    if(!i){
      await d.pressTool('脚注和尾注分隔线');await d.observe(input('footnoteseparator'));
      const values=await d.values();await d.step('separator variants',{values});
      for(const key of ['separator','continuation-separator','continuation-notice'])assert.ok('footnote'+key in values);
      const value='续接下页';
      await d.fill('footnotecontinuation-notice',value);await shot('t217-note');
      const result=await d.historyStep(++n,'only footnote continuation notice',d.submit,stories);
      const keep=([t,k])=>t!=='footnote'||k!=='continuation-notice';
      assert.deepEqual(result.filter(keep),stories(b).filter(keep));
      assert.ok(result.some(([t,k,v])=>t==='footnote'&&k==='continuation-notice'&&v===value));
      await d.step('separator retained',{result});
    }
    await d.point(b.blocks[1]);await open();
    const defaults=await d.values();await d.step('defaults',{values:defaults});
    assert.deepEqual([defaults.footnotePosition,defaults.endnotePosition,defaults.footnoteStart,defaults.footnoteRestart,defaults.footnoteScope],['pageBottom','docEnd','1','continuous','all']);
    await d.fill('footnotePosition','beneathText');await d.fill('footnoteFormat','upperRoman');
    await d.fill('footnoteStart','3');await d.fill('footnoteRestart',i?'eachSect':'eachPage');
    if(i){
      await d.click(modal+' [aria-label=尾注]');await d.fill('endnotePosition','sectEnd');
      await d.fill('endnoteFormat','upperLetter');await d.fill('endnoteStart','2');await d.fill('endnoteRestart','eachSect');
    }
    await shot(tag+'-rules');
    const rules=await d.historyStep(++n,'apply to all sections',d.submit,noteRules);
    assert.equal(rules[0].footnote.position,'beneathText');
    assert.equal(rules[0].footnote.restart,i?'eachSect':'eachPage');
    const labels=await noteLabels(context);
    await d.step('numbered references',{labels});
    assert.ok(labels.every(m=>m.text===m.body));
    const feet=labels.filter(m=>m.key.startsWith('footnote:'));
    assert.deepEqual(feet.map(m=>m.text),['III',i?'IV':'III']);
    assert.ok(feet.every(m=>m.below));
    if(!i)assert.notEqual(feet[0].page,feet[1].page);
    if(i){
      assert.equal(rules[0].endnote.position,'sectEnd');
      assert.equal(labels.find(m=>m.key==='endnote:7').text,'B');
      await d.point(b.blocks[9],3);await d.click(tab('layout'));
      await clickWordRibbon(context,button('分节符')+':enabled');
      const both=await d.historyStep(++n,'add second section',()=>d.click(item('下一页')),noteRules);
      assert.equal(both.length,2);
      await d.point(b.blocks[1]);await open();await d.fill('footnoteScope','section');
      await d.fill('footnoteStart','6');await shot('t219-section');
      const changed=await d.historyStep(++n,'current section only',d.submit,noteRules);
      assert.equal(changed[0].footnote.start,6);assert.deepEqual(changed[1],both[1]);
    }
    const final=await d.word(),live=await noteLabels(context);
    const files=await d.save(noteParts);
    if(!i){
      assert.ok(unpack(files,'word/footnotes.xml').includes('续接下页'));
      assert.deepEqual(files['word/endnotes.xml'],d.before['word/endnotes.xml']);
    }
    const cold=await d.word();assert.deepEqual(stories(cold),stories(final));
    assert.deepEqual(noteRules(cold),noteRules(final));
    assert.deepEqual(await noteLabels(context),live);await d.step('reopened',{live});
  }
  passed('UI-T217','UI-T219');
}

export async function checkRibbonNoteMarks(context){
  const {evaluate,valueOf,shot,passed}=context;
  const d=await begin(context,D083,'t220-221'),b=d.original;
  const point=b.blocks[1],before=await noteLabels(context);
  const open=async()=>{await d.point(point,4);await d.pressTool('脚注和尾注');await d.observe(input('footnoteSymbol'))};
  const restricted=async expected=>{
    for(const k of ['Start','Format','Restart'])await d.observe(input('footnote'+k)+(expected?':disabled':':enabled'));
  };
  await open();await restricted(false);
  await d.fill('footnoteSymbol','※');await restricted(true);
  await d.fill('footnoteSymbol','');await restricted(false);
  await d.fill('footnoteMark','QA');await restricted(true);
  await d.fill('footnoteSymbol','※');await d.fill('footnoteBrackets',true);await restricted(true);
  await d.observe(submit(modal)+':disabled');await d.step('numbering and custom marks',{values:await d.values()});
  await shot('t220-symbol');
  await d.historyStep(1,'insert bracketed symbol',()=>d.click(noteInsert),noteInfo);
  const custom=await d.word(),labels=await noteLabels(context);
  await d.step('symbol and following sequence',{labels});
  assert.equal(labels[0].text,'[※]');assert.equal(labels[0].body,'[※]');
  assert.deepEqual(labels.slice(1).map(m=>[m.key,m.text,m.body]),before.map(m=>[m.key,m.text,m.body]));
  await shot('t220-sequence');
  const inventory=w=>['footnotes','endnotes'].map(key=>(w[key]??[]).map(n=>[n.paragraphId,n.text]).sort());
  const restore=async()=>{
    await d.back('撤销',1);assert.deepEqual(noteInfo(await d.word()),noteInfo(custom));
    assert.deepEqual(await noteLabels(context),labels);
  };
  const run=async(label,fn,expected)=>{
    await d.historyStep(2,label,fn,noteInfo);
    const current=await d.word(),marks=await noteLabels(context);
    await d.step(label+' references',{marks});
    assert.deepEqual(inventory(current),expected);
    assert.equal(marks.length,labels.length);
    assert.equal(new Set(marks.map(m=>m.key)).size,marks.length);
    assert.ok(marks.every(m=>m.text===m.body));
    assert.deepEqual(current.blocks.map(p=>p.text),custom.blocks.map(p=>p.text));
    await shot('t221-'+label);
  };
  const original=inventory(custom);
  for(const from of [0,1]){
    const expected=original.map(rows=>rows.slice());
    const key=from?'endnotes':'footnotes',entry=custom[key].find(n=>n.id==='7');
    const j=expected[from].findIndex(row=>row[0]===entry.paragraphId);
    expected[1-from].push(expected[from].splice(j,1)[0]);expected[1-from].sort();
    await d.point(point,2);
    await run(from?'one-end':'one-foot',async()=>{
      await d.pressTool(from?'尾注转脚注':'脚注转尾注');
      await valueOf(form+' select','7');await d.click(submit(form));
    },expected);
    await restore();
  }
  for(const direction of ['footnote','endnote','swap']){
    await open();await d.click(modal+' '+button('转换…'));await d.observe(conversion);
    await valueOf(conversion+' [name=direction]',direction);
    const merged=original.flat().sort();
    await run(direction,()=>d.click(submit(conversion)),direction==='footnote'?[[],merged]:direction==='endnote'?[merged,[]]:original.slice().reverse());
    if(direction!=='swap')await restore();
  }
  const final=await d.word(),last=await noteLabels(context);
  await d.save(/^(?:word\/(?:document|footnotes|endnotes|settings)\.xml|word\/_rels\/(?:document|footnotes|endnotes)\.xml\.rels|\[Content_Types\]\.xml)$/u);
  assert.deepEqual(noteInfo(await d.word()),noteInfo(final));assert.deepEqual(await noteLabels(context),last);
  passed('UI-T220','UI-T221');
}

async function checkContentsLeader(d,context,container,entry,expected){
  const data=await context.evaluate('('+function(container,id,text){
    const paragraphs=[...document.querySelectorAll(container+' p')];
    const p=paragraphs.find(el=>el.dataset.paragraph===id)??paragraphs.find(el=>el.textContent===text);
    if(!p)return;
    const tab=p.querySelector('[data-word-tab]');
    if(!tab)return {text:p.textContent,layout:p.dataset.wordTabLayout};
    const walker=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);
    let number;
    while(walker.nextNode())if(walker.currentNode.textContent.trim())number=walker.currentNode;
    const fragment=new Range();fragment.selectNodeContents(number);
    const glyph=fragment.getBoundingClientRect(),bounds=p.getBoundingClientRect(),lead=tab.getBoundingClientRect();
    return {text:p.textContent,number:number.textContent,width:lead.width,leader:tab.dataset.wordTabLeader,
      border:getComputedStyle(tab).borderBottomStyle,rightGap:bounds.right-glyph.right,leaderGap:glyph.left-lead.right};
  }+')('+[container,entry.id,entry.text].map(v=>JSON.stringify(v)).join(',')+')');
  await d.step('page position '+expected,{container,data});
  assert.equal(data.text,entry.text);assert.equal(data.leader,expected);
  assert.equal(data.border,expected==='hyphen'?'dashed':'solid');
  assert.ok(data.width>15&&Math.abs(data.rightGap)<1.5&&Math.abs(data.leaderGap)<1.5,JSON.stringify(data));
}

export async function checkRibbonAppearance(context){
  const {evaluate,shot,until,passed}=context;
  const d=await begin(context,D082,'t208'),b=d.original;
  const heading=b.blocks[8],prefix='水位交接与路由核验记录 '.repeat(8);
  await d.point(heading,1);
  const long=await d.historyStep(1,'extend heading',()=>d.typing(prefix),w=>w.blocks.find(p=>p.id===heading.id).text);
  assert.ok(long.includes(prefix));
  await d.point(b.blocks[6]);await d.pressTool('目录设置');await d.observe(input('pages'));
  const inspect=async(label,leader,link,pages)=>{
    const data=await evaluate(`(()=>{
      const row=document.querySelector('dialog .word-contents-preview>div');
      const lead=row.querySelector('i');
      return {title:row.firstElementChild.textContent,underline:row.firstElementChild.style.textDecoration,
        leader:lead?.style.borderBottomStyle??'',page:row.querySelector('span+ i + span')?.textContent};
    })()`);
    await d.step(label,{values:await d.values(),data});
    assert.equal(data.title,long);assert.equal(data.leader,leader);assert.equal(data.underline==='underline',link);
    assert.equal(!!data.page,pages);
  };
  await inspect('defaults','dotted',true,true);
  await d.fill('pages',false);await d.observe(input('right')+':disabled');await d.observe(input('leader')+':disabled');
  await inspect('no page numbers','',true,false);await shot('t208-none');
  await d.fill('pages',true);await d.fill('right',false);await d.observe(input('leader')+':disabled');
  await inspect('page numbers inline','',true,true);
  await d.fill('right',true);await d.fill('links',false);await d.observe(input('leader')+':enabled');
  for(const [name,style] of [['none',''],['underscore','solid'],['hyphen','dashed']]){
    await d.fill('leader',name);await inspect(name,style,false,true);
  }
  await shot('t208-custom');
  const final=await d.historyStep(2,'insert customized contents',d.submit,contents);
  const last=final.at(-1);assert.equal(last.leader,'hyphen');assert.equal(last.right,true);
  assert.equal(last.rows[0].title,long);assert.ok(!last.instruction.includes('\\h'));
  const files=await d.save(main);assert.ok(unpack(files).includes('w:leader="hyphen"'));
  const cold=await d.word();assert.deepEqual(contents(cold),final);
  const p=indexBlocks(cold,cold.contentsTables.at(-1))[0];
  const render=async(container,label)=>{
    const data=await evaluate('('+function(container,id,text){
      const paragraphs=[...document.querySelectorAll(container+' p')];
      const p=paragraphs.find(el=>el.dataset.paragraph===id)??paragraphs.find(el=>el.textContent.startsWith(text));
      if(!p)return;
      const r=new Range();r.selectNodeContents(p);
      const lineY=[...new Set([...r.getClientRects()].filter(b=>b.width>10&&b.height>0).map(b=>Math.round(b.y)))];
      return {text:p.textContent,link:!!p.querySelector('a'),lineY,width:p.clientWidth,content:p.scrollWidth};
    }+')('+[container,p.id,long].map(v=>JSON.stringify(v)).join(',')+')');
    await d.step(label,{data});assert.ok(data?.text.startsWith(long));assert.equal(data.link,false);
    for (const entry of indexBlocks(cold,cold.contentsTables.at(-1))) await checkContentsLeader(d,context,container,entry,'hyphen');
    assert.ok(data.lineY.length>=2);assert.ok(data.content<=data.width+1);
    return data;
  };
  await render('.document-body .office-page','paper');
  const print='.word-print-preview[open] .word-print-paper';
  await d.click('.document-reading-controls '+button('打印预览'));await d.observe(print);
  await until(()=>evaluate('document.querySelector(".word-print-preview").textContent.includes('+JSON.stringify(long)+')'),'long heading in print');
  await render(print,'print preview');await shot('t208-print');
  passed('UI-T208');
}

export async function checkRibbonFigures(context){
  const {evaluate,until,shot,mouseClick,passed}=context;
  const d=await begin(context,D083,'t223-224'),b=d.original,picture=paper+' [data-word-picture]',table=paper+' table[data-word-table]';
  const remove=modal+' '+button('删除标签'),caption=modal+'[aria-label=题注]',add=modal+'[aria-label=新建标签]',number=modal+'[aria-label=题注编号]';
  const preview=()=>evaluate('document.querySelector("dialog .word-settings-preview").textContent');
  const create=async label=>{
    await d.click(caption+' '+button('新建标签'));await d.observe(add);
    await context.valueOf(add+' [name=name]',label);await d.click(submit(add));
    assert.equal((await d.values()).label,label);await d.observe(remove+':enabled');
  };
  const seq=(w,label)=>w.blocks.filter(p=>p.styleId==='Caption'&&p.runs.some(r=>r.field?.startsWith('SEQ '+label+' '))).map(p=>p.text);
  const selectImage=async()=>{await scroll(d,context,picture);await mouseClick(picture);await d.observe(picture+'[data-selected]')};
  await d.point(b.blocks[9]);await d.pressTool('题注');await d.observe(remove+':disabled');
  await create('临时');await d.click(remove);await d.observe(remove+':disabled');
  assert.ok(await evaluate('!document.querySelector("dialog option[value=临时]")'));
  await create('示意');await d.click(caption+' '+button('编号…'));await d.observe(number);
  await context.valueOf(number+' [name=numberStyle]','ROMAN');await d.click(submit(number));
  await d.fill('omitSpace',true);assert.equal(await preview(),'示意I');
  await d.step('temporary label removed, built-in fixed and custom Roman I',{values:await d.values()});await shot('t223-roman');
  await d.historyStep(1,'custom caption',d.submit,captions);
  assert.deepEqual(seq(await d.word(),'示意'),['示意I']);
  await d.point(b.blocks[10]);await d.pressTool('题注');await d.observe(input('label'));
  await d.fill('label','示意');await d.fill('format','ROMAN');await d.fill('omitLabel',true);
  await d.observe(input('omitSpace')+':disabled');assert.equal(await preview(),'II');
  await d.step('omit label',{values:await d.values()});await shot('t223-no-label');
  await d.historyStep(2,'second custom caption',d.submit,captions);
  assert.deepEqual(seq(await d.word(),'示意'),['示意I','II']);
  await selectImage();await d.pressTool('题注');await d.observe(input('text'));
  await d.fill('text','接线');await d.historyStep(3,'picture',d.submit,captions);
  await scroll(d,context,table);await d.clickGlyph(table+' :is(td,th) p:first-child',1);
  await d.pressTool('题注');await d.observe(input('text'));await d.fill('text','回路');
  await d.historyStep(4,'table',d.submit,captions);
  const expected={图:'图 1 — 接线',表:'表 1 — 回路'};
  const classify=w=>{
    for(const [key,value] of Object.entries(expected))assert.deepEqual(seq(w,key),[value]);
    assert.deepEqual(seq(w,'示意'),['示意I','II']);
    assert.equal(w.blocks.find(p=>p.id===b.blocks[3].id).text,b.blocks[3].text);
  };
  classify(await d.word());
  const section=label=>modal+'[aria-label="'+label+'"]',settings=section('图表目录选项');
  let n=4;
  const page=id=>evaluate('document.querySelector('+JSON.stringify(para(id))+').closest("[data-document-page]").dataset.documentPage');
  for(const [key,text] of Object.entries(expected)){
    await d.point(b.blocks[1]);await d.pressTool('插入表目录');await d.observe(input('caption'));
    const defaults=await d.values();assert.ok(defaults.links&&defaults.right&&defaults.pages);
    await d.fill('caption',key);
    await d.fill('pages',false);await d.observe(input('right')+':disabled');await d.observe(input('leader')+':disabled');
    await d.fill('pages',true);await d.fill('right',false);await d.observe(input('leader')+':disabled');
    await d.fill('right',true);await d.fill('links',false);await d.observe(input('leader')+':enabled');
    const rows=()=>evaluate('Array.from(document.querySelectorAll("dialog .word-contents-preview > div"),r=>[r.firstElementChild.textContent,r.firstElementChild.style.textDecoration,r.querySelector("i")?.style.borderBottomStyle,r.lastElementChild.textContent])');
    assert.equal((await rows())[0][1],'');
    await d.fill('links',true);
    const figure=key==='图',tag=figure?'figure':'table',style=figure?'hyphen':'underscore';
    await d.fill('leader',style);await d.click(section('图表目录')+' '+button('选项…'));
    await d.observe(settings);
    await d.fill('fromStyle',true);await d.observe(input('figureStyle')+':enabled');await d.observe(input('entryId')+':disabled');
    await d.fill('fromEntry',true);await d.observe(input('figureStyle')+':disabled');await d.observe(input('entryId')+':enabled');
    await d.fill('entryId','B');await d.step('exclusive sources '+key,{values:await d.values()});
    await shot('t224-'+tag+'-options');await d.escape(settings);
    const source=(await d.word()).blocks.find(p=>p.text===text);
    const data=await rows();await d.step('classified preview '+key,{values:await d.values(),rows:data});
    assert.deepEqual(data,[[text,'underline',figure?'dashed':'solid',await page(source.id)]]);
    await shot('t224-'+tag);const list=await d.historyStep(++n,'table of '+key,d.submit,contents);
    const catalog=list.find(t=>t.settings.caption===key);
    assert.deepEqual(titleOf(catalog.rows),[text]);assert.equal(catalog.leader,style);assert.ok(catalog.right&&catalog.settings.hyperlinks);
  }
  await selectImage();
  const images=w=>w.blocks.filter(p=>p.type==='image').map(p=>p.drawingId);
  const deleted=await d.historyStep(++n,'delete picture',()=>d.press('Delete','Delete',46),images);
  assert.deepEqual(deleted,[]);classify(await d.word());await shot('t223-removed');
  const id=(await d.word()).contentsTables.find(t=>t.headingOptions.caption==='图').id;
  await updateToc(context,d,id,'all');await d.count(++n);await d.paint();
  const final=contents(await d.word());classify(await d.word());
  await d.step('refresh figure list after deleting image',{final});
  await d.back('撤销',n-1);await d.back('重做',n);
  assert.deepEqual(contents(await d.word()),final);classify(await d.word());assert.deepEqual(images(await d.word()),[]);
  await shot('t223-refresh');
  const files=await d.save(/^(?:word\/(?:document|settings|styles|numbering)\.xml|word\/_rels\/document\.xml\.rels|\[Content_Types\]\.xml|word\/media\/image1\.png)$/u);
  assert.ok(unpack(files).includes('SEQ 示意 '));
  const cold=await d.word();assert.deepEqual(contents(cold),final);classify(cold);assert.deepEqual(images(cold),[]);
  assert.equal(final.length,2);
  for(const [key,text] of Object.entries(expected)){
    const list=cold.contentsTables.find(t=>t.headingOptions.caption===key),entries=indexBlocks(cold,list);
    const source=cold.blocks.find(p=>p.text===text);
    assert.equal(entries.length,1);assert.equal(entries[0].text.trim().replace(/\s+/gu,' '),text+' '+await page(source.id));
    await checkContentsLeader(d,context,paper,entries[0],key==='图'?'hyphen':'underscore');
    const link=para(entries[0].id)+' a[data-word-bookmark-ref]';
    await scroll(d,context,link);
    const name=await evaluate('document.querySelector('+JSON.stringify(link)+').dataset.wordBookmarkRef');
    assert.equal(cold.bookmarks.find(x=>x.name===name)?.startParagraphId,source.id);
    await d.click(link);
    await until(()=>evaluate('getSelection().toString()==='+JSON.stringify(text)),'jump selects caption '+text);
    const rect=await until(()=>evaluate('(()=>{const r=document.querySelector('+JSON.stringify(para(source.id))+').getBoundingClientRect();return r.y>=0&&r.y<innerHeight&&{y:r.y,h:innerHeight}})()'),'reached '+text);
    await d.step('jump '+key,{entry:entries[0].text,target:source.id,name,rect});await shot(key==='图'?'t224-figure-jump':'t224-table-jump');
  }
  passed('UI-T223','UI-T224');
}

export async function checkCitationSources(context){
  const {evaluate,shot,passed}=context;
  const d=await begin(context,citationFixtures[0],'bibliography-sources');
  const view=w=>({style:w.bibliography.style,fields:w.fields.map(f=>[f.instruction,f.result]),sources:w.bibliography.sources});
  const caret=async label=>{
    const p=d.original.blocks.find(b=>b.text?.startsWith(label));
    await d.point(p,p.text.length);
    return p.id;
  };
  const read=selector=>evaluate('document.querySelector('+JSON.stringify(form+' '+selector)+')?.value');
  const set=async(selector,value)=>{
    const key=form+' '+selector;
    await d.observe(key);
    await evaluate('(()=>{const e=document.querySelector('+JSON.stringify(key)+');e.value='+JSON.stringify(value)+';e.dispatchEvent(new Event("change",{bubbles:true}))})()');
    assert.equal(await read(selector),value);
  };
  const apply=()=>d.click(submit(form));
  await d.observe('[data-word-missing-reference="Missing01"]');
  const dest=await caret('Method follow-up');
  await d.pressTool('引文');
  await set('select','Chen19');await set('input','14');
  await d.click(form+' '+button('添加文献来源'));
  await d.click(form+' '+button('移除此来源'));
  assert.equal(await read('fieldset select'),undefined);
  await d.click(form+' '+button('添加文献来源'));
  assert.equal(await read('fieldset select'),'Board24');
  await set('fieldset input','28–32');
  await shot('docx-multi-citation');
  await d.historyStep(1,'per-source page ranges',apply,view);
  const citation=w=>w.fields.find(f=>f.paragraphId===dest);
  assert.equal(citation(await d.word()).result,bibliographyResults.APA['Two-source comparison']);
  const list=await caret('Additional listing');
  await d.historyStep(2,'sorted bibliography',()=>d.pressTool('生成书目'),view);
  const bibliography=w=>w.fields.find(f=>f.paragraphId===list);
  assert.equal(bibliography(await d.word()).result,bibliographyResults.APA['Source bibliography']);
  await d.pressTool('修改作者');await set('select','Chen19');await set('input','Zhao');
  const edited=await d.historyStep(3,'author change',apply,view);
  assert.equal(citation(await d.word()).result,'(Zhao, 2019, p. 14; River Survey Board, 2024, pp. 28–32)');
  await d.pressTool('书目样式');await set('select','MLA');
  const after=await d.historyStep(4,'style switch',apply,view);
  assert.deepEqual(after.sources,edited.sources);
  await shot('docx-mla-changed');
  const saved=await d.save(/^(?:word\/document|customXml\/item1)\.xml$/u);
  assert.match(unpack(saved),/CITATION &quot;Chen19&quot; \\p &quot;14&quot; \\m &quot;Board24&quot; \\p &quot;28–32&quot;/u);
  const w=await d.word();
  assert.deepEqual(view(w),after);
  assert.equal(citation(w).result,'(Zhao 14; River Survey Board 28–32)');
  assert.equal(bibliography(w).result,bibliographyResults.MLA['Source bibliography'].split('\n').reverse().join('\n').replace('Chen, Ada','Zhao, Ada'));
  assert.equal(w.fields.find(f=>f.bibliographyTags?.includes('Missing01')).result,'Reference preserved offline');
  await d.observe('[data-word-missing-reference="Missing01"]');
  passed('WC-125 WC-126 WC-127 WC-128 WC-129');
}

// A reset after the caption must no longer affect its number. A note reference
// in the same document continues to count notes independently of the SEQ.
export async function checkCaptionOrder(c){
  const d=await begin(c,D083,'caption-order');
  const t=probe(c,D083),before=d.original;
  const find=(w,text)=>w.blocks.find(p=>p.text?.startsWith(text));
  const equation=find(before,'The control console label');
  const reset=find(before,'Figure 3');
  const image=before.blocks.find(p=>p.runs?.some(r=>r.image?.drawingId));
  const pictureId=image.runs.find(r=>r.image?.drawingId).image.drawingId;
  const ref=find(before,'For the inspection'),note=find(before,'Record the latest'),dest=find(before,'The shift handover');
  const model=w=>({captions:captions(w),fields:w.fields.map(f=>[f.instruction,f.result]),bookmarks:w.bookmarks.map(b=>
    [b.name,b.startParagraphId,b.startOffset,b.endOffset])});
  let cursor=0;
  const apply=(label,commands)=>d.historyStep(++cursor,label,async()=>{
    await t.edit(Array.isArray(commands)?{kind:'document.batch',commands}:commands);
    await c.until(async()=>{
      try {return (await t.read({scope:'page',page:1})).items.length>0}
      catch(e){if(!/布局|排版|页面|可见|分页/u.test(e.message))throw e}
    },'paint caption edit before undo');
    await d.observe(ribbon+button('重做')+':disabled');
  },model);
  const seq=w=>w.fields.filter(f=>f.instruction.startsWith('SEQ '));
  const refresh=()=>d.historyStep(++cursor,'update fields',()=>d.command('更新所有正文域'),model);
  await apply('add equation and picture captions',[
    {kind:'word.insertMath',paragraphId:equation.id,offset:equation.text.length,expression:{kind:'unicodeMath',text:'x+2'}},
    {kind:'word.insertCaption',objectKind:'equation',objectId:equation.id,paragraphId:equation.id,label:'Figure',text:'Ratio'},
    {kind:'word.insertCaption',objectKind:'picture',objectId:pictureId,paragraphId:image.id,label:'Figure',text:'Panel'},
  ]);
  const inserted=await d.word();
  assert.deepEqual(seq(inserted).map(f=>f.result),['1','3','4']);
  const panel=seq(inserted)[2],ratio=seq(inserted)[0];
  await apply('link caption label and repeated note',[
    {kind:'word.insertCaptionReference',captionFieldId:panel.id,paragraphId:ref.id,offset:ref.text.length,referencePart:'labelNumber'},
    {kind:'word.insertBookmark',name:'ReadingNote',startParagraphId:note.id,endParagraphId:note.id,startOffset:0,endOffset:note.text.length},
    {kind:'word.insertField',paragraphId:dest.id,offset:dest.text.length,representation:'simple',instruction:'NOTEREF ReadingNote \\h',result:'stale'},
  ]);
  const check=async(expected,label)=>{
    const w=await d.word();
    const refField=w.fields.find(f=>f.instruction.startsWith('REF '));
    const noteField=w.fields.find(f=>f.instruction.startsWith('NOTEREF '));
    const target=w.bookmarks.find(b=>refField.href==='#'+b.name);
    const noteMark=w.bookmarks.find(b=>b.name==='ReadingNote');
    await d.step(label,{state:model(w),target,noteMark});
    assert.deepEqual(seq(w).map(f=>f.result),expected);
    assert.equal(refField.result,'Figure '+expected.at(-2));
    assert.equal(target.startParagraphId,panel.paragraphId);
    assert.equal(noteMark.startParagraphId,note.id);
    assert.equal(noteField.result,'2');
    const source=await t.read({scope:'paragraph',id:target.startParagraphId});
    assert.equal(source.text.slice(target.startOffset,target.endOffset),refField.result);
    assert.equal(source.text.slice(target.endOffset),' — Panel');
    return model(w);
  };
  await c.shot('captions-original');
  await apply('move the explicit reset',{kind:'word.moveParagraphs',paragraphIds:[reset.id],targetParagraphId:panel.paragraphId,position:'after'});
  await refresh();await check(['1','2','3'],'moved');
  await c.shot('captions-reset');
  await apply('delete earlier sequence',{kind:'word.deleteParagraph',paragraphId:ratio.paragraphId});
  await refresh();const final=await check(['1','3'],'removed');
  const bytes=await d.save(main);
  assert.match(unpack(bytes),/NOTEREF ReadingNote/u);
  assert.deepEqual(await check(['1','3'],'reopened'),final);
  c.passed('FD-10');
}
