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
import { strFromU8 } from 'fflate';
import { setup } from './check-docx-region-transfer-desktop.mjs';
import { paperNoteFixtures } from './check-docx-visual-desktop.mjs';

export const noteFlowFixtures=[paperNoteFixtures[0]];
const ref='a[data-word-note-ref="footnote:2"]';
const link='a[data-word-note-back="footnote:2"]';
const entry='[data-word-note-key="footnote:2"]';
const first=entry+':not([data-word-footnote-continuation]) [data-word-note-paragraph="0"]';
const next=entry+'[data-word-footnote-continuation] [data-word-note-paragraph="0"]';
function noteInfo(entry,first,ref,link) {
  const paragraph=document.querySelector(first);
  const range=new Range();
  const iter=document.createTreeWalker(paragraph,NodeFilter.SHOW_TEXT);
  const points=[];
  for(let node=iter.nextNode();node;node=iter.nextNode()) {
    for(let at=0;at<node.length;at++) points.push([node,at]);
  }
  let line=points.length,bottom;
  while(line>0) {
    const [node,at]=points[line-1];
    range.setStart(node,at);
    range.setEnd(node,at+1);
    const box=range.getBoundingClientRect();
    if(bottom===undefined)bottom=box.bottom;
    if(bottom-box.bottom>3)break;
    line--;
  }
  const page=node=>Number(node.closest('[data-document-page]').dataset.documentPage);
  const source=document.querySelector(ref),back=document.querySelector(link);
  return {
    line,end:points.length,source:source.textContent,back:back.textContent,sourcePage:page(source),
    links:[document.querySelectorAll(ref).length,document.querySelectorAll(link).length,
      source.hash==='#'+back.closest('.word-note-entry').id,back.hash==='#'+source.id],
    parts:Array.from(document.querySelectorAll(entry),node=>{
      const sep=node.closest('.word-page-notes').querySelector('[data-word-note-separator]');
      const p=node.querySelector('[data-word-note-paragraph="0"]');
      return {page:page(node),kind:sep?.dataset.wordNoteSeparator,rule:sep?.textContent,
        start:p?Number(p.dataset.wordFragmentStart??0):null,length:p?.textContent.length??0};
    }),
  };
}
export async function checkNoteFlow(context) {
  const {mouseClick,evaluate,until,shot,passed}=context;
  const d=await setup(context,noteFlowFixtures[0],'note-flow');
  const info=()=>evaluate('('+noteInfo+')(...'+JSON.stringify([entry,first,ref,link])+')');
  const all=entry+' [data-word-note-paragraph="0"]';
  const initial=await info();
  const original=await d.text(all);
  await d.step('before',initial);
  assert.equal(initial.source,initial.back);
  assert.ok(initial.source);
  assert.equal(initial.parts[0].page,initial.sourcePage);
  assert.equal(initial.parts[1].start,initial.end);
  assert.ok(initial.line>0&&initial.line+4<initial.end);
  async function verify(text) {
    await d.expect(all,text);
    const data=await info();
    assert.deepEqual(data.links,[1,1,true,true]);
    assert.equal(data.source,initial.source);
    assert.equal(data.back,initial.back);
    let offset=0;
    for(const [i,part] of data.parts.entries()) {
      assert.equal(part.kind,i?'continuation-separator':'separator');
      assert.ok(part.rule.includes(i?'Calibration footnote continued':'Calibration footnotes'));
      assert.equal(part.page,data.sourcePage+i);
      if(part.length) {
        assert.equal(part.start,offset);
        offset+=part.length;
      }
    }
    assert.equal(offset,text.length);
    return data;
  }
  const jump=async(from,to)=>{
    await evaluate('document.querySelector('+JSON.stringify(from)+').scrollIntoView({block:"center"})');
    await mouseClick(from);
    await until(()=>evaluate('document.activeElement===document.querySelector('+JSON.stringify(to)+')'),'exact link for footnote 2');
  };
  await verify(original);
  await jump(ref,link);
  await d.clickGlyph(first,initial.line+3);
  const start=await d.cursor();
  assert.equal(start.offset,initial.line+3);
  assert.match(start.id,/^word:footnote:2\/paragraph\//u);
  await shot('note-flow-last-line');
  const a='Recorded at the final line of the page. Verify this calibration entry before release. ';
  const inserted=original.slice(0,start.offset)+a+original.slice(start.offset);
  await d.typing(a);
  await d.count(1);
  const moved=await verify(inserted);
  await d.step('continued',moved);
  assert.ok(moved.end<initial.end+a.length);
  assert.equal(moved.parts[1].start,moved.end);
  await d.clickGlyph(next,9);
  const at=await d.cursor();
  assert.equal(at.page,initial.sourcePage+1);
  assert.equal(at.offset,moved.end+9);
  assert.equal(at.id,start.id);
  const b='复核';
  const edited=inserted.slice(0,at.offset)+b+inserted.slice(at.offset);
  await d.typing(b);
  await d.count(2);
  await d.step('second',await verify(edited));
  const after=await d.cursor();
  assert.equal(after.id,at.id);
  assert.equal(after.offset,at.offset+b.length);
  assert.equal(after.page,at.page);
  await shot('note-flow-second');
  for(const [action,n] of [['撤销',1],['撤销',0],['重做',1],['重做',2]]) {
    await d.back(action,n);
    await verify([original,inserted,edited][n]);
  }
  await jump(link,ref);
  await d.step('body',{reference:await evaluate('document.activeElement.id')});
  await shot('note-flow-returned');
  const saved=await d.save(/^word\/footnotes\.xml$/u);
  const tags=bytes=>strFromU8(bytes['word/footnotes.xml']).match(/<w:footnote(?:Ref)?\b[^>]*>/gu);
  assert.deepEqual(tags(saved),tags(d.before));
  assert.deepEqual(saved['word/document.xml'],d.before['word/document.xml']);
  await verify(edited);
  await jump(ref,link);
  await jump(link,ref);
  passed('UI-E067');
}

export const noteLocateFixtures=['docx-52-caption-note-register.docx'];
function locateNote(key) {
  const refs=document.querySelectorAll('a[data-word-note-ref="'+key+'"]');
  const links=document.querySelectorAll('a[data-word-note-back="'+key+'"]');
  const source=refs[0],back=links[0],target=back.closest('[data-word-note-key]');
  const paragraph=target.querySelector('[data-word-note-paragraph="0"]');
  const page=node=>Number(node.closest('[data-document-page]').dataset.documentPage);
  const active=document.activeElement;
  const box=active.getBoundingClientRect();
  const viewport=source.closest('.document-body').getBoundingClientRect();
  return {
    key,labels:[source.textContent,back.textContent],
    links:[refs.length,links.length,source.hash==='#'+target.id,back.hash==='#'+source.id],
    source:{page:page(source),paragraph:source.closest('[data-paragraph]').dataset.paragraph,id:source.id},
    target:{page:page(back),region:target.dataset.wordNoteKey,paragraph:paragraph.dataset.paragraph,id:back.id},
    focused:active.id,visible:box.width>0&&box.height>0&&box.top<viewport.bottom&&box.bottom>viewport.top
      &&box.left<viewport.right&&box.right>viewport.left,
  };
}

export async function checkNoteLocate(context) {
  const {mouseClick,evaluate,until,shot,passed}=context;
  const d=await setup(context,noteLocateFixtures[0],'note-locate');
  const keys=['footnote:7','footnote:8','endnote:7'];
  const original='Earlier endnote must remain available.';
  const footnotes=['Quality assurance excerpt. Field review source','The revision code uses a date suffix.'];
  const caption='Figure 3 — Earlier cabinet drawing';
  const body=word=>word.blocks.map(p=>[p.id,p.text]);
  const para=key=>'[data-word-note-key="'+key+'"] [data-word-note-paragraph="0"]';
  const info=key=>evaluate('('+locateNote+')('+JSON.stringify(key)+')');
  const verify=async(label,endnote)=>{
    const word=await d.word();
    assert.deepEqual(body(word),body(d.original));
    assert.deepEqual(word.footnotes.map(n=>[n.id,n.blocks[0].text]),[['7',footnotes[0]],['8',footnotes[1]]]);
    assert.deepEqual(word.endnotes.map(n=>[n.id,n.blocks[0].text]),[['7',endnote]]);
    await d.expect('p[data-paragraph="word:para:E0000003"]',caption);
    const notes=[...footnotes,endnote];
    const markers=[];
    for(const [i,key] of keys.entries()) {
      await d.expect(para(key),notes[i]);
      const snap=await info(key);
      assert.deepEqual(snap.links,[1,1,true,true]);
      assert.equal(snap.source.paragraph,'word:para:E000000'+'BCD'[i]);
      assert.equal(snap.target.region,key);
      const number=['1','2','i'][i];
      assert.deepEqual(snap.labels,[number,number]);
      markers.push({key,number});
    }
    await d.step(label,{caption,markers,notes});
  };
  const follow=async(stage,key,returning=false)=>{
    const [from,to]=returning?['back','ref']:['ref','back'];
    const selector=attr=>'a[data-word-note-'+attr+'="'+key+'"]';
    await evaluate('document.querySelector('+JSON.stringify(selector(from))+').scrollIntoView({block:"center"})');
    await mouseClick(selector(from));
    await until(()=>evaluate('document.activeElement===document.querySelector('+JSON.stringify(selector(to))+')'),
      'focus '+to+' for '+key);
    const snap=await info(key);
    assert.equal(snap.focused,returning?snap.source.id:snap.target.id);
    assert.ok(snap.visible,JSON.stringify(snap));
    await d.step(stage+'-'+key+'-'+to,snap);
  };
  await verify('before',original);
  for(const key of keys) {
    await follow('before',key);
    await shot('note-locate-'+key.replace(':','-'));
    if(key!=='endnote:7')await follow('before',key,true);
  }
  await d.count(0);
  const end=keys[2],offset='Earlier '.length,insert='verified ';
  await d.clickGlyph(para(end),offset);
  const start=await d.cursor();
  await d.step('endnote-caret');
  assert.equal(start.id,(await info(end)).target.paragraph);
  assert.equal(start.offset,offset);
  const edited=original.slice(0,offset)+insert+original.slice(offset);
  await d.typing(insert);
  await d.count(1);
  await verify('edited',edited);
  const after=await d.cursor();
  assert.equal(after.id,start.id);
  assert.equal(after.offset,offset+insert.length);
  await shot('note-locate-edited');
  await follow('edited',end,true);
  await shot('note-locate-returned');
  await d.back('撤销',0);
  await verify('undone',original);
  await d.back('重做',1);
  await verify('redone',edited);
  const saved=await d.save(/^word\/endnotes\.xml$/u);
  for(const file of ['word/document.xml','word/footnotes.xml','word/_rels/footnotes.xml.rels'])
    assert.deepEqual(saved[file],d.before[file]);
  const tags=bytes=>strFromU8(bytes['word/endnotes.xml']).match(/<w:endnote(?:Ref)?\b[^>]*>/gu);
  assert.deepEqual(tags(saved),tags(d.before));
  await verify('reopened',edited);
  for(const key of keys) {
    await follow('reopened',key);
    await follow('reopened',key,true);
  }
  passed('UI-E068');
}

// WC-137. Issue a single service command, then observe the real paper and
// history controls independently of the core trace.
export const noteNumberFixtures=['docx-12-footnotes-across-pages.docx'];
function paperNoteNumbers(){
  const root=document.querySelector('.document-body');
  const all=q=>[...root.querySelectorAll(q)];
  const marks=attr=>all('a[data-word-note-'+attr+']').map(el=>[el.getAttribute('data-word-note-'+attr),el.textContent]);
  const rules=all('[data-word-note-separator]').map(el=>[el.dataset.wordNoteSeparator,el.textContent]);
  const entries=all('[data-word-note-key="footnote:2"]');
  const text=entries.map(el=>el.querySelector('.word-note-content').textContent).join('');
  const labels=Array.from(text.matchAll(/calibration-(\d{3})/gu),m=>Number(m[1]));
  return {refs:marks('ref'),links:marks('back'),rules,labels,
    pages:entries.map(el=>Number(el.closest('[data-document-page]').dataset.documentPage)),
    short:root.textContent.includes('Short note: record'),end:text.includes('END-OF-LONG-NOTE.')};
}
export async function checkNoteNumber(context) {
  const {activeDocument,evaluate,host,until,shot,passed}=context;
  const d=await setup(context,noteNumberFixtures[0],'note-number');
  const verify=async(stage,removed)=>{
    const marks=removed?[['footnote:2','1']]:[['footnote:1','1'],['footnote:2','2']];
    const data=await until(async()=>{
      const s=await evaluate('('+paperNoteNumbers+')()');
      if(s.end&&s.refs.length===marks.length&&s.links.length===marks.length)return s;
    },'complete footnote layout '+stage);
    assert.deepEqual(data.refs,marks);
    assert.deepEqual(data.links,marks);
    assert.equal(data.short,!removed);
    assert.deepEqual(data.labels,Array.from({length:108},(_,i)=>i+1));
    assert.ok(data.pages.length>2);
    assert.ok(data.pages.every((p,i)=>p===data.pages[0]+i));
    const rules=data.rules.filter(([kind])=>kind==='separator');
    assert.ok(rules.length&&rules.every(([,t])=>t.includes('Calibration footnotes')));
    const continued=data.rules.filter(([kind])=>kind==='continuation-separator');
    assert.equal(continued.length,data.pages.length-1);
    assert.ok(continued.every(([,t])=>t.includes('Calibration footnote continued')));
    const {labels,...layout}=data;
    await d.step(stage,{...layout,orderedEntries:labels.length});
    await evaluate('document.querySelector('+JSON.stringify(link)+').scrollIntoView({block:"center"})');
    await shot('note-number-'+stage);
  };
  await verify('before',false);
  await host.runtime.dispatch('document.command',{id:await activeDocument(),revision:(await d.status()).revision,
    command:{kind:'word.deleteNote',noteType:'footnote',noteId:'1'}});
  await d.count(1);
  await verify('deleted',true);
  await d.back('撤销',0);
  await verify('undone',false);
  await d.back('重做',1);
  await verify('redone',true);
  const saved=await d.save(/^word\/(?:document|footnotes)\.xml$/u);
  assert.doesNotMatch(strFromU8(saved['word/document.xml']),/w:footnoteReference w:id="1"/u);
  await verify('cold',true);
  passed('WC-137');
}
