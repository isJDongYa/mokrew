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
import {layoutRibbonScenario} from './check-docx-ribbon-breaks-desktop.mjs';

export const noteFixtures=['docx-04-multilingual-formatting.docx','docx-12-footnotes-across-pages.docx'];
const digest=t=>createHash('sha256').update(t).digest('hex');
const shape=w=>({
  refs:w.blocks.flatMap(p=>p.runs?.filter(r=>r.noteReference).map(r=>[p.id,r.noteReference.noteId])??[]),
  notes:w.footnotes.map(n=>({id:n.id,anchor:n.paragraphId,paragraphs:n.blocks.map(p=>[digest(p.text),
    p.runs.map(r=>[r.text.length,!!r.bold,!!r.italic])])})),
});
function pages(){
  const linked=(n,key)=>document.getElementById(n.getAttribute('href')?.slice(1))?.dataset[key];
  return Array.from(document.querySelectorAll('.document-body .office-page[data-document-page]'),sheet=>{
    const bounds=sheet.getBoundingClientRect();
    const all=sel=>Array.from(sheet.querySelectorAll(sel));
    const refs=all('a[data-word-note-ref]').map(a=>[a.dataset.wordNoteRef,a.textContent,linked(a,'wordNoteKey')]);
    const parts=all('[data-word-note-key]').map(n=>{
      const box=n.getBoundingClientRect(),back=n.querySelector('a[data-word-note-back]');
      return {id:n.dataset.wordNoteKey,continued:n.hasAttribute('data-word-footnote-continuation'),
        backlink:back&&[back.textContent,linked(back,'wordNoteRef')],text:n.querySelector('.word-note-content').textContent,
        visible:box.height>0&&box.top>=bounds.top-1&&box.bottom<=bounds.bottom+1};
    });
    return {number:+sheet.dataset.documentPage,refs,parts};
  });
}
async function run(c,long){
  const key=long?'qc-long-note':'qc-same-notes',id=long?'WC-136':'WC-134';
  const context={...c,passed:(...ids)=>c.passed(...ids.map(id=>id.replace(/^UI-/u,'')))};
  const d=await layoutRibbonScenario(context,key,noteFixtures[Number(long)],shape);
  const update=async(label,command)=>{
    const before=await d.status(),id=await c.activeDocument();
    await d.edit(label,async()=>{
      let result=await c.host.runtime.dispatch('tool.invoke',{workspace:c.workspace.id,name:'document_edit',input:{id,revision:before.revision,command}});
      if(result.detailResource)result=JSON.parse(c.host.runtime.resources.bytes(result.detailResource).toString());
      assert.ok(result.ok,result.text);
      const receipt=JSON.parse(result.text);assert.equal(receipt.change.origin,'agent');
      d.note(label+'-agent',{kind:command.kind,base:before.revision,changed:receipt.change.changedParts});
    });
  };
  if(long){
    const n=d.original.footnotes.find(n=>n.id==='2');
    await update('rich',{kind:'word.updateNote',noteType:'footnote',noteId:'2',text:n.text.replace('START-OF-LONG-NOTE','REVISED-LONG-NOTE')});
    const latest=(await d.word()).footnotes.find(n=>n.id==='2');
    assert.ok(latest.blocks[0].runs.some(r=>r.bold&&r.text.includes('REVISED-LONG-NOTE')));
    assert.equal(latest.blocks.length,6);
  }else{
    for(const [offset,text] of [[2,'First note'],[5,'Second note']])
      await update('at-'+offset,{kind:'word.insertNote',noteType:'footnote',paragraphId:d.original.blocks[1].id,offset,text});
  }
  const check=async label=>{
    const paper=await c.evaluate('('+pages+')()');
    const summary=paper.map(p=>({...p,parts:p.parts.map(({text,...info})=>({...info,length:text.length,sha:digest(text)}))}));
    d.note(label+'-pages',{summary});
    const all=paper.flatMap(p=>p.parts);
    const refs=paper.flatMap(p=>p.refs);
    assert.deepEqual(refs,[[1],[2]].map(([i])=>['footnote:'+i,String(i),'footnote:'+i]));
    if(!long)assert.ok(paper.some(p=>p.refs.length===2&&p.parts.length===2));
    else assert.ok(paper.some(p=>p.parts.some(n=>n.continued)));
    for(const n of (await d.word()).footnotes){
      const key='footnote:'+n.id,entries=all.filter(e=>e.id===key);
      assert.ok(entries.length);assert.ok(entries.every(e=>e.visible));
      assert.deepEqual(entries[0].backlink,[n.id,key]);
      assert.ok(entries.slice(1).every(e=>e.continued&&!e.backlink));
      assert.equal(entries.map(e=>e.text).join(''),n.blocks.map(b=>b.text).join(''));
      assert.ok(paper.some(p=>p.refs.some(r=>r[0]===key)&&p.parts.some(e=>e.id===key&&!e.continued)));
    }
    for(const [s,tag] of [['[data-word-note-key]','first'],...(long?[['[data-word-footnote-continuation]','next']]:[])]){
      await c.evaluate('document.querySelector('+JSON.stringify(s)+').scrollIntoView({block:"center"})');
      await d.idle();await c.shot(key+'-'+label+'-'+tag);
    }
    return summary;
  };
  const edited=await check('edited');await d.cold('notes');
  assert.deepEqual(await check('reopened'),edited);d.finish(id);
}
export const qcSameNotes=c=>run(c,false);
export const qcLongNote=c=>run(c,true);
