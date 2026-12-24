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
import {join} from 'node:path';
import {writeFileSync} from 'node:fs';
import {checkSessionDesktop} from './check-document-session-desktop.mjs';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';

export const noteFiles=['arch07-note-6133596b35bf.docx'];
const text=Array.from({length:20},(_,i)=>'Part'+(1000+i)).join(' ');
const id='word:para:71000007';
const surface='.document-body .office-page[data-document-page]';
const line=surface+' p[data-paragraph="'+id+'"]';
const ribbon='.document-ribbon:not([hidden])';
function layout(){
  return [...document.querySelectorAll('.document-body .office-page[data-document-page]')].map(page=>{
    const top=page.getBoundingClientRect().top;
    const list=selector=>[...page.querySelectorAll(selector)].map(node=>{
      const rect=node.getBoundingClientRect();
      return {text:node.textContent,id:node.dataset.wordNoteRef??node.dataset.wordNoteKey??node.dataset.paragraph,
        top:rect.top-top,bottom:rect.bottom-top};
    });
    return {body:list('p[data-paragraph="word:para:71000007"]'),fields:list('[data-word-page-field]').map(v=>v.text),
      marks:list('a[data-word-note-ref]'),notes:list('[data-word-note-key]')};
  });
}
export async function checkAddNote(ctx){
  const {until,evaluate,ui,mouseClick,savedChecklistSamples}=ctx;
  const {clickGlyph}=localDocxDriver(ctx);
  const pages=[];
  await checkSessionDesktop(ctx,{
    name:noteFiles[0],surface,initial:0,changed:1,
    async show(n){
      const current=await until(async()=>{
        const all=await evaluate('('+layout.toString()+')()');
        if(all.length!==n+1||all.flatMap(p=>p.marks).length!==n||all.flatMap(p=>p.notes).length!==n)return;
        if(all[0].fields.join('/')!==(n?'1/2/2':'1/1/1'))return;
        if(!all.at(-1).body.at(-1)?.text.endsWith(n?'Final1':'Final'))return;
        return all;
      },'reference, note and page fields in one layout');
      const body=current.flatMap(p=>p.body).map(b=>b.text).join('');
      assert.equal(body,n?'A\nB\nFinal1':'A\nB\nFinal');
      if(n){
        assert.equal(current[0].notes.length,0);
        const {marks,notes,body}=current[1];
        assert.equal(marks[0].id,notes[0].id);
        assert.equal(marks[0].text,'1');assert.ok(notes[0].text.endsWith(text));
        assert.ok(marks[0].top>=body[0].top && marks[0].bottom<=body[0].bottom && notes[0].top>=body[0].bottom);
      }
      pages.push(current);
      writeFileSync(join(savedChecklistSamples,'landing.json'),JSON.stringify(pages,null,2));
    },
    async query(read){
      const find=query=>read({word:{scope:'search',storyId:'*',query}});
      const reply=await find('Final'),notes=await find('Part1000');
      const target=reply.content.word.items.find(item=>item.paragraphId===id);
      assert.ok(target);assert.equal(target.storyKind,'body');
      const matches=notes.content.word.items;
      assert.ok(matches.every(m=>m.storyKind==='footnote'));
      if(matches.length)assert.equal(matches.length,1);
      return {reply,value:matches.length,notes:matches,target};
    },
    async manual(){
      await clickGlyph(line,1);
      await evaluate('(()=>{const p='+ui(line)+';const walker=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);'+
        'let node;while(node=walker.nextNode())if(node.data.endsWith("Final")){getSelection().collapse(node,node.length);'+
        'node.parentElement.dispatchEvent(new PointerEvent("pointerup",{bubbles:true}));return true} throw Error("Final missing")})()');
      await evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(done)))');
      await mouseClick(ribbon+' [data-office-tab=reference]');
      await mouseClick(ribbon+' button[aria-label="脚注"]');
      await until(()=>evaluate('Boolean('+ui('.form-popover textarea')+')'),'note input');
      await evaluate('(()=>{const form=document.querySelector(".form-popover form");form.querySelector("textarea").value='+
        JSON.stringify(text)+';form.requestSubmit()})()');
    },
    agent({target}){return {kind:'word.insertNote',paragraphId:target.paragraphId,offset:9,noteType:'footnote',text}},
    compare(a,b){assert.equal(a.notes[0].paragraphId,b.notes[0].paragraphId)},
  });
}
