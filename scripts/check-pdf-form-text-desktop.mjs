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
import {numberedFormFixture} from './pdf-form-text-fixture.mjs';
import {checkSessionDesktop} from './check-document-session-desktop.mjs';
const nested=process.env.MOKREW_PDF_REVISION==='nested';
export const formTextSamples=[numberedFormFixture(nested).name];
export async function checkFormText(ctx){
  const {firstChat,selectChat,rail,ui,hit,until,evaluate,call,shot}=ctx;
  const chat='[data-session='+JSON.stringify(firstChat.id)+'] .tree-label';
  if(!await evaluate('Boolean('+ui(chat)+')'))await rail('sessions');
  await until(()=>evaluate('Boolean('+ui(chat)+')'),'chat scope');
  await selectChat(firstChat.id);
  if(!await evaluate('Boolean('+ui('.file-list')+')'))await rail('files');
  const page='.pdf-stage[data-page="1"]:not([hidden])';
  const initial='CARD 417',changed='CARD 418';
  const key=async(key,windowsVirtualKeyCode)=>{
    const event={key,code:key,windowsVirtualKeyCode};
    await call('Input.dispatchKeyEvent',{type:'keyDown',...event,...(key==='Enter'?{text:'\r',unmodifiedText:'\r'}:{})});
    await call('Input.dispatchKeyEvent',{type:'keyUp',...event});
  };
  await checkSessionDesktop(ctx,{
    name:formTextSamples[0],surface:page+' canvas.pdf-page',initial,changed,scope:{session:firstChat.id},
    async show(value){
      await until(()=>evaluate(`(()=>{
        const cards=[...document.querySelectorAll(${JSON.stringify(page+' .pdf-text span')})]
          .filter(e=>e.textContent.startsWith('CARD ')).sort((a,b)=>a.getBoundingClientRect().x-b.getBoundingClientRect().x);
        return cards.length===2&&cards[0].textContent==='CARD 417'&&cards[1].textContent===${JSON.stringify(value)};
      })()`),'show only the right instance as '+value);
    },
    async query(read){
      const reply=await read({pdf:{scope:'text',page:1,lastPage:2}});
      const [left,target,footer,second,last]=reply.content.items;
      assert.deepEqual([left.text,second.text,footer.text,last.text],[initial,initial,'SAME FOOTER','SAME FOOTER']);
      assert.ok(target.x>220 && left.x<120 && second.x<120);
      assert.equal(footer.editTarget,undefined);
      if(reply.document?.source==='session'){
        assert.equal(target.editTarget.formText.calls.length,nested?2:1);
        assert.equal(target.editTarget.operatorIndex,6);
        assert.equal(left.editTarget.formText.leaf.streamObjectNumber,6);
        assert.equal(second.editTarget.formText.leaf.streamObjectNumber,6);
      }else assert.equal(target.editTarget,undefined);
      return {reply,target,value:target.text};
    },
    async manual(){
      await hit('edit page text','.document-ribbon:not([hidden]) [role=tab][aria-label="编辑"]');
      await until(()=>evaluate(`(()=>{
        const items=[...document.querySelectorAll(${JSON.stringify(page+' [data-pdf-inline-text-target]')})]
          .filter(e=>e.textContent==='CARD 417').sort((a,b)=>a.getBoundingClientRect().x-b.getBoundingClientRect().x);
        if(items.length!==2)return false;
        items[1].scrollIntoView({block:'center'});items[1].focus();
        return document.activeElement===items[1];
      })()`),'focus second invocation by position');
      await key('F2',113);
      const editor=ui(page+' .pdf-inline-text-input');
      await until(()=>evaluate('document.activeElement==='+editor),'open right instance');
      await evaluate(editor+'.setSelectionRange(7,8)');
      await call('Input.insertText',{text:'8'});
      assert.equal(await evaluate(editor+'.value'),changed);
      await shot('isolated-number-draft');
      await key('Enter',13);
    },
    agent:({target})=>({kind:'pdf.replaceText',target:target.editTarget,pageNumber:1,flow:'preserve-position',replacements:[{start:7,end:8,text:'8'}]}),
    compare:(a,b)=>{
      assert.deepEqual(a.target.transform,b.target.transform);
      assert.deepEqual(a.target.contentSource.streamReference,b.target.contentSource.streamReference);
      assert.equal(a.value,b.value);
    },
  });
}
