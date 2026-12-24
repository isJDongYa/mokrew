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
import { checkSessionDesktop } from './check-document-session-desktop.mjs';

const scenario=process.env.MOKREW_DOCX_417_EDIT ?? 'replace';
const [startOffset,endOffset,text,changed]={
  replace:[8,9,'9','ALPHA 419'], digits:[9,9,'2','ALPHA 4172'],
  prefix:[6,6,'2','ALPHA 2417'], spaces:[8,9,'9','ALPHA 419'],
}[scenario];
export const sessionFixtures=[scenario==='spaces'?'arch07-D417-space-e422755bd627.docx':'arch07-D417-d1983d44.docx'];
export async function checkSession417(ctx) {
  const {ui,until,evaluate,call}=ctx;
  const surface='.document-body .office-page[data-document-page="1"]';
  const target=ui(surface+' p[data-paragraph]');
  await checkSessionDesktop(ctx,{
    name:sessionFixtures[0],surface,initial:'ALPHA 417',changed,
    show:expected=>until(()=>evaluate(target+'?.textContent.trim()==='+JSON.stringify(expected)),'DOCX title '+expected),
    async query(read) {
      const id=(await read({})).content.word.firstEditablePosition.paragraphId;
      const reply=await read({word:{scope:'paragraph',id}});
      const {runs,text:value}=reply.content.word;
      const prefix=value==='ALPHA 2417'?'ALPHA 2':'ALPHA ';
      assert.deepEqual(runs.map(run=>[run.text,!!run.bold,run.fontSize,run.color]),[
        [prefix,true,26,undefined],[value.slice(prefix.length),false,26,'#006A7C'],
      ]);
      const controls=[];
      if (scenario==='spaces') {
        for(const [key,expected] of [['word:para:E0000001','CONTROL   /   Second paragraph  '],['word:para:E1000000','']]) {
          const other=await read({word:{scope:'paragraph',id:key}});
          assert.equal(other.document.revision,reply.document.revision);
          assert.equal(other.content.word.text,expected);
          controls.push({id:key,text:expected,codes:Array.from(expected,ch=>ch.codePointAt(0))});
        }
      }
      return {value,reply,id,controls};
    },
    async manual({id}) {
      await until(()=>evaluate(target+'?.isContentEditable'),'editable title');
      assert.equal(await evaluate(target+'.dataset.paragraph'),id);
      await evaluate(`(()=>{
        const p=${target};
        p.closest('[contenteditable=true]').focus();
        function point(i) {
          const walker=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);
          for (let n;n=walker.nextNode();) {if (i<=n.length) return [n,i]; i-=n.length}
          throw Error('Missing character');
        }
        getSelection().setBaseAndExtent(...point(${startOffset}),...point(${endOffset}));
      })()`);
      await evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
      await call('Input.insertText',{text});
    },
    agent:({id})=>({kind:'word.editTextSelection',paragraphId:id,startOffset,endOffset,text}),
    compare:(a,b)=>assert.deepEqual(a.reply.content.word.runs,b.reply.content.word.runs),
  });
}
