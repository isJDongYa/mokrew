import assert from 'node:assert/strict';
import { checkSessionDesktop } from './check-document-session-desktop.mjs';

export const sessionFixtures=['arch07-D417-d1983d44.docx'];
export async function checkSession417(ctx) {
  const {ui,until,evaluate,call}=ctx;
  const surface='.document-body .office-page[data-document-page="1"]';
  const target=ui(surface+' p[data-paragraph]');
  await checkSessionDesktop(ctx,{
    name:sessionFixtures[0],surface,initial:'ALPHA 417',changed:'ALPHA 419',
    show:expected=>until(()=>evaluate(target+'?.textContent.trim()==='+JSON.stringify(expected)),'DOCX title '+expected),
    async query(read) {
      const id=(await read({})).content.word.firstEditablePosition.paragraphId;
      const reply=await read({word:{scope:'paragraph',id}});
      return {value:reply.content.word.text,reply,id};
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
        getSelection().setBaseAndExtent(...point(8),...point(9));
      })()`);
      await evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
      await call('Input.insertText',{text:'9'});
    },
    agent:({id})=>({kind:'word.editTextSelection',paragraphId:id,startOffset:8,endOffset:9,text:'9'}),
    compare:(a,b)=>assert.deepEqual(a.reply.content.word.runs,b.reply.content.word.runs),
  });
}
