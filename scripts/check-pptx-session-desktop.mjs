import assert from 'node:assert/strict';
import { checkSessionDesktop } from './check-document-session-desktop.mjs';
import { commitSlideText, selectSlideText } from './check-pptx-text-input.mjs';

export const sessionFixtures=['arch07-P417-8c10f25f.pptx'];
export async function checkSession417(ctx) {
  const {call,until,evaluate,ui}=ctx;
  const surface='.slide-surface[data-document-page="1"]:not([hidden])';
  const title=ui(surface+' [data-slide-text-object="slide:2"]');
  await checkSessionDesktop(ctx,{
    name:sessionFixtures[0],surface,initial:'ALPHA 417',changed:'ALPHA 4172',
    show:text=>until(()=>evaluate(title+'?.textContent.trim()==='+JSON.stringify(text)),'PPTX title '+text),
    async query(read) {
      const {content}=await read({pptx:{scope:'slide',page:1}});
      const slideId=content.pptx.slide.slideId;
      const {shapeId}=content.pptx.shapes.items.find(item=>item.name==='Native marker');
      const reply=await read({pptx:{scope:'shape',slideId,shapeId,snapshot:content.snapshot,detail:true}});
      assert.equal(reply.content.snapshot,content.snapshot);
      if (reply.document.readSource==='saved') assert.equal(reply.content.snapshot,'source@'+reply.document.version);
      return {reply,slideId,shapeId,value:reply.content.pptx.shape.text};
    },
    async manual({shapeId,value}) {
      const owner=surface+' [data-slide-shape="'+shapeId+'"]';
      const editor=ui(owner+' [data-slide-inline-editor]');
      await until(()=>evaluate('Boolean('+ui(owner)+')'),'mount the editable title shape');
      await evaluate(ui(owner)+'.focus({preventScroll:true})');
      for (const type of ['keyDown','keyUp'])
        await call('Input.dispatchKeyEvent',{type,key:'F2',code:'F2',windowsVirtualKeyCode:113});
      await until(()=>evaluate('document.activeElement==='+editor),'inline slide text');
      await evaluate(selectSlideText(editor,value.length));
      await call('Input.insertText',{text:'2'});
      await commitSlideText(ctx);
    },
    agent:({slideId,value})=>({kind:'presentation.replaceText',slideId,search:value,replacement:value+'2'}),
    compare:(a,b)=>assert.deepEqual(a.reply.content.pptx.shape.position,b.reply.content.pptx.shape.position),
  });
}
