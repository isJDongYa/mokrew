import assert from 'node:assert/strict';
import { checkSessionDesktop } from './check-document-session-desktop.mjs';
import { commitSlideText, selectSlideText } from './check-pptx-text-input.mjs';

const long=process.env.MOKREW_PPTX_417_EDIT==='round2';
const suffix=long?'273':'2';
export const sessionFixtures=[long?'arch07-round2-6eee26ac0f8f.pptx':'arch07-P417-8c10f25f.pptx'];
export async function checkSession417(ctx) {
  const {call,until,evaluate,ui}=ctx;
  const surface='.slide-surface[data-document-page="1"]:not([hidden])';
  const title=ui(surface+' [data-slide-text-object="slide:2"]');
  await checkSessionDesktop(ctx,{
    name:sessionFixtures[0],surface,initial:'ALPHA 417',changed:'ALPHA 417'+suffix,
    show:text=>until(()=>evaluate(title+'?.textContent.trim()==='+JSON.stringify(text)),'PPTX title '+text),
    async query(read) {
      const {content}=await read({pptx:{scope:'slide',page:1}});
      const slideId=content.pptx.slide.slideId;
      const {shapeId}=content.pptx.shapes.items.find(item=>item.name===(long?'Marker':'Native marker'));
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
      await call('Input.insertText',{text:suffix});
      await commitSlideText(ctx);
    },
    agent:({slideId,value,shapeId})=>long?{
      kind:'presentation.setShapeTextCharacters',slideId,shapeId,
      replacements:[{paragraphIndex:0,runIndex:1,expected:'417',text:'417'+suffix}],
    }:{kind:'presentation.replaceText',slideId,search:value,replacement:value+suffix},
    compare:(a,b)=>assert.deepEqual(a.reply.content.pptx.shape.position,b.reply.content.pptx.shape.position),
  });
}
