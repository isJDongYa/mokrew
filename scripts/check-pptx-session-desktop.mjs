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
import { commitSlideText, selectSlideText } from './check-pptx-text-input.mjs';

const long=process.env.MOKREW_PPTX_417_EDIT==='round2';
const rebound=process.env.MOKREW_PPTX_417_EDIT==='rebound';
const media=process.env.MOKREW_PPTX_417_EDIT==='media';
const initial=media?'Live dispatch cue board':'ALPHA 417';
const composition=process.env.MOKREW_PPTX_417_EDIT==='composition';
const suffix=composition?'中文':long?'273':'2';
export const sessionFixtures=[media?'arch07-renumbered-36be5764d736.pptx':rebound?'arch07-pages-6bfcdeca99b1.pptx':long?'arch07-round2-6eee26ac0f8f.pptx':'arch07-P417-8c10f25f.pptx'];
export async function checkSession417(ctx) {
  const {call,until,evaluate,ui}=ctx;
  const surface='.slide-surface[data-document-page="1"]:not([hidden])';
  const title=ui(surface+' [data-slide-text-object="slide:'+(media?'8':'2')+'"]');
  await checkSessionDesktop(ctx,{
    name:sessionFixtures[0],surface,initial,changed:initial+suffix,
    show:text=>until(()=>evaluate(title+'?.textContent.trim()==='+JSON.stringify(text)),'PPTX title '+text),
    async query(read) {
      const {content}=await read({pptx:{scope:'slide',page:1}});
      const slideId=content.pptx.slide.slideId;
      const {shapeId}=content.pptx.shapes.items.find(item=>item.name===(media?'Presentation title':long?'Marker':'Native marker'));
      const reply=await read({pptx:{scope:'shape',slideId,shapeId,snapshot:content.snapshot,detail:true}});
      assert.equal(reply.content.snapshot,content.snapshot);
      if (reply.document.readSource==='saved') assert.equal(reply.content.snapshot,'source@'+reply.document.version);
      if(media){
        const control=await read({pptx:{scope:'shape',slideId,shapeId:'4',snapshot:content.snapshot,detail:true}});
        assert.equal(control.content.pptx.shape.text,'Intake gate');
        return {reply,slideId,shapeId,value:reply.content.pptx.shape.text,control:control.content.pptx.shape};
      }
      if(rebound){
        const second=await read({pptx:{scope:'slide',page:2,snapshot:content.snapshot}});
        const other=second.content.pptx.slide.slideId;
        assert.notEqual(slideId,other);
        const control=await read({pptx:{scope:'shape',slideId:other,shapeId,snapshot:content.snapshot,detail:true}});
        assert.equal(control.content.pptx.shape.text,'CONTROL 417');
        assert.equal(control.content.snapshot,reply.content.snapshot);
        return {reply,slideId,shapeId,value:reply.content.pptx.shape.text,control:control.content.pptx.shape,other};
      }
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
      if(composition){
        const {composeTitle}=await import('./check-pptx-composition-revision.mjs');
        await composeTitle(ctx,surface,editor,value,suffix);
      }else await call('Input.insertText',{text:suffix});
      await commitSlideText(ctx);
    },
    agent:({slideId,value,shapeId})=>long?{
      kind:'presentation.setShapeTextCharacters',slideId,shapeId,
      replacements:[{paragraphIndex:0,runIndex:1,expected:'417',text:'417'+suffix}],
    }:{kind:'presentation.replaceText',slideId,search:value,replacement:value+suffix},
    compare:(a,b)=>assert.deepEqual(a.reply.content.pptx.shape.position,b.reply.content.pptx.shape.position),
  });
}
