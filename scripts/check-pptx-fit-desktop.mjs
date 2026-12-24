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
import {checkSessionDesktop} from './check-document-session-desktop.mjs';
import {commitSlideText,selectSlideText} from './check-pptx-text-input.mjs';
const n=Number(process.env.MOKREW_PPTX_FIT_LENGTH ?? 17);
const base={17:'shrink-16-0e740cc2b025',41:'shrink-40-39e1fdab30d1'};
const parts={17:1,41:1,320:4,1280:16};
assert.ok(Object.hasOwn(parts, n), "MOKREW_PPTX_FIT_LENGTH must be 17, 41, 320 or 1280");
export const fitFixtures=['arch07-'+(base[n]??'input-b0d15b5a6861')+'.pptx'];
export async function checkFitRevisions(ctx){
  const {call,until,evaluate,ui}=ctx;
  const surface='.slide-surface[data-document-page="1"]:not([hidden])';
  const title=ui(surface+' [data-slide-text-object="slide:3"]');
  const number=k=>'1234567890'.repeat(Math.ceil(k/10)).slice(0,k);
  const paragraphs=Array.from({length:parts[n]},()=>({runs:[{text:number(n/parts[n]),fontFamily:'Courier New',fontSize:24}]}));
  const changed=paragraphs.map(p=>p.runs[0].text).join('\n');
  await checkSessionDesktop(ctx,{
    name:fitFixtures[0],surface,initial:number(base[n]?n-1:8),changed,
    show:text=>until(()=>evaluate('('+title+'?.textContent??"").replace(/\\s/gu,"")==='+JSON.stringify(text.replace(/\s/gu,''))),'rendered slide text length '+text.length),
    async query(read){
      const {content}=await read({pptx:{scope:'slide',page:1}});
      const slideId=content.pptx.slide.slideId;
      const {shapeId}=content.pptx.shapes.items.find(item=>item.name==='Shrink');
      const reply=await read({pptx:{scope:'shape',slideId,shapeId,snapshot:content.snapshot,detail:true}});
      assert.equal(reply.content.snapshot,content.snapshot);
      const paragraphs=await read({pptx:{scope:'text',slideId,shapeId,snapshot:content.snapshot,limit:20}});
      assert.equal(paragraphs.content.snapshot,content.snapshot);
      const value=paragraphs.content.pptx.paragraphs.items.map(p=>p.text).join('\n');
      assert.equal(value.length,reply.content.pptx.shape.textLength??reply.content.pptx.shape.text.length);
      return {reply,slideId,shapeId,value};
    },
    async manual({shapeId,value}){
      const owner=surface+' [data-slide-shape="'+shapeId+'"]';
      const editor=ui(owner+' [data-slide-inline-editor]');
      await until(()=>evaluate('Boolean('+ui(owner)+')'),'mount slide text owner');
      await evaluate(ui(owner)+'.focus({preventScroll:true})');
      for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'F2',code:'F2',windowsVirtualKeyCode:113});
      await until(()=>evaluate('document.activeElement==='+editor),'inline slide text');
      await evaluate(selectSlideText(editor,value.length));
      await call('Input.insertText',{text:changed.slice(value.length)});
      await commitSlideText(ctx);
    },
    agent:({slideId,shapeId})=>({kind:'presentation.setShapeText',slideId,shapeId,paragraphs}),
    compare:(x,y)=>assert.deepEqual(x.reply.content.pptx.shape.position,y.reply.content.pptx.shape.position),
  });
}
