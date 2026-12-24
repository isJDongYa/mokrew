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
import {storyEdit} from './docx-page-story-cases.mjs';

export const storyInputs=['arch07-stories-77f29175233b.docx'];
export async function checkStoryRevisions(ctx){
  const {evaluate,ui,until,call,mousePoint,click}=ctx;
  const surface='.document-body .office-page[data-document-page="1"]';
  const footer=surface+' > footer',dialog='.word-story-dialog[open]';
  const control=label=>dialog+' [aria-label="'+label+'"]';
  const initial='Metrology workshop',changed='Review 419';
  await checkSessionDesktop(ctx,{
    name:storyInputs[0],surface,initial,changed,
    async show(expected){
      await until(()=>evaluate(ui(footer)+'?.textContent.includes('+JSON.stringify(expected)+')'),'footer '+expected);
      await until(()=>evaluate(ui(surface+' > header')+'?.textContent.includes("Channel 417")'),'header control');
    },
    async query(read){
      const query=word=>read({word});
      const entries=await query({scope:'stories'});
      const footer=entries.content.word.items.find(v=>v.kind==='footer');
      const matches=await query({scope:'search',query:'Channel 417',storyId:'*'});
      const hits=matches.content.word.items;
      assert.deepEqual(hits.map(h=>h.storyKind).sort(),['body','footnote','header']);
      assert.equal(new Set(hits.map(h=>h.paragraphId)).size,3);
      const paragraphs=[];
      for(const hit of hits){
        const {storyId,paragraphId:id}=hit;
        const item=await query({scope:'paragraph',storyId,id});
        assert.equal(item.content.word.text,'Channel 417');assert.equal(item.document.revision,matches.document.revision);
        paragraphs.push(item.content.word);
      }
      const reply=await query({scope:'stories',id:footer.id});
      assert.equal(reply.document.revision,matches.document.revision);
      return {reply,hits,paragraphs,sectionId:footer.references[0].sectionId,value:reply.content.word.items[0].preview};
    },
    async manual(){
      await evaluate(ui(footer)+'.scrollIntoView({block:"center"})');
      const position=await mousePoint(footer);
      for(const clickCount of [1,2]){
        await call('Input.dispatchMouseEvent',{...position,type:'mousePressed',button:'left',buttons:1,clickCount});
        await call('Input.dispatchMouseEvent',{...position,type:'mouseReleased',button:'left',clickCount});
      }
      const settings=footer+'[data-word-story-active] [aria-label="页眉页脚设置"]';
      await until(()=>evaluate('!!'+ui(settings)),'active footer');
      await click(settings);
      const ready=()=>until(()=>evaluate('!!'+ui(dialog+' fieldset:not(:disabled)')),'story settings');
      await ready();
      assert.equal(await evaluate(ui(control('内容'))+'.value'),initial);
      await evaluate(`(()=>{const field=${ui(control('内容'))};field.value=${JSON.stringify(changed)};field.dispatchEvent(new InputEvent('input',{bubbles:true}));})()`);
      await click(control('应用文字'));
      await ready();
      await until(()=>evaluate(ui(footer)+'?.textContent.includes('+JSON.stringify(changed)+')'),'committed footer');
      await click(control('关闭'));
      await until(()=>evaluate('!'+ui(dialog)),'leave story dialog');
      const done='[data-word-story-active] button[aria-label="关闭页眉页脚编辑"]';
      if(await evaluate('!!'+ui(done)))await click(done);
    },
    agent:({sectionId})=>storyEdit(sectionId,'setText',{story:'footer',type:'default',paragraph:0,slot:0,text:changed}),
    compare:(a,b)=>assert.deepEqual(a.hits,b.hits),
  });
}
