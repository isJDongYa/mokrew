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

export const sessionFixtures=['arch07-R417-6664a25f.pdf'];
export async function checkSession417(ctx) {
  const {firstChat,selectChat,rail,ui,hit,until,evaluate,valueOf}=ctx;
  const chat='[data-session='+JSON.stringify(firstChat.id)+'] .tree-label';
  if (!await evaluate('Boolean('+ui(chat)+')')) await rail('sessions');
  await until(()=>evaluate('Boolean('+ui(chat)+')'),'first chat');
  await selectChat(firstChat.id);
  if (!await evaluate('Boolean('+ui('.file-list')+')')) await rail('files');
  const page='.pdf-stage[data-page="1"]:not([hidden])';
  const ribbon='.document-ribbon:not([hidden])';
  const dialog='.pdf-find-replace[open]';
  await checkSessionDesktop(ctx,{
    name:sessionFixtures[0],surface:page+' canvas.pdf-page',initial:'ALPHA 417',changed:'ALPHA 4172',
    scope:{session:firstChat.id},
    show:text=>until(()=>evaluate('[...document.querySelectorAll('+JSON.stringify(page+' .pdf-text span')+')]'
      +'.some(run=>run.textContent==='+JSON.stringify(text)+')'),'PDF title '+text),
    async query(read) {
      const reply=await read({pdf:{scope:'text',page:1}});
      const [title,control]=reply.content.items;
      assert.equal(control.text,'CONTROL  /  Native page text');
      return {reply,value:title.text};
    },
    async manual() {
      await hit('home',ribbon+' [role=tab][aria-label="开始"]');
      await hit('find',ribbon+' button[aria-label="查找替换"]');
      await valueOf(dialog+' input[aria-label="查找文字"]','417');
      await valueOf(dialog+' input[aria-label="替换为"]','4172');
      await hit('preview',dialog+' button[aria-label="预览替换范围"]');
      await hit('select title',dialog+' input[aria-label="确认第 1 项"]');
      await hit('commit',dialog+' button[aria-label="替换已确认项目"]');
    },
    agent:({reply,value})=>({kind:'pdf.replaceText',pageNumber:1,target:reply.content.items[0].editTarget,text:value+'2'}),
    compare:({reply:a},{reply:b})=>{
      const left=a.content.items[0],right=b.content.items[0];
      assert.equal(left.editTarget.nodeId,right.editTarget.nodeId);
      assert.deepEqual(left.style,right.style);
      assert.deepEqual(left.rect,right.rect);
    },
  });
}
