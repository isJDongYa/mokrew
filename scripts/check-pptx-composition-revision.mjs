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
import {selectSlideText} from './check-pptx-text-input.mjs';

// Exercise Chromium's real composition lifecycle without switching the host keyboard.
export async function composeTitle(ctx,surface,editor,value,text){
  const {call,hit,ui,until,evaluate,shot,activeDocument,host,savedChecklistSamples}=ctx;
  const id=await activeDocument(),state=()=>host.runtime.dispatch('document.status',{id});
  const native=host.runtime.tree.startById('mokrew.document.pptx').get(id).native;
  const root=native.ast(),start=await state(),events=[];
  const popup=()=>evaluate('(()=>{const s='+ui(surface)+',e='+editor+';return {width:s.getBoundingClientRect().width,'+
    'text:e?.textContent,active:document.activeElement===e,marked:e?.hasAttribute("data-slide-text-composing")}})()');
  const compose=text=>call('Input.imeSetComposition',{text,selectionStart:text.length,selectionEnd:text.length});
  const inspect=async(stage,content,composing)=>{
    const view=await popup();
    console.log('composition',stage,JSON.stringify(view));
    assert.equal(view.text,content);assert.equal(view.marked,composing);assert.equal(view.active,true);
    const {historyNode,revision,cursor,dirty}=await state();
    assert.deepEqual([historyNode,revision,cursor,dirty],[start.historyNode,start.revision,start.cursor,start.dirty]);
    assert.equal(native.ast(),root);assert.equal(root.presentation.slides[0].elements[0].text,value);
    events.push({stage,view,historyNode,revision,cursor,dirty});
    writeFileSync(join(savedChecklistSamples,'composition.json'),JSON.stringify(events,null,2));
    return view;
  };
  await compose('zhong');
  const marked=await inspect('marked',value+'zhong',true);
  await hit('zoom during composition','.slide-status-tools button[aria-label="放大"]');
  await until(async()=>(await popup()).width>marked.width,'actual zoom change during composition');
  await inspect('zoomed',value+'zhong',true);
  await shot('composition-zoomed');
  await compose('');
  await inspect('cancelled',value,false);
  await evaluate(selectSlideText(editor,value.length));
  await compose('zhongwen');await inspect('again',value+'zhongwen',true);
  await call('Input.insertText',{text});await inspect('confirmed',value+text,false);
}
