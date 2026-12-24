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
import {open} from './check-docx-story-paper-desktop.mjs';
import {installMemoryClipboard} from './docx-memory-clipboard.mjs';
import {pair,range,paras,target,collisions} from './docx-list-paste-fixture.mjs';

export {pair};
export const pasteListSource=c=>paste(c,false);
export const pasteListDestination=c=>paste(c,true);
const line=p=>'.document-body .office-page p[data-paragraph="'+p.id+'"]';
const action=label=>'.document-ribbon:not([hidden]) button[aria-label="'+label+'"]:enabled';
const marker=p=>p.listMarker?.text;
const sample=(w,n)=>paras(w).slice(4,4+n);
const capture=rows=>rows.map(p=>[p.text,p.numberingId,p.numberingLevel,marker(p),
  p.paragraphFormat?.leftIndent,p.paragraphFormat?.hangingIndent,p.numberingDefinition?.start]);

async function paste(c,match){
  const key=match?'paste-list-destination':'paste-list-source';
  const clip=await installMemoryClipboard(c);
  try{
    const src=await open(c,pair[0],key+'-copy',collisions);
    const parts=range(src.word),[first,a,b]=parts;
    assert.deepEqual(parts.map(marker),['6.','7.','8.']);assert.equal(src.word.sections.length,2);
    await c.evaluate('document.querySelector('+JSON.stringify(line(a))+').scrollIntoView({block:"center"})');
    await src.idle();await src.d.clickGlyph(line(a),1);
    await src.d.select(line(a),line(b),0,b.text.length);
    await src.click(action('复制'));
    const data=await c.until(async()=>{const x=await clip.read();return x['text/html']&&x},'two numbered items');
    assert.match(data['text/html'],/data-echo-word-list/u);
    assert.equal(data['text/plain'].replaceAll('\r',''),a.text+'\n'+b.text);
    assert.equal((await src.d.status()).cursor,0);
    src.log('copied',{levels:capture(parts),start:first.numberingDefinition.start});await c.shot(key+'-copied');
    await c.toggleMax(false);
    const dst=await open(c,pair[1],key),{d,test,log,round,save,edit,idle}=dst;
    const before=capture(sample(dst.word,4));
    await edit(()=>test.edit(target(dst.word)));
    const model=async n=>capture(sample(await d.word(),n));
    const ready=await model(4);
    const [left,right]=sample(await d.word(),2);
    assert.equal(right.numberingId,a.numberingId);
    assert.deepEqual(ready.slice(0,2).map(p=>p[3]),['2.','3.']);
    // The history cursor may advance before the page replaces the old paragraph.
    // Its last glyph shifts by the list indent on both undo and redo.
    const onPaper=(expected,stage)=>c.until(()=>c.evaluate(`(()=>{
      const p=document.querySelector(${JSON.stringify(line(right))});
      return p?.textContent===${JSON.stringify(right.text)} &&
        (p.querySelector('.word-list-marker')?.dataset.listMarker??null)===${JSON.stringify(expected[1][3]??null)};
    })()`),'list target on paper '+stage);
    await onPaper(ready,'initial');
    await round(async stage=>{
      const expected=stage==='undo'?before:ready;
      assert.deepEqual(await model(4),expected);
      await onPaper(expected,stage);
    });
    await d.clickGlyph(line(right),right.text.length);await idle();
    const cursor=await d.cursor();assert.equal(cursor.id,right.id);assert.equal(cursor.offset,right.text.length);
    const inspect=async(tag,useDestination,extra=false)=>{
      const labels=['2.','3.',...(useDestination?['4.','5.']:['7.','8.'])];
      if(extra)labels.push(useDestination?'6.':'9.');
      const ps=sample(await d.word(),labels.length);
      const result=capture(ps);log(tag,{result});
      assert.deepEqual(ps.map(p=>p.text),[left.text,right.text,a.text,b.text,...(extra?['']:[])]);
      assert.deepEqual(ps.map(marker),labels);
      assert.deepEqual(result.slice(0,2),ready.slice(0,2));
      for(const row of ps.slice(2)){
        assert.equal(row.numberingId===left.numberingId,useDestination);
        assert.equal(row.numberingId,ps[2].numberingId);assert.equal(row.numberingLevel,0);
        assert.equal(row.paragraphFormat.leftIndent,useDestination?42:24);
        assert.equal(row.numberingDefinition.start,useDestination?2:7);
      }
      const selectors=ps.map(p=>line(p)+' .word-list-marker');
      await c.until(async()=>JSON.stringify(await c.evaluate(JSON.stringify(selectors)+'.map(q=>document.querySelector(q)?.dataset.listMarker)'))===JSON.stringify(labels),'paper '+tag);
      return result;
    };
    await edit(()=>dst.click(action('粘贴')));
    await inspect('default source',false);await c.shot(key+'-before-options');
    const depth=(await d.status()).cursor;
    const switchTo=async destination=>{
      await dst.click('.word-paste-result button[aria-label="粘贴选项"]');
      await dst.click('[role=menuitemradio][aria-label="'+(destination?'匹配目标格式':'保留源格式')+'"]');
      await c.until(async()=>marker(sample(await d.word(),4)[2])===(destination?'4.':'7.'),'paste option');
      assert.equal((await d.status()).cursor,depth);
      await inspect(destination?'match':'keep',destination);
    };
    await switchTo(true);if(!match)await switchTo(false);
    await round(async stage=>{
      if(stage==='undo')assert.deepEqual(await model(4),ready);
      else await inspect(stage,match);
    });
    const tail=sample(await d.word(),4)[3];
    await d.clickGlyph(line(tail),tail.text.length);await idle();
    await edit(()=>d.press('Enter','Enter',13));
    await inspect('next item',match,true);
    await round(stage=>inspect('enter '+stage,match,stage==='redo'));
    await c.shot(key+'-next');await save();
    await inspect('cold',match,true);await c.shot(key+'-cold');
    c.passed(match?'UI-E050-target':'UI-E050-source');
  }finally{await clip.dispose()}
}
