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
import {strFromU8} from 'fflate';
import {open} from './check-docx-story-paper-desktop.mjs';
import {fixtures,id,listLevels} from './docx-list-level-fixture.mjs';

export {fixtures};
export const listStandard=c=>check(c,true);
export const listExtensions=c=>check(c,false);

async function check(c,standard){
  const key=standard?'list-standard':'list-extensions';
  const {d,test,edit,round,save,log,idle}=await open(c,fixtures[0],key,(xml,parts)=>listLevels(xml,parts,standard));
  const row=n=>'p[data-paragraph="'+id(n)+'"]';
  const local=standard?['一百零一、','一百零二、']:['一○一、','一○二、'];
  const inspect=async(tag,changed=false)=>{
    const expected=['IV.','IV.BB)','4.28.6.','vi)','IX.',...local,'ΣΤ.','3.',...(changed?['XII.','XIII.']:['V.','VI.'])];
    const ps=await Promise.all(expected.map((_,i)=>test.read({scope:'paragraph',id:id(i+2),explainFormat:true})));
    const outline=(await test.read({scope:'outline'})).items;
    assert.deepEqual(ps.map(p=>p.listMarker.text),expected);
    assert.equal(outline[0].listMarker.chapterNumber,'IV');
    const [first,second,legal,,start,localRow]=ps.map(p=>p.format.numbering);
    assert.equal(first.effective.format,standard?'upperRoman':'custom');
    assert.equal(first.effective.customFormat,standard?'a':'I');
    assert.equal(second.effective.textStyle.color,'#245779');
    assert.equal(second.effective.textStyle.bold,true);
    assert.equal(second.effective.suffix,'tab');
    assert.equal(second.effective.paragraphFormat.leftIndent,90);
    assert.deepEqual(second.effective.paragraphFormat.tabStops,[{position:90,alignment:'num'}]);
    assert.equal(ps[1].directParagraphFormat.leftIndent,105);
    assert.equal(ps[1].paragraphFormat.leftIndent,105);
    assert.equal(ps[1].formatSources.leftIndent,'direct');
    assert.equal(ps[1].formatSources.hangingIndent,'numbering');
    assert.equal(legal.effective.legal,true);
    assert.equal(start.override.start,9);
    assert.equal(start.base.start,4);
    assert.equal(localRow.base.format,'upperLetter');
    assert.equal(localRow.override.level.format,standard?'chineseCountingThousand':'custom');
    assert.equal(ps[8].format.numbering.effective.customFormat,'unknownSequence');
    if(changed)assert.equal(ps[9].format.numbering.override.start,12);
    const selectors=expected.map((_,i)=>row(i+2)+' .word-list-marker');
    const paper=()=>c.evaluate(JSON.stringify(selectors)+'.map(q=>document.querySelector(q)?.dataset.listMarker)');
    await c.until(async()=>JSON.stringify(await paper())===JSON.stringify(expected),'list labels after '+tag);
    await idle();
    const picture=await test.read({scope:'paragraph',id:id(13),explainFormat:true});
    assert.equal(picture.listMarker.kind,'picture');
    log(tag,{expected,paper:await paper(),outline,rows:ps.map(p=>({numbering:p.format.numbering,
      direct:p.directParagraphFormat,sources:p.formatSources,marker:p.listMarker})),picture:picture.format.numbering});
  };
  await inspect('source');await c.shot(key+'-source');
  await edit(()=>test.edit({kind:'word.editList',action:'restart',startParagraphId:id(11),start:12}));
  await inspect('restart',true);await round(stage=>inspect(stage,stage==='redo'));
  await d.clickGlyph(row(1),0);await edit(()=>d.typing('List '));
  const title=async valid=>assert.equal((await test.read({scope:'paragraph',id:id(1)})).text,(valid?'List ':'')+'Harbor inspection register');
  await title(true);await round(stage=>title(stage==='redo'));
  await c.shot(key+'-restart');
  const {a,b}=await save();await inspect('reopened',true);await title(true);
  const raw=p=>strFromU8(p['word/numbering.xml']).match(/<w:abstractNum w:abstractNumId="301">[\s\S]*?<\/w:abstractNum>/u)?.[0];
  assert.match(raw(b),/w:format="unknownSequence"/u);
  assert.equal(raw(a),raw(b));
  await c.shot(key+'-reopened');c.passed(standard?'WM-20':'HX-28');
}
