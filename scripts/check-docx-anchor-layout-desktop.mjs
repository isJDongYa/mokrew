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
import {probe} from './check-docx-page-geometry-desktop.mjs';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';

export const bookFiles=['docx-30-actuator-release-print-layout.docx','docx-31-yard-switchgear-booklet.docx'];
export const storyFiles=['docx-22-relay-cabinet-stories.docx'];

function imposition(){
  return [...document.querySelectorAll('.word-print-sheets .word-print-sheet > .word-print-paper')].map(p=>({
    face:p.dataset.wordPrintFace||'',
    pages:p.dataset.wordPrintOutputSide?[...p.querySelectorAll(':scope > [data-word-print-source]')].map(j=>Number(j.dataset.wordPrintSource)||null):[Number(p.dataset.wordPrintPage)],
    label:p.dataset.wordPrintLabel,
    dimensions:[p.style.inlineSize,p.style.blockSize].map(v=>Math.round(parseFloat(v)*.75))
  }));
}

export async function checkBookTargets(context){
  const {openOffice,evaluate,until,click,hit,valueOf,toggleMax,resize,shot}=context;
  const {word,status}=localDocxDriver(context);
  const setting=key=>'.word-print-preview[open] [data-word-print-'+key+']';
  const plan=()=>evaluate('('+imposition.toString()+')()');
  const surface='.document-body .office-page';
  for(const [i,name] of bookFiles.entries()){
    if(i)await toggleMax(false);
    const t=probe(context,name);
    t.prepare(xml=>{
      const title=i?'PANEL POPLAR':'Intake Actuator Release Packet';
      assert.ok(xml.includes('<w:t>'+title+'</w:t>'));
      const start=xml.lastIndexOf('<w:r>',xml.indexOf('<w:t>'+title+'</w:t>'));
      const end=xml.indexOf('</w:r>',xml.indexOf('<w:t>'+title+'</w:t>'))+6;
      assert.ok(start>0&&end>start);
      return xml.slice(0,start)+'<w:bookmarkStart w:id="341" w:name="OutputAnchor"/>'+xml.slice(start,end)+'<w:bookmarkEnd w:id="341"/>'+xml.slice(end);
    });
    await resize(1536,960);
    await openOffice(name,surface+'[data-document-page="3"]');
    const bookmark=async()=>{
      const mark=(await word()).bookmarks.find(m=>m.name==='OutputAnchor');
      assert.ok(mark?.startParagraphId);
      const pos=await evaluate('[...document.querySelectorAll(".document-body .office-page")].filter(p=>[...p.querySelectorAll("p[data-paragraph]")].some(n=>n.dataset.paragraph==='+JSON.stringify(mark.startParagraphId)+')).map(p=>[Number(p.dataset.documentPage),p.dataset.pageLabel])');
      return {mark,pos,revision:(await status()).revision};
    };
    const before=await bookmark();
    assert.equal(before.pos.length,1);
    assert.equal(before.pos[0][0],i?3:1);
    await hit('print layout of the bookmarked document','.document-reading-controls [aria-label="打印预览"]');
    const ready=condition=>until(async()=>{
      const p=await plan();
      return p.length&&await evaluate('document.querySelector(".word-print-preview[open] [data-word-print-export-pdf]")?.disabled===false')&&condition(p)&&p;
    },'physical sheets');
    const raw=await ready(p=>p.length>=3&&p.every(s=>s.pages.length===1));
    const sides={raw};
    if(i===0){
      await valueOf(setting('duplex'),'longEdge');
      await click(setting('option="reverse"'));
      sides.reverse=await ready(p=>p[0].pages[0]===raw.length);
      assert.deepEqual(sides.reverse,raw.toReversed());
    }else{
      await valueOf(setting('scope'),'range');
      await evaluate('(()=>{const n=document.querySelector("[data-word-print-range]");n.value="1-5";n.dispatchEvent(new Event("input"))})()');
      await valueOf(setting('layout'),'booklet');
      const expected=[[null,1],[2,null],[null,3],[4,5]];
      const verify=async list=>{
        const data=await ready(p=>JSON.stringify(p.map(s=>s.pages))===JSON.stringify(list));
        assert.deepEqual(data.map(s=>s.face),['front','back','front','back']);
        assert.ok(data.every(s=>s.dimensions[0]===792&&s.dimensions[1]===612));
        assert.equal(await evaluate('document.querySelector("[data-word-print-duplex]").value'),'shortEdge');
        assert.deepEqual(await bookmark(),before);
        return data;
      };
      sides.left=await verify(expected);
      await valueOf(setting('binding'),'right');
      sides.right=await verify(expected.map(side=>side.toReversed()));
      await click(setting('option="reverse"'));
      sides.reverse=await verify([[3,null],[5,4],[1,null],[null,2]]);
    }
    assert.deepEqual(await bookmark(),before);
    await shot('docx-k141-'+i);
    await click('.word-print-preview[open] [aria-label="关闭"]');
    assert.deepEqual(await bookmark(),before);
    t.report('k141-'+name.slice(5,7),{before,sides,after:await bookmark()});
  }
  context.passed('DOCX-K-141');
}

export async function checkReturnToBody(context){
  const {mouseClick,shot,until,evaluate}=context;
  const {clickGlyph,cursor,observe,typing,expect,status}=localDocxDriver(context);
  const test=probe(context,storyFiles[0]);
  const p=(n,content,page='')=>'<w:p w14:paraId="1980000'+n+'"><w:pPr>'+page+'</w:pPr><w:r><w:t>'+content+'</w:t></w:r></w:p>';
  const page='<w:pageBreakBefore/>';
  const text='第三页当前位置';
  test.prepare(xml=>xml.replace('<w:body>','$&'+p(1,'第一段')+p(2,'第二段')+p(3,'第二页',page)+p(4,text,page)));
  await test.open();
  const id='word:para:19800004';
  const part='.document-body .office-page';
  const target=part+' p[data-paragraph="'+id+'"]';
  const header=part+'[data-document-page="3"] header.word-page-story p';
  const physical=()=>evaluate('Number(document.querySelector('+JSON.stringify(target)+')?.closest(".office-page")?.dataset.documentPage)');
  await observe(header);
  assert.equal(await physical(),3);
  await clickGlyph(target,3);
  const before=await cursor(),history=(await status()).cursor;
  assert.equal(before.id,id);
  assert.equal(before.offset,3);
  await clickGlyph(header,2,[1,2]);
  await observe('header[data-word-story-active]');
  await test.edit({kind:'word.setParagraphFormat',paragraphId:'word:para:19800002',paragraphFormat:{pageBreakBefore:true}});
  await until(async()=>await physical()===4,'shift target to fourth page');
  await shot('docx-k198-header');
  const close='header[data-word-story-active] button[aria-label="关闭页眉页脚编辑"]';
  if(await evaluate('Boolean(document.querySelector('+JSON.stringify(close)+'))'))await mouseClick(close);
  const restored=await until(async()=>{const c=await cursor();return c?.visible&&c},'body caret visible after closing header');
  test.report('k198-return',{before,restored,physical:await physical()});
  assert.deepEqual(restored,{...before,page:4});
  await typing('甲');
  const edited=text.slice(0,3)+'甲'+text.slice(3);
  await expect(target,edited);
  assert.equal((await status()).cursor,history+2);
  await test.history('撤销');
  await expect(target,text);
  assert.equal(await physical(),4);
  await test.history('撤销');
  await until(async()=>await physical()===3,'original page');
  await test.history('重做');
  await until(async()=>await physical()===4,'redo page break');
  await test.history('重做');
  await expect(target,edited);
  await shot('docx-k198-return');
  await test.reopen();
  await expect(target,edited);
  assert.equal(await physical(),4);
  assert.equal((await test.read({scope:'paragraph',id})).text,edited);
  context.passed('DOCX-K-198');
}
