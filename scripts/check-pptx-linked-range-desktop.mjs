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
import {chooseTextTool} from './pptx-selected-text-controls.mjs';
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {strFromU8,unzipSync} from 'fflate';
import {checkSessionDesktop} from './check-document-session-desktop.mjs';

const name='pptx-13-native-text-replacement.pptx';
export const linkedRangeFixtures=[name];
export async function checkLinkedRange(ctx) {
  const {call,ui,evaluate,until,hit,shot,waitForForm,savedChecklistSamples}=ctx;
  const surface='.document-body .slide-surface[data-document-page="1"]:not([hidden])';
  const owner=surface+' [data-slide-shape="3"]';
  const editor=ui(owner+' [data-slide-inline-editor]');
  const initial='Before Calibration / Calibration after';
  const changed='Before Survey Calibration after';
  const address={slideId:'256',shapeId:'3'};
  await checkSessionDesktop(ctx,{
    name,surface,initial,changed,
    show:value=>until(()=>evaluate('('+ui(surface+' [data-slide-text-object="slide:3"]')+'?.textContent??"").includes('+JSON.stringify(value)+')'),'mixed text painted '+value),
    async query(read){
      const reply=await read({pptx:{scope:'text',...address,detail:true,limit:4}});
      const [p]=reply.content.pptx.paragraphs.items;
      const parts=p.runs.items;
      const value=p.text.split('\n')[0];
      const linked=parts.find(run=>run.hyperlink);
      if(value===initial)assert.equal(linked.hyperlink.target,'https://reports.example.invalid/citations');
      else {
        assert.equal(value,changed);
        assert.equal(linked,undefined);
        assert.ok(parts.find(run=>run.text==='Survey ')?.bold);
      }
      assert.ok(parts.some(run=>run.text==='Calibration cached field' && run.fieldType));
      return {value,reply,parts,level:p.level};
    },
    async manual(){
      await until(()=>evaluate('Boolean('+ui(owner)+'?.offsetWidth)'),'mounted editable owner');
      await evaluate(ui(owner)+'.focus({preventScroll:true})');
      for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'F2',code:'F2',windowsVirtualKeyCode:113});
      await until(()=>evaluate('document.activeElement==='+editor),'native inline editor');
      // Select the entire link from the editable runs on either side.
      // Chromium disallows a caret inside a non-editable anchor.
      const selected=await evaluate(`(()=>{
        const root=${editor};
        const before=root.querySelector('[data-slide-text-offset="7"]');
        const after=root.querySelector('[data-slide-text-offset="21"]');
        const selection=root.ownerDocument.getSelection();
        selection.setBaseAndExtent(before.firstChild,0,after.firstChild,0);
        return {value:selection.getRangeAt(0).toString(),display:selection.toString()};
      })()`);
      console.log('decorated selection',JSON.stringify(selected));
      assert.equal(selected.value,'Calibration / ');
      await evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
      await hit('open insert tab','.document-ribbon [role=tab][aria-label="插入"]');
      await chooseTextTool(ctx,'替换所选文字');
      const field=ui('.form-popover input[aria-label="替换为（留空删除）"]');
      await until(()=>evaluate(field+'?.value==="Calibration / "'),'original selection in replacement form');
      await shot('selected-linked-range');
      await evaluate('(()=>{const field='+field+';field.value="Survey ";field.form.requestSubmit()})()');
      await waitForForm();
    },
    agent:()=>({kind:'presentation.replaceTextRange',...address,range:{start:7,end:21},
      expected:'Calibration / ',expectedLinks:[null,'rId2'],text:'Survey '}),
    compare:(a,b)=>assert.deepEqual(a.parts,b.parts),
  });
  const archive=unzipSync(readFileSync(join(savedChecklistSamples,name)));
  assert.doesNotMatch(strFromU8(archive['ppt/slides/_rels/slide1.xml.rels']),/citations/);
  assert.match(strFromU8(archive['ppt/slides/slide1.xml']),/Calibration cached field/u);
}
