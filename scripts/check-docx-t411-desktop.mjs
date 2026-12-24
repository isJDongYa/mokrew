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
import { createHash } from 'node:crypto';
import { readFileSync, statSync } from 'node:fs';
import { join } from 'node:path';
import { localDocxDriver } from './check-docx-visual-desktop.mjs';
import { useMacInput } from './check-pdf-ime-desktop.mjs';

export const t411Fixtures=['docx-01-operations-handbook.docx','docx-71-spillway-textbox-dispatch.docx'];
export const toolHandoffFixtures=['docx-04-multilingual-formatting.docx'];
export const checkToolHandoff=context=>checkDocxT411(context,toolHandoffFixtures);
const ribbon='.document-ribbon:not([hidden])';
const size=ribbon+' input[aria-label="字号"]', sizeMenu='.word-font-combo-menu input[aria-label="输入字号"]';
const gallery=ribbon+' button[aria-label="样式图库"]', styles='.word-style-gallery[role=dialog]';
const compactStyles=ribbon+' [data-office-group=compact] .office-group-trigger[aria-label="快速样式"]';
const field='.office-properties:not([hidden]) input[aria-label="段前间距"]';
const digest=path=>createHash('sha256').update(readFileSync(path)).digest('hex');

// Require both explicit switches for native input. Headless runs always use CDP.
export async function checkDocxT411(context,fixtures=t411Fixtures) {
  const {resize,mouseClick,ui,call,evaluate,shot,passed,until,saveDocument,reopenSavedOffice,project,toggleMax,mediaFixture}=context;
  const helper=process.env.MOKREW_TEST_DESKTOP_VISIBLE==='1' && process.env.MOKREW_DOCX_MACOS_IME_HELPER;
  if(helper)assert.ok(process.platform==='darwin' && context.desktopPid,'native Pinyin requires the isolated macOS desktop');
  const {scenario,line,word,record,roundtrip,observe,status,press,clickGlyph,typing}=localDocxDriver(context);
  const pause=()=>evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
  const click=async sel=>{await observe(sel);await mouseClick(sel);await pause()};
  if (helper) await call('Emulation.clearDeviceMetricsOverride');
  else await resize(1760,980);
  for (const [index,name] of fixtures.entries()){
    if(index)await toggleMax(false);
    const src=join(mediaFixture,'__echoink_document_fixtures__','docx',name), copy=join(project,name), hash=digest(src);
    assert.notEqual(statSync(src).ino,statSync(copy).ino);
    assert.equal(hash,digest(copy));
    await scenario(name);
    const local=fixtures===toolHandoffFixtures;
    const key=local?'E0000003':index?'E0000001':'E0000004', p=line(key), code=local?'04':index?'71':'01';
    const block=w=>w.blocks.find(b=>b.id.endsWith(key));
    const rest=w=>w.blocks.filter(b=>b.id!==block(w).id).map(b=>[b.text,b.styleId]);
    const original=await word(), states=[], base=await status();
    let expected=block(original).text,commits=0;
    await clickGlyph(p,2);
    await click(ribbon+' [data-office-tab=home]');
    for(const [action,control] of [['size',size],['style',gallery],['inspector',field]]){
      if(action==='inspector'){
        await click(ribbon+' [data-office-tab=view]');
        await click(ribbon+' button[aria-label="属性窗格"]');
        await click(ribbon+' [data-office-tab=home]');
        await observe(field);
      }
      for (const confirmed of [false,true]){
        const phase=code+'-'+action+'-'+(confirmed?'confirmed':'pending');
        await clickGlyph(p,2);
        const compact=action==='style' && await evaluate('!!'+ui(compactStyles)+'?.offsetWidth');
        const selector=compact?compactStyles:control;
        const panel=compact?'.office-group-popup button[aria-label="样式图库"]':styles;
        await observe(selector+':enabled');
        const initial=await status(), before=expected;
        const trace=()=>evaluate('window.t411Events');
        await evaluate(`(()=>{
          window.t411Events=[];
          window.t411Observer?.abort();
          const listener=window.t411Observer=new AbortController();
          for(const event of ['compositionstart','compositionupdate','compositionend','input','focusout'])
            document.querySelector('.document-body').addEventListener(event,e=>t411Events.push([event,e.isTrusted,e.data]),{capture:true,signal:listener.signal});
        })()`);
        const committed=before.slice(0,2)+'中文'+before.slice(2);
        const marked=([type,trusted,data])=>type==='compositionupdate' && trusted &&
          (helper ? /zhong\s*wen/iu.test(data??'') : data==='zhongwen');
        const geometry={};
        const exercise=async send=>{
          if(send){
            geometry.focus=await evaluate('({active:document.activeElement.outerHTML.slice(0,320),paper:document.activeElement.matches(".document-body[data-word-paper-editor]"),focused:document.hasFocus(),selection:getSelection().focusNode?.parentElement.outerHTML.slice(0,200),offset:getSelection().focusOffset})');
            await until(()=>evaluate('document.hasFocus() && document.activeElement.matches(".document-body[data-word-paper-editor]") && '+ui(p)+'.contains(getSelection().focusNode)'),'native Pinyin paper focus');
            await send('compose');
            await until(async()=>(await trace()).some(marked),'native marked Pinyin');
            geometry.marked=JSON.parse(await send('geometry'));
          } else await call('Input.imeSetComposition',{text:'zhongwen',selectionStart:8,selectionEnd:8});
          assert.equal((await status()).cursor,initial.cursor);
          assert.equal(block(await word()).text,before);
          await shot('t411-'+phase+'-marked');
          if(confirmed){
            if(send)await send('confirmFirst');
            else await typing('中文');
            expected=committed;
            await until(async()=>block(await word()).text===expected,'commit candidate once');
          }
          if(send){
            const ended=(await trace()).filter(([type])=>type==='compositionend');
            assert.equal(ended.length,Number(confirmed),'composition phase immediately before the tool click');
            await evaluate('window.t411Events.push(["tool-click",false,'+JSON.stringify(action)+'])');
          }
          if (!send && action==='style' && confirmed) {
            // The last selection paint after committing the IME can land between press and release.
            await evaluate(`(() => {
              const trigger=${ui(selector)};
              for (const type of ['pointerdown','pointerup','click']) trigger.addEventListener(type,
                event=>window.t411Events.push([type,event.isTrusted,'gallery']),{signal:window.t411Observer.signal});
            })()`);
            const at=await context.mousePoint(selector);
            await call('Input.dispatchMouseEvent',{type:'mousePressed',...at,button:'left',buttons:1,clickCount:1});
            await pause();
            await call('Input.dispatchMouseEvent',{type:'mouseReleased',...at,button:'left',clickCount:1});
            await pause();
            assert.deepEqual((await trace()).filter(e=>e[2]==='gallery').map(e=>e.slice(0,2)),
              [['pointerdown',true],['pointerup',true],['click',true]],phase+' keeps the same button until click');
          } else if (send && process.env.MOKREW_DOCX_NATIVE_POINTER==='1') {
            const at=await context.mousePoint(selector);
            const frame=geometry.marked.filter(w=>w.target).sort((a,b)=>b.bounds.Height-a.bounds.Height)[0].bounds;
            const top=await evaluate('outerHeight-innerHeight');
            geometry.press=[Math.round(frame.X+at.x),Math.round(frame.Y+top+at.y)];
            await send('click:'+geometry.press.join(':'));
            await pause();
          } else await click(selector);
          if(action==='size')await observe(sizeMenu);
          if(action==='style')await observe(panel);
          if(action==='inspector')await until(()=>evaluate('document.activeElement==='+ui(field)),'inspector focus');
          await until(async()=>(await trace()).some(e=>e[0]==='compositionend'),'composition ended');
          await pause();
          if(send){
            geometry.after=JSON.parse(await send('geometry'));
            const controls=await evaluate('[...document.querySelectorAll(".word-font-combo-menu input,.word-style-gallery input,.office-properties:not([hidden]) input")].map(el=>el.value)');
            assert.ok(!controls.some(value=>/zhong\s*wen|中文/iu.test(value)),'no candidate text transferred to a tool input');
          }
        };
        if(helper){
          await call('Page.bringToFront');
          try {
            geometry.restoredSource=await useMacInput(helper,context.desktopPid,exercise);
          } finally {
            record('t411-'+phase+'-native',null,{phase,geometry,events:await trace(),before,after:block(await word()).text});
          }
        } else await exercise();
        const after=await word(), end=await status(), events=await trace();
        console.log(phase,JSON.stringify({events,after:block(after).text.slice(0,20),changes:end.cursor-initial.cursor}));
        assert.equal(events.filter(e=>e[0]==='compositionend').length,1);
        assert.ok(events.some(marked));
        if(helper){
          // Chromium may deliver an untrusted compositionend after a trusted
          // native update. On blur the IME may either commit once or cancel.
          assert.equal(events.filter(([type])=>type==='compositionstart').length,1);
          if(!confirmed && block(after).text===committed)expected=committed;
          await until(()=>evaluate(ui(p)+'.textContent==='+JSON.stringify(expected)),'native paper matches the AST without leaked Pinyin');
        }
        assert.equal(block(after).text,expected);
        const changed=expected!==before;
        assert.equal(end.cursor-initial.cursor,Number(changed));
        assert.deepEqual(rest(after),rest(original));
        assert.equal(block(after).styleId,block(original).styleId);
        assert.equal(digest(copy),hash);
        await shot('t411-'+phase);
        if(action!=='inspector'){
          await press('Escape','Escape',27);
          await until(()=>evaluate('!'+ui(action==='size'?sizeMenu:panel)),'close transient control');
        }
        if(changed){
          commits++;
          await roundtrip(w=>block(w).text===before,w=>block(w).text===expected);
        }
        states.push({phase,before,expected,events,changes:end.cursor-initial.cursor,
          ...(helper?{geometry,outcome:changed?'committed':'cancelled'}:{})});
        record('t411-'+code,name,{hash,states});
      }
    }
    assert.equal((await status()).cursor,base.cursor+(helper?commits:3));
    await saveDocument();
    await reopenSavedOffice(name,p);
    const final=await word();
    assert.equal(block(final).text,expected);
    assert.deepEqual(rest(final),rest(original));
    assert.equal(hash,digest(src));
    assert.notEqual(digest(copy),hash);
    record('t411-'+code,name,{hash,states,savedHash:digest(copy),reopened:block(final).text});
    if(context.savedChecklistSamples)assert.equal(digest(join(context.savedChecklistSamples,name)),digest(copy));
    await shot('t411-'+code+'-reopened');
  }
  passed((fixtures===toolHandoffFixtures?'DOCX-E009':'DOCX-T-411')+' '+(helper?'macOS Pinyin':'CDP')+' marked and committed input at three controls');
}
