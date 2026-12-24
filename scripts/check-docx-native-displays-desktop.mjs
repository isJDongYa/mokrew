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
import {execFileSync} from 'node:child_process';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {fileURLToPath} from 'node:url';
import {startDisplay} from './check-pptx-native-displays-desktop.mjs';
import {useMacInput} from './check-pdf-ime-desktop.mjs';
import {where} from './check-docx-t412-desktop.mjs';
import {surface} from './check-docx-mini-ribbon-desktop.mjs';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';
import {probe} from './check-docx-page-geometry-desktop.mjs';
import {sha,q} from './check-docx-story-paper-desktop.mjs';
import {installMemoryClipboard} from './docx-memory-clipboard.mjs';

export const files=['docx-46-cedar-well-input-clipboard.docx'];
const [fixture]=files;
const check=(c,f,...args)=>c.evaluate('('+f+')(...'+q(args)+')');
const input=process.env.MOKREW_DOCX_MACOS_IME_HELPER;
const idle=c=>c.evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(()=>r(true))))');

async function prepare(c,key){
  assert.ok(process.platform==='darwin'&&input&&process.env.MOKREW_TEST_DESKTOP_VISIBLE==='1');
  const file=join(c.project,fixture);
  const original=readFileSync(file);
  assert.ok(sha(original).startsWith('fd5a3a1e6307'));
  const d=localDocxDriver(c),p=probe(c,fixture);
  await c.call('Emulation.clearDeviceMetricsOverride');
  await d.scenario(fixture);
  await c.call('Page.bringToFront');
  const before=await d.status(),initial=await d.word();
  const body=d.line('00004602'),line=initial.blocks[1].text,id=initial.blocks[1].id;
  assert.equal(line,'Alpha bravo charlie delta');
  const report={name:fixture,sha:sha(original),events:[]};
  const note=(stage,data)=>{report.events.push({stage,...data});d.record(key,null,report)};
  const cursor=()=>check(c,where);
  const target=async(from,to=from)=>{
    await d.clickGlyph(body,1);await d.select(body,body,from,to);
    await c.until(()=>c.evaluate('document.hasFocus()&&document.activeElement.matches(".document-body[data-word-paper-editor]")'),'focused real editor');
  };
  const witness=async(stage,text=line,changes=0,revision=before.revision)=>{
    const word=await p.read({scope:'paragraph',id}),state=await d.status(),position=await cursor();
    note(stage,{text:word.text,position,cursor:state.cursor,revision:state.revision,dirty:state.dirty});
    assert.deepEqual(readFileSync(file),original);
    assert.equal(word.text,text);assert.equal(state.cursor,before.cursor+changes);
    assert.equal(state.revision,revision);
    assert.equal(state.dirty,changes!==0);
  };
  const wait=expected=>d.expect(body,expected);
  const trace=async()=>check(c,()=>{
    window.nativeEvents=[];
    for(const type of ['compositionstart','compositionupdate','compositionend','beforeinput','input','focusout']){
      document.addEventListener(type,e=>window.nativeEvents.push({type,data:e.data,trusted:e.isTrusted,input:e.inputType}),true);
    }
    return true;
  });
  const events=()=>c.evaluate('window.nativeEvents');
  return {d,p,body,id,line,before,file,original,note,cursor,target,witness,wait,trace,events};
}

export async function displayIme(c){
  const tool=f=>fileURLToPath(new URL(f,import.meta.url));
  const display=join(c.project,'qa-display'),place=join(c.project,'qa-window');
  execFileSync('clang',['-fobjc-arc','-framework','AppKit','-framework','CoreGraphics','-framework','QuartzCore',
    tool('./check-pptx-native-display-macos.m'),'-o',display]);
  execFileSync('swiftc',[tool('./check-pptx-native-window-macos.swift'),'-o',place]);
  const screens=()=>JSON.parse(execFileSync(display,['state'],{encoding:'utf8'})).screens;
  const initial=screens();
  assert.equal(initial.length,1);
  const owner=initial[0];
  const {d,body,line,id,note,cursor,target,witness,wait,trace,events}=await prepare(c,'display-ime');
  const view=()=>c.evaluate('({x:screenX,y:screenY,w:outerWidth,h:outerHeight,dpr:devicePixelRatio,chrome:outerHeight-innerHeight})');
  const first=await view();
  const move=async(screen,x,y,w,h)=>{
    execFileSync(place,[c.desktopPid,x,y,w,h].map(String));
    const pose=await c.until(async()=>{
      const s=await view();
      return Math.abs(s.x-x)<=3&&s.dpr===screen.scale&&Math.abs(s.w-w)<=3&&s;
    },'actual workbench on '+screen.name);
    note('move',{pose,screen});await idle(c);
  };
  const clip=await installMemoryClipboard(c);
  let virtual;
  try{
    virtual=await startDisplay(display);
    const second=virtual.state.screens.find(s=>s.id===virtual.state.display);
    assert.ok(second?.name==='Mokrew QA display'&&second.scale!==owner.scale);
    await c.until(()=>check(c,async id=>(await window.mokrew.presentationDisplays()).some(s=>s.id===id),second.id),'temporary screen added');
    await trace();
    await useMacInput(input,c.desktopPid,async(send,previous)=>{
      note('system',{previous,second,owner,first});
      for(const [i,screen] of [owner,second].entries()){
        const tag='screen-'+i;
        await move(screen,screen.x+70,screen.y+65,1390,860);
        await target(line.length);
        const at=await cursor();
        assert.ok(at?.visible&&at.id===id&&at.offset===line.length);
        await send('compose');
        const pending=await c.until(async()=>{
          const p=await cursor();
          return p?.text.startsWith(line)&&/zhong ?wen/iu.test(p.text)&&p;
        },'Pinyin at line end');
        await witness(tag+'-preview');
        const windows=JSON.parse(await send('geometry'));
        const main=windows.filter(w=>w.target).sort((a,b)=>b.bounds.Width*b.bounds.Height-a.bounds.Width*a.bounds.Height)[0].bounds;
        const pose=await view(),x=main.X+at.x,y=main.Y+pose.chrome+at.y;
        const candidate=windows.find(w=>w.bounds!==main&&w.bounds.Width>100&&w.bounds.Height>10&&w.bounds.Height<200&&
          w.bounds.X<=x+pending.x-at.x+32&&w.bounds.X+w.bounds.Width>=x-32&&
          Math.min(Math.abs(w.bounds.Y-y-at.height),Math.abs(w.bounds.Y+w.bounds.Height-y))<=48);
        note(tag+'-candidate',{at,pending,windows,pose,candidate,x,y});
        await c.shot(tag+'-composition');
        await send('cancel');await wait(line);await idle(c);
        await witness(tag+'-cancelled');
        assert.ok(candidate);
        assert.ok(candidate.bounds.X>=screen.x&&candidate.bounds.X+candidate.bounds.Width<=screen.x+screen.width);
        assert.equal((await cursor()).offset,line.length);
        assert.ok(!await c.evaluate('CSS.highlights.has("word-ime-marked")'));
        const glyphs=await check(c,surface,body);
        const end=glyphs.at(-1),start=glyphs[line.indexOf('delta')];
        const drag=async(type,x,y)=>c.call('Input.dispatchMouseEvent',{type,x,y,button:'left',buttons:type==='mouseReleased'?0:1,clickCount:1});
        await drag('mousePressed',start.x+1,start.y+start.h/2);
        const right=end.x+end.w-1;
        for(let j=1;j<=5;j++)await drag('mouseMoved',start.x+(right-start.x)*j/5,end.y+end.h/2);
        await drag('mouseReleased',right,end.y+end.h/2);
        await d.observe('.word-selection-toolbar');
        assert.equal(await c.evaluate('getSelection().toString()'),'delta');
        const font='.word-selection-toolbar input[aria-label="字体"]';
        await idle(c);
        const positions=()=>check(c,s=>{
          const rect=n=>{
            if(!n)return null;
            const r=n.getBoundingClientRect();
            return {x:screenX+r.x,y:screenY+outerHeight-innerHeight+r.y,w:r.width,h:r.height};
          };
          const menu=document.querySelector('.word-font-combo-menu');
          return {selection:getSelection().rangeCount?rect(getSelection().getRangeAt(0)):null,toolbar:rect(document.querySelector('.word-selection-toolbar')),
            font:rect(document.querySelector(s)),menu:menu&&rect(menu)};
        },font);
        const before=await positions();await c.shot(tag+'-selection');
        await c.mouseClick(font);await d.observe('.word-font-combo-menu');await idle(c);
        const after=await positions();note(tag+'-popups',{before,after});await c.shot(tag+'-font');
        for(const box of [before.selection,before.toolbar,before.font,after.menu]){
          assert.ok(box.w>0&&box.h>0&&box.x>=screen.x&&box.y>=screen.y&&
            box.x+box.w<=screen.x+screen.width+1&&box.y+box.h<=screen.y+screen.height+1,q(box));
        }
        assert.ok(Math.abs(before.toolbar.y-before.selection.y)<125);
        assert.ok(after.menu.x<=before.font.x+before.font.w+16&&after.menu.x+after.menu.w>=before.font.x-16);
        await d.press('Escape','Escape',27);await idle(c);
        assert.equal(await c.evaluate('getSelection().toString()'),'delta');
        await witness(tag+'-closed');
      }
    });
    const data=await events();note('events',{data});
    assert.equal(data.filter(e=>e.type==='compositionstart'&&e.trusted).length,2);
    assert.deepEqual(data.filter(e=>e.type==='compositionend').map(e=>e.data),['','']);
  }finally{
    try{
      if(virtual)await move(owner,first.x,first.y,first.w,first.h);
    }finally{
      await virtual?.close();await clip.dispose();
    }
  }
  await c.until(()=>screens().length===initial.length,'release temporary screen');
  note('released',{screens:screens()});
  c.passed('UI-G028');
}

export async function nativeReconversion(c){
  const {d,p,id,line,note,target,witness,wait,trace,events,before,body,file}=await prepare(c,'native-reconversion');
  const at=6,canvas=text=>line.slice(0,at)+text+line.slice(at);
  const clip=await installMemoryClipboard(c);
  let final;
  try{
    await trace();
    await useMacInput(input,c.desktopPid,async(send,previous)=>{
      note('system-source',{previous});
      await target(at);
      const compose=async(label,value,cursor,revision)=>{
        await send('compose');
        await c.until(()=>check(c,s=>/zhong ?wen/iu.test(document.querySelector(s).textContent),body),'live native spelling '+label);
        await witness(label,value,cursor,revision);
        const windows=JSON.parse(await send('geometry'));
        note(label+' windows',{windows});await c.shot('system-'+label);
        assert.ok(windows.some(w=>w.bounds.Width>100&&w.bounds.Height>10&&w.bounds.Height<200));
      };
      await compose('handoff',line,0,before.revision);
      await c.mouseClick('.document-ribbon input[aria-label="字号"]');
      await c.until(()=>c.evaluate('document.activeElement.ariaLabel==="输入字号"'),'handoff to font size');
      await wait(line);
      await witness('changed focus');
      await c.shot('system-size-input');
      await d.press('Escape','Escape',27);
      await target(at);await compose('initial',line,0,before.revision);
      await send('candidateDown');await send('candidateUp');
      await witness('candidates');
      await send('confirmFirst');
      const first=canvas('中文');
      await wait(first);await witness('confirmed',first,1,before.revision+1);
      await target(at,at+2);
      assert.equal(await c.evaluate('getSelection().toString()'),'中文');
      await compose('selected-cancel',first,1,before.revision+1);
      await send('cancel');await wait(first);
      await c.until(()=>c.evaluate('getSelection().toString()==="中文"'),'restore selected Chinese after cancellation');
      await witness('retained',first,1,before.revision+1);
      await compose('selected-again',first,1,before.revision+1);
      await send('candidateSecond');
      const replacement=await c.until(async()=>{
        const value=(await p.read({scope:'paragraph',id})).text;
        return value!==first&&value;
      },'a different conversion of the selected phrase');
      const converted=replacement.slice(at,replacement.length-(line.length-at));
      assert.match(converted,/^\p{Script=Han}+$/u);
      assert.equal(replacement,canvas(converted));
      await wait(replacement);await witness('reconverted',replacement,2,before.revision+2);
      await target(at);
      await compose('agent-during-preedit',replacement,2,before.revision+2);
      await p.edit({kind:'word.editTextSelection',paragraphId:id,startOffset:0,endOffset:0,text:'先'});
      const external='先'+replacement;
      await witness('agent-revision',external,3,before.revision+3);
      await send('confirmFirst');
      final='先'+canvas('中文'+converted);
      await wait(final);await witness('one commit',final,4,before.revision+4);
      await d.history('撤销');await wait(external);
      await witness('undo',external,3,before.revision+5);
      await d.history('重做');await wait(final);
      await witness('redo',final,4,before.revision+6);
      assert.ok(!await c.evaluate('CSS.highlights.has("word-ime-marked")'));
    });
    const data=await events();
    note('trusted events',{data});
    assert.equal(data.filter(e=>e.type==='compositionstart'&&e.trusted).length,5);
    assert.equal(data.filter(e=>e.type==='compositionend').length,5);
    await p.reopen();await wait(final);
    const cold=await p.read({scope:'paragraph',id});
    assert.equal(cold.text,final);
    assert.notEqual((await d.status()).id,before.id);
    note('cold',{text:final,sha:sha(readFileSync(file))});
    await c.shot('system-reconversion-cold');
  }finally{
    note('events',{events:await events()});await clip.dispose();
  }
  c.passed('ED-08');
}
