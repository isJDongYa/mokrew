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
import {readFileSync} from 'node:fs';
import {open,book,mixed,action,ribbon,q,sha} from './check-docx-story-paper-desktop.mjs';
import {accessible} from './check-docx-gallery-states-desktop.mjs';
import {installMemoryClipboard} from './docx-memory-clipboard.mjs';

export const files=[...book,...mixed];
const examine=(c,fn,...args)=>c.evaluate('('+fn+')(...'+q(args)+')');

async function controls(c,t){
  const buttons=await examine(c,s=>[...document.querySelectorAll(s+' button')].flatMap((n,index)=>{
    const r=n.getBoundingClientRect();
    if(n.innerText.trim()||!r.height||!r.width||r.bottom<=0||r.right<=0||r.top>=innerHeight||r.left>=innerWidth||
        !n.checkVisibility({visibilityProperty:true,opacityProperty:true}))return [];
    const label=n.ariaLabel;
    return [{index,label,popup:n.ariaHasPopup,pressed:n.ariaPressed,expanded:n.ariaExpanded,keys:n.ariaKeyShortcuts,
      value:n.ariaValueText,selected:n.ariaSelected,disabled:n.disabled}];
  }),ribbon);
  t.log('visible-buttons',{buttons});
  const inspected=[];
  for(const b of buttons){
    assert.ok(b.label?.trim(),q(b));
    const expression='document.querySelectorAll('+q(ribbon+' button')+')['+b.index+']';
    const {result}=await c.call('Runtime.evaluate',{expression});
    const {nodes}=await c.call('Accessibility.getPartialAXTree',{objectId:result.objectId,fetchRelatives:false});
    await c.call('Runtime.releaseObject',{objectId:result.objectId});
    const node=nodes[0],props=Object.fromEntries((node.properties??[]).map(p=>[p.name,p.value.value]));
    inspected.push({name:node.name?.value,role:node.role?.value,props});
    assert.ok(!node.ignored,q(b));
    assert.equal(node.name?.value,b.label);
    assert.equal(!!props.disabled,b.disabled,b.label);
    if(b.popup)assert.ok(b.expanded==='false'||b.expanded==='true',q(b));
    for(const [key,expected] of Object.entries({pressed:b.pressed,selected:b.selected,expanded:b.expanded,keyshortcuts:b.keys,valuetext:b.value})){
      if(expected!==null)assert.equal(String(props[key]),expected,b.label+' '+key);
    }
  }
  t.log('accessible-tree',{inspected});
  for(const [name,key] of Object.entries({'保存':'S','导出 PDF':'','打印':'P','打印预览':'Alt+P','撤销':'Z','重做':'Shift+Z',
        '自定义快捷工具栏':'','加粗':'B','复制':'C','剪切':'X'})){
    const found=inspected.find(n=>n.name===name);
    assert.ok(found,name);
    assert.equal(found.props.keyshortcuts,key?'Meta+'+key:undefined);
  }
  const home=await accessible(c,t,ribbon+' [data-office-tab=home]','开始');
  assert.ok(home.properties.selected);
  const trigger=action('自定义快捷工具栏');
  await examine(c,s=>{document.querySelector(s).focus({preventScroll:true});return true},trigger);
  await t.idle();
  await t.click(trigger);
  t.log('opened',{focus:await c.evaluate('document.activeElement.ariaLabel'),state:await examine(c,s=>document.querySelector(s).ariaExpanded,trigger)});
  await t.d.observe('.overlay-layer [role=menu] button[aria-label="自定义命令"]');
  const show=await accessible(c,t,trigger,'自定义快捷工具栏');
  assert.equal(show.properties.expanded,true);
  await c.shot('speech-toolbar');
  await t.d.press('Escape','Escape',27);await t.idle();
  const closed=await accessible(c,t,trigger,'自定义快捷工具栏');
  assert.equal(closed.properties.expanded,false);
  assert.equal(closed.properties.focused,true);
  await c.shot('speech-toolbar-dismissed');
}

// Slow down this short phrase and mute only its utterance. Selection, voice
// discovery, synthesis and transport controls remain those of this window.
async function observeSound(c){
  return examine(c,()=>{
    const synth=window.speechSynthesis,run=synth.speak.bind(synth),sessions=window.observedSpeech=[];
    const cancel=synth.cancel.bind(synth);
    synth.cancel=()=>{
      const last=sessions.at(-1);
      if(last)last.cancel={at:performance.now(),speaking:synth.speaking};
      cancel();
    };
    synth.speak=utterance=>{
      const voice=utterance.voice;
      if(!voice?.localService||utterance.text!=='观测站')throw new Error('Unexpected speech request');
      utterance.rate=.1;utterance.volume=0;
      const row={voice:voice.name,local:voice.localService,lang:voice.lang,id:voice.voiceURI,
        text:utterance.text,rate:utterance.rate,volume:utterance.volume,events:[]};
      for(const event of ['start','boundary','pause','resume','end','error'])utterance.addEventListener(event,e=>{
        row.events.push({type:e.type,at:performance.now(),position:e.charIndex,elapsed:e.elapsedTime,error:e.error});
      });
      sessions.push(row);return run(utterance);
    };
    return Object.hasOwn(synth,'speak');
  });
}
export async function speechAccess(c){
  const clip=await installMemoryClipboard(c);
  try{
    await clip.clear();
    const t=await open(c,book[0],'speech-access'),{d}=t;
    const original=await d.status(),title=d.line(t.word.blocks[0].id.split(':').at(-1));
    const select=async()=>{
      await d.clickGlyph(title,2);
      assert.equal(await d.select(title,title,2,5),'观测站');
      await t.idle();
    };
    await select();await controls(c,t);await select();
    assert.equal(await observeSound(c),true);
    const untouched=async stage=>{
      const state=await d.status(),selection=await c.evaluate('getSelection().toString()');
      t.log(stage,{selection,id:state.id,dirty:state.dirty,revision:state.revision,cursor:state.cursor});
      for(const k of ['id','revision','cursor','dirty'])assert.equal(state[k],original[k],k);
      assert.equal(selection,'观测站');
      assert.deepEqual((await d.word()).blocks,t.word.blocks);
    };
    const sound=async(n,state)=>{
      const current=()=>examine(c,index=>{
        const row=window.observedSpeech[index],synth=speechSynthesis;
        return row&&{...row,paused:synth.paused,pending:synth.pending,speaking:synth.speaking};
      },n);
      const value=await c.until(async()=>{
        const row=await current();
        return row?.events.some(e=>e.type==='start') && (state==='closed'?!row.speaking&&!row.pending:
          row.speaking&&row.paused===(state==='suspended'))&&row;
      },'local speech '+n+' '+state).catch(async error=>{
        t.log('missing-state',{report:await current()});
        throw error;
      });
      t.log('audio-'+n+'-'+state,value);
      assert.ok(value.local);assert.match(value.lang,/^zh[-_]CN$/iu);assert.equal(value.volume,0);
      return value;
    };
    const menu=async(label,stage)=>{
      const p=await examine(c,s=>{
        const r=getSelection().getRangeAt(0).getBoundingClientRect(),x=r.x+r.width/2,y=r.y+r.height/2;
        return {x,y,hit:!!document.elementFromPoint(x,y)?.closest(s)};
      },title);
      assert.ok(p.hit,q(p));
      for(const type of ['mousePressed','mouseReleased'])await c.call('Input.dispatchMouseEvent',{
        type,x:p.x,y:p.y,button:'right',buttons:type==='mousePressed'?2:0,clickCount:1});
      const target='.menu[data-word-menu] [role=menuitem][aria-label='+q(label)+']';
      await d.observe(target);await t.idle();
      await c.shot('speech-'+stage);
      await c.mouseClick(target);
      await untouched(stage);
    };
    await menu('朗读所选文字','start');
    await sound(0,'running');
    await menu('暂停朗读','pause');
    const stopped=await sound(0,'suspended');await t.idle();
    assert.equal((await sound(0,'suspended')).events.filter(e=>e.type==='boundary').length,stopped.events.filter(e=>e.type==='boundary').length);
    await menu('继续朗读','resume');
    await sound(0,'running');
    await c.until(()=>c.evaluate('observedSpeech[0].events.some(e=>e.type==="resume")'),'native speech resumed');
    assert.ok((await sound(0,'closed')).events.some(e=>e.type==='end'));
    await menu('朗读所选文字','repeat');
    await sound(1,'running');
    await menu('停止朗读','stop');
    assert.ok((await sound(1,'closed')).cancel?.speaking);
    await c.toggleMax(false);
    await menu('朗读所选文字','restart');
    await sound(2,'running');
    await d.scenario(mixed[0]);
    assert.ok((await sound(2,'closed')).cancel?.speaking);
    assert.notEqual((await d.status()).id,original.id);
    await c.shot('speech-document-switch');
    assert.equal(sha(readFileSync(join(c.project,book[0]))),t.report.source);
    assert.deepEqual(await clip.read(),{});
  }finally{await clip.dispose()}
  c.passed('UI-G016');
}
