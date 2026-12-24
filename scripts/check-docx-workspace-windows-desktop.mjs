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
import { buildId } from './document-check.mjs';
// Exercise actual workbench windows. Only isolated project copies are edited.
import assert from 'node:assert/strict';
import {copyFileSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';
import {book,mixed,sha,q} from './check-docx-story-paper-desktop.mjs';
import {pair} from './check-docx-view-ribbon-desktop.mjs';
import {clickWordRibbon} from './docx-ribbon-controls.mjs';
import {runNativeMenu} from './check-docx-menu-pages-desktop.mjs';
import {connectChild} from './office-child-target.mjs';

export {book,pair};
export const transfer=[...book,...mixed];
const tab='.tab[data-document-id][data-active=true]';
const body='.office-center>.document-body';
const paper=body+' .office-page';
const zoom='.word-status-tools input[data-zoom]';
const menu='.menu[role=menu]';
const label=(q,s)=>q+' button[aria-label="'+s+'"]';
const route='在新文稿窗口中打开';
const closeDialog='dialog.editor-close-dialog[open][data-word-close]';
const paragraph=id=>paper+' p[data-paragraph="'+id+'"]';

async function windows(c,names,run,press){
  const scene=process.env.MOKREW_DOCX_SCENARIO;
  const {until,host,project,mediaFixture}=c;
  const events=[],connections=[],docs=[];
  const path=name=>join(project,name);
  const originals=names.map(name=>join(mediaFixture,'__echoink_document_fixtures__','docx',name==='巡检丙.docx'?book[0]:name));
  const source=originals.map(original=>sha(readFileSync(original)));
  const build=buildId();
  const report={scene,build,names,source,events};
  const d=localDocxDriver(c);
  const log=(step,data)=>{events.push({step,...data});d.record(scene,null,report);console.log(step,JSON.stringify(data).slice(0,290))};
  const links=()=>c.evaluate('window.mokrew.wordWorkspace("list")');
  const status=i=>host.runtime.dispatch('document.status',{id:docs[i].id});
  const ast=async i=>(await host.runtime.dispatch('document.preview',{id:docs[i].id})).content.word;
  function driver(handle,index){
    const {evaluate,call}=handle;
    const mouseClick=async(s,button='left')=>{
      const pt=await until(()=>evaluate('('+function(s){
        const b=document.querySelector(s);
        if(!b||!b.getClientRects().length||b.disabled||b.closest('[inert]'))return;
        b.scrollIntoView({block:'nearest',inline:'nearest',behavior:'instant'});
        const r=b.getBoundingClientRect(),x=r.x+r.width/2,y=r.y+r.height/2;
        return b.contains(document.elementFromPoint(x,y))&&{x,y};
      }+')('+q(s)+')'),'clickable '+s);
      for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',
        {type,...pt,button,buttons:type==='mousePressed'?(button==='left'?1:2):0,clickCount:1});
    };
    const activeDocument=()=>evaluate('document.querySelector('+q(tab)+')?.dataset.documentId');
    const ctx={...c,...handle,activeDocument,mouseClick};
    const drv=localDocxDriver(ctx);
    const idle=()=>evaluate('document.fonts.ready.then(()=>new Promise(resolve=>{setTimeout(resolve,230);requestAnimationFrame(()=>requestAnimationFrame(resolve))}))');
    const state=()=>evaluate('('+function(body,zoom){
      const view=document.querySelector(body);
      return {
        title:document.title,focus:document.hasFocus(),visibility:document.visibilityState,
        active:document.querySelector('.tab[data-document-id][data-active=true]')?.dataset.documentId,
        tabs:[...document.querySelectorAll('.tab[data-document-id]')].map(t=>({id:t.dataset.documentId,name:t.querySelector('.title').ariaLabel,dirty:!!t.querySelector('.tab-dirty:not([hidden])')})),
        viewport:[innerWidth,innerHeight],scroll:[view?.scrollLeft,view?.scrollTop],scale:document.querySelector(zoom)?.value,
        selection:getSelection().toString(),pages:view?.querySelectorAll('.office-page').length,
        toolbar:!!document.querySelector('.document-ribbon:not([hidden]) [role=tab]')?.getClientRects().length,
        collapsed:!!document.querySelector('.office-group-overflow')?.getClientRects().length,
        prompt:[...document.querySelectorAll('.editor-close-dialog[open] li')].map(i=>i.textContent),
        notice:document.querySelector('#notice')?.innerText};
    }+')('+q(body)+','+q(zoom)+')');
    const snap=async step=>{
      await idle();
      const data={...await state(),index,caret:await drv.cursor(),links:await links()};
      if(index===0&&data.visibility==='visible'&&step!=='move-2-source')await c.shot(scene+'-'+step);
      else{
        const bytes=Buffer.from((await call('Page.captureScreenshot',{format:'png'})).data,'base64');
        const file=scene+'-'+step+'.png';
        writeFileSync(join(c.savedChecklistSamples,file),bytes,{flag:'wx'});
        data.shot={file,sha256:sha(bytes)};
      }
      log(step,data);return data;
    };
    const view=async command=>{
      const s='.document-ribbon [data-office-tab=view]';
      if(!await evaluate('document.querySelector('+q(s)+')?.ariaSelected==="true"'))await mouseClick(s);
      await clickWordRibbon(ctx,'button[aria-label="'+command+'"]:enabled');
      await idle();
    };
    const setZoom=async n=>{
      await evaluate('('+function(s,v){const b=document.querySelector(s);b.value=v;b.dispatchEvent(new Event('change',{bubbles:true}))}+')('+q(zoom)+','+q(n+'%')+')');
      await until(async()=>(await state()).scale===n+'%','zoom '+n);await idle();
    };
    const select=async(i,a=3,b=a)=>{
      const s=paragraph(docs[i].p.id);
      await drv.observe(s);
      await drv.clickGlyph(s,a);await drv.select(s,s,a,b);
    };
    return {index,drv,call,evaluate,mouseClick,state,snap,activeDocument,idle,view,setZoom,select};
  }
  const first=driver(c,0);
  async function add(i){
    const name=names[i];assert.equal(sha(readFileSync(path(name))),source[i]);
    if(i>0)await c.toggleMax(false);
    await d.scenario(name);
    const id=await c.activeDocument(),word=await d.word(),p=word.blocks.find((b,j)=>j>0&&b.type==='paragraph'&&b.text?.length>8);
    assert.ok(p);
    docs.push({name,id,p,before:word.blocks.map(b=>[b.type,b.text]),cursor:(await d.status()).cursor});
    await until(async()=>(await links()).some(w=>w.current&&w.title===name),'registered '+name);
    log('file tree '+i,{name,id,paragraph:p.id,text:p.text,hash:source[i]});
  }
  async function stamp(win,i){
    const row=docs[i],p=row.p;
    const before=p.text,after=before.slice(0,3)+'【窗'+i+'】'+before.slice(3);
    await win.select(i);
    await win.drv.typing('【窗'+i+'】');
    await win.drv.expect(paragraph(p.id),after);
    await until(async()=>(await status(i)).cursor===row.cursor+1,'edit '+i);
    row.after=after;
    assert.equal((await ast(i)).blocks.find(b=>b.id===p.id).text,after);
    log('edit '+i,{id:row.id,window:win.index,text:after,after:await status(i)});
  }
  async function history(win,i){
    const row=docs[i],p=row.p;
    await win.drv.roundtrip(w=>w.blocks.find(b=>b.id===p.id).text===p.text,w=>w.blocks.find(b=>b.id===p.id).text===row.after);
    await win.drv.expect(paragraph(p.id),row.after);
    log('history '+i,{window:win.index,id:row.id,cursor:(await status(i)).cursor,others:await Promise.all(docs.map((_,j)=>status(j).then(s=>[s.id,s.cursor,s.dirty])))});
  }
  async function tabMenu(i,single=false){
    await first.mouseClick(tab+' button.title','right');
    const command=label(menu,route);await d.observe(command);
    assert.equal(await c.evaluate('document.querySelector('+q(command)+').disabled'),single);
    await first.snap('tab-menu-'+i);
    if(single)await d.press('Escape','Escape',27);
    else await first.mouseClick(command);
  }
  async function split(i){
    if(press)await press('窗口',route);
    else await tabMenu(i);
    const peer=await connectChild(c,connections.map(h=>h.id));connections.push(peer);
    const next=driver(peer,i);
    await until(async()=>await next.activeDocument()===docs[i].id,'moved to real editor '+i);
    await next.drv.observe(paper);
    await until(async()=>!(await first.state()).tabs.some(t=>t.id===docs[i].id),'released original tab '+i);
    await until(async()=>(await links()).length===i+1,'workbench count '+i);
    const windows=await Promise.all([first.snap('move-'+i+'-source'),next.snap('move-'+i+'-target')]);
    const target=windows[1];
    assert.deepEqual(windows[0].tabs.map(t=>t.id),[docs[0].id]);
    assert.deepEqual(target.tabs.map(t=>t.id),[docs[i].id]);
    assert.equal(target.tabs[0].dirty,!!docs[i].after);
    assert.equal(target.title,docs[i].name+' · mokrew');assert.ok(target.toolbar&&target.pages);
    if(process.env.MOKREW_TEST_DESKTOP_VISIBLE==='1')assert.ok(target.focus);
    return next;
  }
  async function close(win,i,cancel=true){
    const button=tab+' button.tab-close';
    if(cancel){
      await win.mouseClick(button);await win.drv.observe(closeDialog);
      const snap=await win.snap('close-cancel-'+i);assert.deepEqual(snap.prompt,[docs[i].name]);
      await win.mouseClick(label(closeDialog,'取消'));
      await until(async()=>!(await win.state()).prompt.length,'close cancelled');
      assert.equal(await win.activeDocument(),docs[i].id);assert.ok((await status(i)).dirty);
    }
    const count=(await links()).length;
    await win.mouseClick(button);
    if(docs[i].after)await win.mouseClick(label(closeDialog,'保存'));
    await until(async()=>(await links()).length===count-1,'child left '+i);
    await until(async()=>!(await fetch(c.debugHttp+'/json/list').then(r=>r.json())).some(t=>t.id===connections[i-1].id),'closed window '+i);
    assert.equal((await status(i)).dirty,false);
    log('saved child '+i,{name:docs[i].name,sha:sha(readFileSync(path(names[i]))),remaining:await links()});
  }
  async function cold(){
    for(const [i,row] of docs.entries()){
      if(i===0){
        if(row.after)await c.saveDocument();
        await c.reopenSavedOffice(row.name,'.office-page');
      }else{
        await c.host.runtime.dispatch('document.discard',{id:row.id});
        await c.toggleMax(false);await c.openOffice(row.name,'.office-page');
      }
      const next=await d.status();
      assert.notEqual(next.id,row.id);assert.equal(next.dirty,false);
      const after=(await d.word()).blocks.map(b=>[b.type,b.text]);
      const expected=row.before.map(([type,text])=>[type,row.after&&text===row.p.text?row.after:text]);
      assert.deepEqual(after,expected);
      assert.equal(sha(readFileSync(originals[i])),source[i]);
      log('cold '+i,{id:next.id,prior:row.id,file:row.name,text:row.after??row.p.text,digest:sha(readFileSync(path(row.name)))});
      d.record(scene,row.name,report);await c.shot(scene+'-cold-'+i);
    }
  }
  try{await run({first,docs,add,links,stamp,history,status,close,cold,tabMenu,split,log})}
  finally{connections.forEach(h=>h.close())}
}
export async function move(c,press,rows){
  await windows(c,transfer,async({first,docs,add,stamp,history,status,close,cold,tabMenu,split})=>{
    await add(0);
    if(!press)await tabMenu(0,true);
    else{
      await c.until(()=>rows('窗口').some(row=>row.route.at(-1)===route&&!row.enabled),'single document gray');
      await first.snap('native-single');
    }
    await stamp(first,0);await history(first,0);
    await add(1);await stamp(first,1);
    const second=await split(1);
    await history(second,1);
    assert.equal((await status(0)).cursor,docs[0].cursor+1);
    await close(second,1);
    await first.snap('after-close');
    assert.equal((await status(0)).cursor,docs[0].cursor+1);
    await cold();
    c.passed(press?'UI-N135':'UI-Z032');
  },press);
}

export const nativeTransfer=c=>runNativeMenu(c,'nativeWindowTransfer',(press,rows)=>move(c,press,rows));

export const nativeSame=c=>runNativeMenu(c,'nativeWindowSame',async(press,rows,send)=>{
  await windows(c,book,async({add,first,docs,stamp,history,cold,log})=>{
    await add(0);
    await stamp(first,0);await history(first,0);
    await first.select(0,0,3);const initial=await first.snap('before-same');
    assert.equal(initial.selection,docs[0].p.text.slice(0,3));
    await c.evaluate('(()=>{const open=window.open.bind(window);window.open=(...opts)=>{const w=open(...opts);if(opts[1]?.startsWith("mokrew-word-"))window.wordTwin=w;return w}})()');
    await press('窗口','新建窗口');
    const title=await c.until(()=>c.evaluate('window.wordTwin?.document.querySelector('+q(paragraph(docs[0].p.id).replace(body,'.word-paired-body'))+')?.textContent==='+q(docs[0].after)+'&&window.wordTwin.document.title'),'second view of first draft');
    assert.equal(title,book[0]+' · 2');
    const target=await c.until(async()=>(await fetch(c.debugHttp+'/json/list').then(r=>r.json())).find(row=>row.title===title),'second view target');
    log('same view',{target:target.title,url:target.url,doc:docs[0].id,unsaved:docs[0].after});
    await c.evaluate('window.wordTwin.document.querySelector(\'.panel-toolbar button[aria-label="关闭窗口"]\').click()');
    await c.until(()=>c.evaluate('window.wordTwin.closed'),'close only the second view');
    await send('document/focus');
    const returned=await first.snap('same-returned');assert.equal(returned.selection,initial.selection);
    for(const mode of ['shortcut','menu']){
      if(mode==='menu')await press('窗口','关闭窗口');
      else{await send('document/focus');await send('document/close')}
      await first.drv.observe(closeDialog);
      const snap=await first.snap(mode+'-cancel');assert.deepEqual(snap.prompt,book);
      await first.mouseClick(label(closeDialog,'取消'));
      await c.until(async()=>!(await first.state()).prompt.length,'cancel '+mode);
      const stay=await first.snap(mode+'-restored');
      assert.equal(stay.selection,initial.selection);
      assert.deepEqual(stay.tabs,initial.tabs);
    }
    await cold();c.passed('UI-N130','UI-N131');
  });
});

async function matrix(c,names,press,rows){
  const doPair=names===pair;
  await windows(c,names,async({first,docs,links,log,stamp,history,status,add,split,close,cold})=>{
    await c.call('Emulation.clearDeviceMetricsOverride');
    await add(0);
    if(doPair){
      await first.mouseClick('.document-ribbon [data-office-tab=view]');
      await first.drv.observe('.document-ribbon button[aria-label="重设位置"]:disabled');
      await first.snap('single');
    }
    await add(1);
    const second=await split(1),wins=[first,second];
    const heads=names.map((name,i)=>(i+1)+' '+name);
    const checkActive=async i=>{
      await c.until(async()=>(await wins[i].state()).focus,'focused '+i);
      const entries=await c.until(()=>{
        const entries=rows('窗口').filter(item=>/^\d+ /u.test(item.route.at(-1)));
        return entries.length===2&&entries[i].checked&&entries;
      },'active window menu '+i);
      assert.deepEqual(entries.map(e=>e.route.at(-1)),heads);
      assert.deepEqual(entries.map(e=>e.checked),[i===0,i===1]);
      assert.equal(await wins[i].activeDocument(),docs[i].id);
      log('active menu '+i,{entries});
    };
    const switchTo=async(label,i)=>{
      await press('窗口',label);
      await checkActive(i);
    };
    if(press){
      await checkActive(1);
      await second.select(1,0,4);
      await switchTo('显示上一个窗口',0);
      await first.select(0,1,4);
      const get=async(i,step)=>{
        const data=await wins[i].snap(step);
        assert.equal(data.selection,docs[i].p.text.slice(i===0?1:0,4));
      };
      await get(0,'first-selection');
      await switchTo('显示下一个窗口',1);await get(1,'second-selection');
      await switchTo('显示上一个窗口',0);await get(0,'first-returned');
      await switchTo('显示下一个窗口',1);await get(1,'second-returned');
      await switchTo(heads[0],0);await get(0,'number-one');
    }
    const pos=async()=> (await links()).map(w=>w.bounds);
    const stage=async name=>{
      const data=[];
      for(const [i,win] of wins.entries()){
        const s=await win.snap(name+'-'+i);
        assert.equal(s.active,docs[i].id);assert.equal(s.title,names[i]+' · mokrew');
        assert.ok(s.toolbar&&s.pages>1);data.push(s);
      }
      return data;
    };
    const run=async(name,axis)=>{
      if(press)await press('窗口',name);
      else{
        await first.view('重排窗口');
        await first.snap('menu-'+axis);
        await first.mouseClick(label(menu,name));
      }
      await c.until(async()=>{
        const [a,b]=await pos();
        return axis==='y'?a.y+a.height===b.y&&a.x===b.x&&a.width===b.width:
          a.x+a.width===b.x&&a.y===b.y&&a.height===b.height;
      },'shared '+axis+' edge');
      const bounds=await pos();
      assert.ok(bounds.every(b=>b.width>=440&&b.height>=340));
      if(press)await checkActive(0);
    };
    await second.evaluate('window.resizeBy(-125,-80)');
    await c.until(async()=>{const [a,b]=await pos();return a.width!==b.width},'different initial window widths');
    await first.setZoom(90);await second.setZoom(110);
    await first.select(0,2);await second.select(1,4);
    for(const [i,w] of wins.entries())await w.evaluate('document.querySelector('+q(body)+').scrollTop='+(105+i*80));
    const before=await stage('before');
    assert.deepEqual(before.map(w=>w.scale),['90%','110%']);
    assert.deepEqual(before.map(w=>w.caret?.offset),[2,4]);
    const original=await pos();
    await run('水平平铺','y');
    const above=await stage('horizontal');
    assert.deepEqual(above.map(w=>w.scroll[1]),before.map(w=>w.scroll[1]));
    await first.drv.clickGlyph(paragraph(docs[0].p.id),2);
    await first.drv.select(paragraph(docs[0].p.id),paragraph(docs[0].p.id),2,2);
    assert.equal((await first.drv.cursor()).offset,2);
    await run('垂直平铺','x');
    const side=await stage('vertical');
    assert.deepEqual(side.map(w=>w.scale),before.map(w=>w.scale));
    assert.deepEqual(side.map(w=>w.pages),before.map(w=>w.pages));
    assert.deepEqual(side.map(w=>w.caret?.offset),[2,4]);
    const vertical=await pos();
    await first.evaluate('window.resizeBy(-95,-80)');
    await second.evaluate('window.resizeBy(-120,-55)');
    await c.until(async()=>(await pos()).every((r,i)=>r.width<vertical[i].width),'resize each side');
    for(const [i,w] of wins.entries())await w.evaluate('document.querySelector('+q(body)+').scrollTop='+(195+i*75));
    const moved=await stage('changed-viewports');
    assert.ok(moved.every(w=>w.collapsed));
    if(press){
      await first.mouseClick('.document-ribbon .office-group-overflow');
      await first.drv.observe('.menu [role=menuitem]');
      const groups=await first.evaluate('Array.from(document.querySelectorAll(".menu [role=menuitem]"),n=>n.ariaLabel)');
      assert.ok(groups.length);log('narrow groups',{groups});await first.snap('narrow-groups');
      await first.drv.press('Escape','Escape',27);
      await first.idle();
      // Esc returns focus to the insertion point. Scroll after that navigation.
      await first.evaluate('document.querySelector('+q(body)+').scrollTop=195');
      assert.deepEqual((await first.snap('before-reset')).scroll,moved[0].scroll);
    }
    await first.view('重设位置');
    await c.until(async()=>q(await pos())===q(original),'restore each window');
    const restored=await stage('restored');
    for(const key of ['scale','pages'])assert.deepEqual(restored.map(w=>w[key]),before.map(w=>w[key]));
    assert.deepEqual(restored.map(w=>w.scroll[1]),moved.map(w=>w.scroll[1]));
    assert.deepEqual(restored.map(w=>w.caret?.offset),[2,4]);
    if(press)await checkActive(0);
    await stamp(first,0);await history(first,0);
    assert.equal((await status(1)).cursor,docs[1].cursor);
    if(press)await switchTo('显示下一个窗口',1);
    await stamp(second,1);await history(second,1);
    assert.equal((await status(0)).cursor,docs[0].cursor+1);
    await close(second,1);
    await cold();
    c.passed(...(doPair?['UI-T285','UI-T290']:press?['UI-N133','UI-N134','UI-N136','UI-N137','UI-N141']:['UI-L130','UI-L131']));
  },press);
}
export const tile=c=>matrix(c,transfer);
export const arrange=c=>matrix(c,pair);
export const nativeLayout=c=>runNativeMenu(c,'nativeWindowLayout',(press,rows)=>matrix(c,transfer,press,rows));

async function three(c,press,rows,send){
  const names=[...transfer,'巡检丙.docx'];
  copyFileSync(join(c.project,book[0]),join(c.project,names[2]));
  await c.evaluate('document.querySelector("[aria-label=文件工作区]").dispatchEvent(new Event("change",{bubbles:true}))');
  await c.call('Emulation.clearDeviceMetricsOverride');
  await windows(c,names,async({first,add,links,log,docs,stamp,history,split,close,cold})=>{
    await add(0);await add(1);
    const second=await split(1);
    if(press){
      await press('窗口','显示上一个窗口');
      await c.until(()=>first.evaluate('document.hasFocus()'),'primary editor returns');
    }
    await add(2);
    const third=await split(2),wins=[first,second,third];
    const check=async(i,step)=>{
      const snapshot=await wins[i].snap(step);
      assert.equal(snapshot.selection,docs[i].p.text.slice(i,i+3));
      assert.equal(snapshot.active,docs[i].id);
    };
    const activate=async(i,step)=>{
      // Avoid a double-click gesture on title bars. Swift checks the actual
      // focused AX window, independently of the renderer menu snapshot.
      await new Promise(done=>setTimeout(done,600));
      const point=await send('title/'+names[i]);
      log('title click '+step,{i,point});
      await check(i,step);
    };
    await third.select(2,2,5);
    if(press)await press('窗口','显示上一个窗口');
    await second.select(1,1,4);
    if(press)await press('窗口','显示上一个窗口');
    await first.select(0,0,3);
    const before=await links();
    if(press)await press('窗口','层叠');
    else{await first.view('重排窗口');await first.mouseClick(label(menu,'层叠'))}
    await c.until(async()=>(await links()).every(w=>w.arranged),'three cascaded workbenches');
    const stack=await links();
    const [a,b,d]=[stack[1],stack[2],stack[0]].map(w=>w.bounds);
    assert.equal(a.width,b.width);assert.equal(a.height,d.height);
    assert.ok(a.x<b.x&&b.x<d.x);assert.ok(a.y+16<=b.y&&b.y+16<=d.y);
    log('stack',{before,stack});
    await check(0,'front');await check(1,'back');await check(2,'middle');
    if(press){
      await activate(0,'raised-front');await activate(2,'raised-middle');await activate(1,'raised-back');
      await press('窗口','显示上一个窗口');
      await c.until(()=>rows('窗口').some(r=>r.checked&&r.route.at(-1)==='1 '+names[0]),'cycle to first');
      await check(0,'cycled');
    }
    await first.view('重设位置');
    await c.until(async()=>q((await links()).map(w=>w.bounds))===q(before.map(w=>w.bounds)),'all three positions restored');
    for(const i of [0,1,2])await check(i,'restored-'+i);
    await stamp(first,0);await history(first,0);
    if(press)await press('窗口','显示上一个窗口');
    await stamp(third,2);await history(third,2);await close(third,2);
    assert.deepEqual((await links()).map(w=>w.title),names.slice(0,2));
    if(press){
      const target='2 '+names[1];
      await c.until(()=>rows('窗口').some(r=>r.route.at(-1)===target),'remaining window in menu');
      if(!(await second.state()).focus)await press('窗口',target);
      await c.until(async()=>(await second.state()).focus,'remaining editor active');
    }
    await check(1,'middle-closed-second-intact');
    assert.ok((await first.state()).tabs[0].dirty);
    await stamp(second,1);await history(second,1);await close(second,1);
    await cold();c.passed(press?'UI-N138':'UI-L132');
  },press);
}
export const nativeCascade=c=>runNativeMenu(c,'nativeWindowCascade',(press,rows,send)=>three(c,press,rows,send));
export const cascade=c=>three(c);

export const nativeBottom=c=>runNativeMenu(c,'nativeWindowBottom',(press,rows,send)=>minimize(c,press,rows,send,false));
export const nativeDockWindow=c=>runNativeMenu(c,'nativeWindowDock',(press,rows,send)=>minimize(c,press,rows,send,true));
async function minimize(c,press,rows,send,dock){
  await windows(c,transfer,async({first,docs,links,log,stamp,history,add,split,close,cold})=>{
    await add(0);await add(1);
    const other=await split(1);
    await other.select(1,4);
    const before=await other.snap('before-minimize');
    assert.equal(before.caret.offset,4);
    const active=i=>rows('窗口').some(row=>row.checked&&row.route.at(-1)===(i+1)+' '+transfer[i]);
    await c.until(()=>active(1),'number two selected');
    await send('document/minimize');
    await c.until(async()=>(await links())[1].minimized&&active(0),'minimized second document');
    const hidden=await first.snap('minimized');
    assert.ok(hidden.links[1].minimized);
    // AppKit appends this unnumbered item to the Window menu itself.
    const target=dock?'document/dock':'窗口/'+transfer[1]+' · mokrew';
    const action=await send(target);
    log('minimized return',{target,action});
    if(dock)assert.equal(action,'restored');
    await c.until(async()=>!(await links())[1].minimized&&active(1),'native window restored');
    const back=await other.snap('restored');
    assert.equal(back.active,docs[1].id);assert.equal(back.caret.offset,4);
    assert.equal(back.caret.page,before.caret.page);
    log('macOS window menu',{target,before:before.caret,after:back.caret});
    await stamp(other,1);await history(other,1);
    await close(other,1);
    await stamp(first,0);await history(first,0);
    await cold();
    c.passed(dock?'UI-N132':'UI-N142');
  },press);
}
