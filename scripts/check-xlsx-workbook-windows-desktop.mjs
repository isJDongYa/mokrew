import assert from 'node:assert/strict';
import {once} from 'node:events';
import {copyFileSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {sha} from './xlsx-function-roundtrip.mjs';

const file='xlsx-04-tables-validation-review.xlsx';
export const workbookWindowFixtures=[file];
const grid='.worksheet-grid:not([hidden])',names='.worksheet-formula-editing > input:first-child';
const cell=ref=>grid+' td[data-cell="'+ref+'"]';
const zoom='.sheet-status-tools .zoom-controls:not([hidden]) input[data-zoom]';
const action=name=>'.office-action[aria-label="'+name+'"]';
const menu=name=>'[role^=menuitem][aria-label="'+name+'"]';
const pair=['并排比较','同步滚动','重设位置'];
const titles=['水平平铺','垂直平铺','层叠'];
const tab='[data-view=document] .tab[data-active=true]';
const view='.document-ribbon [data-office-tab="view"]';
const scroll=grid+' .worksheet-scroll';

async function connectChild({debugHttp,call,until}){
  const {targetInfo}=await call('Target.getTargetInfo',{});
  const page=await until(async()=>(await fetch(debugHttp+'/json/list').then(r=>r.json())).find(
    row=>row.type==='page'&&row.id!==targetInfo.targetId&&row.url===targetInfo.url),'second workbench debugger target');
  const socket=new WebSocket(page.webSocketDebuggerUrl);
  await once(socket,'open',{signal:AbortSignal.timeout(8000)});
  let serial=0;
  const invoke=(method,params)=>new Promise((resolve,reject)=>{
    if(socket.readyState!==WebSocket.OPEN){reject(Error('Second window was closed'));return}
    const id=++serial;
    const remove=()=>{socket.removeEventListener('message',handle);clearTimeout(timer)};
    const handle=event=>{
      const reply=JSON.parse(event.data);
      if(reply.id!==id)return;
      remove();
      if(reply.error)reject(Error(reply.error.message));
      else resolve(reply.result);
    };
    const timer=setTimeout(()=>{remove();reject(Error('Second window timed out on '+method))},8000);
    socket.addEventListener('message',handle);
    socket.send(JSON.stringify({id,method,params}));
  });
  const evaluate=async expression=>{
    const report=await invoke('Runtime.evaluate',{expression,returnByValue:true,awaitPromise:true});
    if(report.exceptionDetails)throw Error(report.exceptionDetails.exception?.description??report.exceptionDetails.text);
    return report.result.value;
  };
  return {call:invoke,evaluate,close:()=>socket.close()};
}

function windowDriver({ui,until}){
  return function driver({call,evaluate}){
    const wait=s=>until(()=>evaluate('!!'+ui(s)),'rendered '+s);
    const visible=s=>evaluate('Boolean('+ui(s)+'?.getClientRects().length && !'+ui(s)+'.closest("[inert]"))');
    const frames=()=>evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))');
    const tap=async s=>{
      await until(()=>visible(s),'visible '+s);
      await evaluate('(()=>{const button='+ui(s)+';if(button.disabled)throw Error("Disabled "+button.ariaLabel);button.click()})()');
      if(s!==action('关闭窗口'))await frames();
    };
    const showWindowGroup=async caption=>{
      if(!await visible(action(caption))){
        const trigger='.office-group-trigger[aria-label="窗口"]';
        if(await visible(trigger))await tap(trigger);
        else{await tap('button[aria-label="更多功能组"]');await tap(menu('窗口'))}
      }
    };
    const invoke=async caption=>{
      await showWindowGroup(caption);
      await tap(action(caption));
    };
    const field=async(s,value)=>{
      await wait(s);
      await evaluate(`(()=>{const input=${ui(s)};input.focus();input.value=${JSON.stringify(value)};
        input.dispatchEvent(new Event('input',{bubbles:true}));
        input.dispatchEvent(new KeyboardEvent('keydown',{key:'Enter',bubbles:true}))})()`);
      await frames();
    };
    const select=async ref=>{await field(names,ref);await wait(cell(ref)+'.worksheet-active-cell')};
    const value=(ref,text)=>until(()=>evaluate(ui(cell(ref))+'?.textContent.trim()==='+JSON.stringify(text)),ref+' displays '+text);
    const enter=async(ref,text)=>{
      await select(ref);
      await field('.worksheet-formula-editing > .worksheet-formula-input',text);
      await value(ref,text);
    };
    const status=()=>evaluate(`(()=>{
      const scroller=${ui(scroll)};
      return {title:document.title,documentId:${ui(tab)}?.dataset.documentId,
        dirty:Boolean(${ui(tab+' .tab-dirty:not([hidden])')}),selection:${ui(names)}?.value,zoom:${ui(zoom)}?.value,
        x:scroller?.scrollLeft,y:scroller?.scrollTop,viewport:[innerWidth,innerHeight],
        buttons:${JSON.stringify(pair.map(action))}.map(s=>{const b=document.querySelector(s);return b?[b.disabled,b.getAttribute('aria-pressed')]:null})};
    })()`);
    const check=async expected=>until(async()=>{
      const state=await status();
      return Object.entries(expected).every(([k,v])=>JSON.stringify(state[k])===JSON.stringify(v));
    },'window '+JSON.stringify(expected));
    const shot=async name=>{
      if(!process.env.MOKREW_TEST_SCREENSHOTS)return;
      await frames();
      const image=await call('Page.captureScreenshot',{format:'png'});
      writeFileSync(join(process.env.MOKREW_TEST_SCREENSHOTS,'desktop-windows-'+name+'.png'),Buffer.from(image.data,'base64'));
    };
    const move=async(x,y)=>{await evaluate(ui(scroll)+'.scrollBy('+x+','+y+')');await frames()};
    return {wait,visible,frames,tap,showWindowGroup,invoke,select,enter,value,status,check,shot,move,evaluate,call};
  };
}

export async function checkWorkbookWindows(context){
  const {openOffice,activeDocument,host,until,project,savedChecklistSamples,saveDocument,passed}=context;
  const path=join(project,file),before=sha(readFileSync(path));
  const list=()=>context.evaluate('window.mokrew.sheetWindow("list")');
  const trace={file,before,steps:[]};
  const driver=windowDriver(context);
  const first=driver(context);
  let second,child;
  const status=async()=>{
    const {revision,dirty,cursor}=await host.runtime.dispatch('document.status',{id:await activeDocument()});
    return {revision,dirty,cursor};
  };
  const capture=async name=>{
    const views=[first,...(second?[second]:[])];
    const windows=await list(),state=await status();
    const panels=[];
    for(const [i,view] of views.entries()){
      if(view===first&&['single','new','pair','off','closed'].includes(name)){
        await view.showWindowGroup('并排比较');
      }
      await view.shot(name+'-'+(i+1));
      if(view===first&&await view.visible('.office-group-popup[aria-label="窗口"]')){
        for(const type of ['keyDown','keyUp'])await view.call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
        await view.frames();
      }
      panels.push(await view.status());
    }
    for(const panel of panels)assert.equal(panel.documentId,await activeDocument());
    trace.steps.push({name,windows,state,panels});
    if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'windows.json'),JSON.stringify(trace,null,2)+'\n');
    return windows;
  };
  const single=[[true,'false'],[true,'false'],[true,null]];
  const dual=[[false,'false'],[true,'false'],[true,null]];
  const paired=linked=>[[false,'true'],[false,String(linked)],[false,null]];
  try{
    await context.call('Emulation.clearDeviceMetricsOverride');
    await openOffice(file,grid);
    if(!await first.visible(names))await first.tap('.document-mode[aria-label="编辑"]');
    await first.select('C5');
    await first.tap(view);
    if(!await first.visible('.worksheet-grid-controls button[aria-label="显示比例"]'))await first.tap('.office-group-trigger[aria-label="工作表视图"]');
    await first.tap('.worksheet-grid-controls button[aria-label="显示比例"]');
    await first.tap('dialog.sheet-zoom-dialog[open] input[value="75"]');
    await first.tap('dialog.sheet-zoom-dialog[open] button[aria-label="确定"]');
    await first.check({title:file+' — Mokrew',selection:'C5',zoom:'75%',buttons:single});
    assert.equal((await capture('single')).length,1);
    const original=await status();
    await first.invoke('新建窗口');
    child=await connectChild(context);
    second=driver(child);
    await second.wait(grid);
    await until(()=>second.evaluate('document.querySelectorAll(".dock").length===1'),'second window uses the full editor area');
    await second.wait(names);
    await second.tap(view);
    await first.check({title:file+':1 — Mokrew',selection:'C5',zoom:'75%',buttons:dual});
    await second.check({title:file+':2 — Mokrew',selection:'A1',zoom:'100%',buttons:dual});
    assert.equal((await capture('new')).length,2);
    assert.deepEqual(await status(),original);
    const registered=await list();
    assert.ok(registered[0].windowGroup&&registered[1].ready);
    const childFrames=await second.evaluate('window.mokrew.sheetWindow("list")');
    assert.equal(childFrames[1].windowGroup,registered[0].windowGroup);
    await second.enter('H6','View-2');
    await first.value('H6','View-2');
    await first.check({selection:'C5',zoom:'75%',dirty:true});
    await second.check({selection:'H7',zoom:'100%',dirty:true});
    await capture('child-edit');
    await first.enter('H8','View-1');
    await second.value('H8','View-1');
    await first.check({selection:'H9',zoom:'75%',dirty:true});
    await second.check({selection:'H7',zoom:'100%',dirty:true});
    await capture('main-edit');
    for(const view of [first,second])assert.equal(await view.evaluate('document.querySelectorAll(".worksheet-peer-selection").length'),0);
    assert.equal((await status()).revision,original.revision+2);
    assert.equal(sha(readFileSync(path)),before);
    await second.invoke('切换窗口');
    await second.wait(menu(file+':1'));
    await second.wait(menu(file+':2'));
    await capture('switch');
    await second.tap(menu(file+':2'));
    await second.invoke('重排窗口');
    await second.wait(menu('水平平铺'));
    assert.deepEqual(await second.evaluate('[...document.querySelectorAll("[role=menuitem]")].map(e=>e.ariaLabel).filter(s=>'+JSON.stringify(titles)+'.includes(s))'),titles);
    await capture('arrange');
    await second.tap(menu('水平平铺'));
    const horizontal=await capture('horizontal');
    assert.equal(horizontal[1].bounds.y+horizontal[1].bounds.height,horizontal[0].bounds.y);
    assert.equal(horizontal[0].bounds.width,horizontal[1].bounds.width);
    await second.invoke('重排窗口');
    await second.tap(menu('垂直平铺'));
    const vertical=await capture('vertical');
    assert.equal(vertical[1].bounds.x+vertical[1].bounds.width,vertical[0].bounds.x);
    assert.equal(vertical[0].bounds.height,vertical[1].bounds.height);
    await second.invoke('重排窗口');
    await second.tap(menu('层叠'));
    const cascade=await capture('cascade');
    assert.equal(cascade[1].bounds.x-cascade[0].bounds.x,24);
    assert.equal(cascade[1].bounds.y-cascade[0].bounds.y,24);
    await second.invoke('并排比较');
    await first.check({buttons:paired(true),zoom:'100%'});
    await second.check({buttons:paired(true),zoom:'100%'});
    const bounds=list=>list.map(w=>w.bounds);
    assert.deepEqual(bounds(await capture('pair')),bounds(vertical));
    const pos=async driver=>{
      const {x,y}=await driver.status();
      return {x,y};
    };
    const move=async(driver,follower,x,y,sync=true)=>{
      const a=await pos(driver),b=await pos(follower);
      await driver.move(x,y);
      await driver.check({x:a.x+x,y:a.y+y});
      await follower.check({x:b.x+(sync?x:0),y:b.y+(sync?y:0)});
      await follower.frames();
      assert.deepEqual(await pos(driver),{x:a.x+x,y:a.y+y});
    };
    await move(second,first,0,360);
    await capture('sync-y');
    await move(first,second,280,0);
    await capture('sync-x');
    await second.invoke('同步滚动');
    await first.check({buttons:paired(false)});
    await move(second,first,140,180,false);
    await capture('off');
    await first.invoke('同步滚动');
    await second.check({buttons:paired(true)});
    await move(first,second,160,260);
    await capture('offset');
    await second.evaluate('window.moveBy(97,52);window.resizeBy(-110,-110)');
    await second.frames();
    const shifted=await capture('shift');
    assert.notDeepEqual(bounds(shifted),bounds(vertical));
    const fixed=await pos(first),other=await pos(second);
    await second.invoke('重设位置');
    assert.deepEqual(bounds(await capture('reset')),bounds(vertical));
    assert.deepEqual(await pos(first),fixed);
    assert.deepEqual(await pos(second),other);
    await first.invoke('并排比较');
    await first.check({buttons:dual});
    await second.check({buttons:dual});
    assert.deepEqual(bounds(await capture('exit')),bounds(cascade));
    await first.select('C5');
    await second.select('Z42');
    await capture('independent');
    await second.invoke('关闭窗口');
    await until(async()=> (await list()).length===1,'second native window closed');
    second=undefined;
    await first.check({selection:'C5',title:file+' — Mokrew',zoom:'100%',buttons:single,dirty:true});
    await first.value('H6','View-2');
    await first.value('H8','View-1');
    assert.equal((await status()).revision,original.revision+2);
    assert.equal(sha(readFileSync(path)),before);
    assert.deepEqual(bounds(await capture('closed')),[cascade[0].bounds]);
    await saveDocument();
    const saved=readFileSync(path);
    trace.after=sha(saved);
    assert.notEqual(trace.after,before);
    if(savedChecklistSamples)copyFileSync(path,join(savedChecklistSamples,'windows.xlsx'));
    await capture('saved');
    child.close();
    // Closing a linked peer also exits comparison, without changing the AST.
    const savedState=await status();
    await first.invoke('新建窗口');
    child=await connectChild(context);
    second=driver(child);
    await second.wait(names);
    await second.check({title:file+':2 — Mokrew',selection:'A1',zoom:'100%'});
    await first.check({buttons:dual});
    await first.invoke('并排比较');
    await first.check({buttons:paired(true)});
    await capture('pair-again');
    await second.evaluate('window.close()');
    await until(async()=> (await list()).length===1,'closing the linked native view exits comparison');
    second=undefined;
    await first.check({selection:'C5',title:file+' — Mokrew',buttons:single,dirty:false});
    assert.deepEqual(bounds(await capture('close-paired')),[cascade[0].bounds]);
    assert.deepEqual(await status(),savedState);
    await context.reopenSavedOffice(file,grid);
    await first.value('H6','View-2');
    await first.value('H8','View-1');
    await capture('reopened');
    passed('U-I25','U-I26','U-I27');
  }catch(error){
    console.error('Native windows',await list().catch(()=>[]));
    for(const [i,view] of [first,second].entries())if(view){
      console.error(i+1,await view.status().catch(()=>null));
      await view.shot('failure-'+(i+1)).catch(()=>{});
    }
    throw error;
  }finally{child?.close()}
}

export const windowIdentityFixtures=['xlsm','xltx','xltm'].map(kind=>'xlsx-36-survey-register.'+kind);

export async function checkWindowIdentities(context) {
  const {call,host,activeDocument,until,openOffice,toggleMax,project,savedChecklistSamples}=context;
  const driver=windowDriver(context),first=driver(context);
  await call('Emulation.clearDeviceMetricsOverride');
  const list=page=>page.evaluate('window.mokrew.sheetWindow("list")');
  const result=[];
  for(const name of windowIdentityFixtures){
    const path=join(project,name),before=sha(readFileSync(path)),kind=name.split('.').pop();
    await openOffice(name,grid);
    if(!await first.visible(names))await first.tap('.document-mode[aria-label="编辑"]');
    const id=await activeDocument();
    const status=()=>host.runtime.dispatch('document.status',{id});
    const original=await status();
    const {content}=await host.runtime.dispatch('document.preview',{id,view:'workbook-package'});
    assert.equal(content.identity,kind);
    await first.check({title:name+' — Mokrew',documentId:id});
    const [primary]=await list(first);
    assert.ok(primary.current&&primary.ready&&primary.windowGroup);
    for(const request of [['invalid'],['bind',{type:'document',resource:id,name:'foreign.docx'}]]){
      const message=await first.evaluate('window.mokrew.sheetWindow(...'+JSON.stringify(request)+').then(()=>null,e=>e.message)');
      assert.match(message,/工作簿/u);
    }
    assert.equal((await list(first))[0].title,name);
    await first.tap(view);
    await first.invoke('新建窗口');
    const child=await connectChild(context);
    try{
      const second=driver(child);
      await second.wait(grid);
      await first.check({title:name+':1 — Mokrew',documentId:id});
      await second.check({title:name+':2 — Mokrew',documentId:id});
      const frames=await list(second);
      assert.equal(frames.length,2);
      assert.ok(frames.every(f=>f.ready));
      assert.equal(frames.find(f=>f.current).windowGroup,primary.windowGroup);
      await first.shot(kind+'-first');
      await second.shot(kind+'-second');
      await second.evaluate('window.close()');
      await until(async()=>(await list(first)).length===1,'closed '+kind+' view');
      await first.check({title:name+' — Mokrew',documentId:id});
      const current=await status();
      for(const key of ['revision','dirty','cursor','version'])assert.equal(current[key],original[key]);
      assert.equal(sha(readFileSync(path)),before);
      result.push({name,before,id,kind,frames,revision:current.revision,dirty:current.dirty});
      if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'window-identities.json'),JSON.stringify(result,null,2)+'\n');
    }finally{child.close()}
    await toggleMax(false);
  }
  console.log('Verified native workbook windows',result.map(x=>x.kind).join(' '));
}
