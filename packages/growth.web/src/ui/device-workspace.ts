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
import { array, integer, obj, str, type Obj } from '@mokrew/contracts/json-values';
import { button, element } from '@mokrew/workbench/ui/elements';
import type { Label } from '@mokrew/workbench/workbench-ui';
import type { Workbench } from './web.js';

const rows=(value:unknown)=>array(value).map(obj);
const text=(value:unknown)=>str(value)??'';
const line=()=>element('div','runtime-actions');
function option(id:string,label:string) {
  const node=element('option','',label);
  node.value=id;
  return node;
}

/** Remote content never enters the local editor, login state, browser DOM or provider forms. */
export function remoteWorkspace(app:Workbench,parent:HTMLElement,signal:AbortSignal) {
  const panel=element('section','device-workspace');
  const header=line(),status=element('p','muted'),navigation=line(),content=element('div','device-content');
  const controls=line(),composer=element('textarea'),actions=line(),footer=element('div','device-compose');
  composer.rows=2;
  composer.maxLength=64000;
  composer.setAttribute('aria-label',app.tr('session'));
  status.setAttribute('role','status');
  footer.append(controls,composer,actions);
  panel.append(header,navigation,status,content,footer);
  panel.hidden=true;
  parent.append(panel);
  let connection='',role='',session='',generation=0,revision='',mode='chat',before='',busy=false;
  let state:Obj={}, references:Obj[]=[],history:Obj[]=[];
  const drafts=new Map<string,{text:string;references:Obj[]}>();
  const api=(args:Obj)=>app.api('account.devices',args,signal,false,true).then(obj);
  const allowed=(op:string)=>array(obj(state.capabilities).actions).includes(op);
  const current=()=>rows(state.sessions).find(r=>r.id===session);
  const run=async(op:string,args:Obj={})=>{
    const id=connection;
    const result=await api({action:'remote',connection:id,op,args});
    if (signal.aborted||connection!==id) throw new Error('Connection closed');
    return result;
  };
  function close() {
    generation++;
    if (connection) void app.api('account.devices',{action:'disconnect',connection},undefined,false,true).catch(()=>{});
    connection=role=session=revision=before=composer.value=status.textContent='';
    busy=false;mode='chat';state={};references=[];history=[];drafts.clear();
    panel.hidden=true;
    content.replaceChildren();controls.replaceChildren();actions.replaceChildren();navigation.replaceChildren();header.replaceChildren();
  }
  async function task(work:()=>Promise<void>) {
    if (busy || signal.aborted) return;
    busy=true;
    const owner=generation;
    status.textContent='';
    try { await work() }
    catch {
      if (generation===owner&&!signal.aborted) status.textContent=app.tr('deviceFailure');
    } finally { if (generation===owner) busy=false }
  }
  const action=(key:Label,work:()=>Promise<void>,primary=false)=>
    button(app.tr(key),()=>void task(work),undefined,primary?'primary-button':'flat-button');
  async function mutate(op:string,args:Obj) {
    await run(op,{session,...args});
    await refresh(true);
  }
  function permissions(row:Obj) {
    const group=line(),scope=element('select'),target=element('select');
    scope.setAttribute('aria-label',app.tr('approvalScope'));
    target.setAttribute('aria-label',app.tr('approvalTarget'));
    for (const value of array(row.scopes)) {
      if (value==='session'||value==='workspace'||value==='once') scope.append(option(value,
        app.tr(value==='once'?'approvalAllowOnce':value==='session'?'approvalScopeSession':'approvalScopeWorkspace')));
    }
    for (const value of array(row.ranges)) {
      if (value==='file'||value==='directory'||value==='operation') target.append(option(value,
        app.tr(value==='file'?'approvalTargetFile':value==='directory'?'approvalTargetDirectory':'approvalTargetOperation')));
    }
    const resolve=(decision:string)=>mutate('approval.resolve',{turnId:row.turnId,callId:row.callId,approvalId:row.approvalId,
      decision,scope:scope.value,target:target.value});
    if (!row.once) group.append(scope,target);
    group.append(action('approvalReject',()=>resolve('deny')));
    if (row.once||scope.value && target.value) group.append(action(row.once?'approvalAllowOnce':'approvalAllow',()=>resolve('allow'),true));
    content.append(element('pre','',text(row.details)),group);
  }
  function question(row:Obj) {
    const answers=rows(row.questions).map(q=>{
      const label=element('label','',text(q.question)),field=element('input');
      const options=element('select');
      options.multiple=q.type==='multiple';
      if (!options.multiple) options.append(option('',''));
      for (const choice of rows(q.options)) options.append(option(text(choice.label),text(choice.label)));
      if (q.type!=='text') label.append(options);
      label.append(field);content.append(label);
      return ()=>{
        const selected=[...options.selectedOptions].map(opt=>opt.value).filter(Boolean);
        return selected.length||field.value?{selected,text:field.value}:null;
      };
    });
    content.append(action('confirm',()=>mutate('question.answer',{turnId:row.turnId,requestId:row.requestId,answers:answers.map(read=>read())})));
  }
  function drawQueue(row:Obj) {
    if (!allowed('message.queue')||row.mode==='full') return;
    const queue=rows(state.queue);
    const queueAction=(action:string,item?:Obj,params:Obj={})=>mutate('message.queue',{action,order:state.queueOrder,
      target:item&&{id:item.id,kind:item.kind,requestId:item.requestId,version:item.version},...params});
    if (queue.length||state.queuePaused) content.append(action(state.queuePaused?'resumeQueue':'pauseQueue',
      ()=>queueAction(state.queuePaused?'resume':'pause')));
    for (const item of [...queue,...rows(state.undelivered)]) {
      const group=line();
      group.append(element('span','',text(item.text)));
      if (item.kind==='undelivered') group.append(action('queueRecover',()=>queueAction('recover',item)));
      if (item.kind==='queued') {
        if (row.activeTurnId) group.append(action('queueSteer',()=>queueAction('steer',item,{turnId:row.activeTurnId})));
        if (Number(item.position)>1) group.append(action('queueFirst',()=>queueAction('move',item,{position:1})));
        group.append(action('queueRemove',()=>queueAction('remove',item)));
      }
      content.append(group);
    }
  }
  function compose(row:Obj|undefined) {
    controls.replaceChildren();actions.replaceChildren();
    footer.hidden=mode!=='chat'||!!before||!allowed('message.send')||!!session&&!row||row?.mode==='full'||
      role!=='agent'&&!!row&&row.mode!=='read-only';
    if (footer.hidden) return;
    if (row&&allowed('model.use')) {
      const pick=element('select'),selected=obj(row.model);
      pick.setAttribute('aria-label',app.tr('chooseModel'));
      pick.append(option('',app.tr('chooseModel')));
      const models=rows(state.providers).flatMap(p=>array(p.models).map(id=>({provider:text(p.id),modelId:text(id),label:text(p.name)+' · '+text(id)})));
      for (const [index,model] of models.entries()) {
        const entry=option(String(index),model.label);
        entry.selected=selected.providerId===model.provider&&selected.modelId===model.modelId;
        pick.append(entry);
      }
      pick.onchange=()=>{const model=models[Number(pick.value)];if (pick.value&&model) void task(()=>mutate('model.use',{provider:model.provider,modelId:model.modelId}))};
      controls.append(pick);
    }
    if (row&&allowed('session.permissionMode')) controls.append(action(row.mode==='approval'?'permissionReadOnly':'permissionApproval',
      ()=>mutate('session.permissionMode',{mode:row.mode==='approval'?'read-only':'approval'})));
    for (const ref of references) controls.append(button(text(ref.name)+' ×',()=>{
      references=references.filter(item=>item!==ref);
      compose(row);
    },undefined,'flat-button'));
    const send=async(delivery:string,goal=false)=>{
      const value=composer.value,requestId=crypto.randomUUID();
      if (!value.trim()&&!references.length||goal&&!value.trim()) return;
      const target=session?{session}:{workspace:state.selected,mode:role==='agent'?'approval':'read-only',promptLanguage:app.language};
      const args={...target,delivery,requestId,turnId:row?.activeTurnId,references,...goal?{objective:value}:{text:value}};
      let receipt:Obj;
      try { receipt=await run(goal?'goal.set':'message.send',args) }
      catch {
        if (!allowed('message.receipt')) throw new Error('Delivery unconfirmed');
        receipt=await run('message.receipt',{requestId});
      }
      if (!receipt.sessionId||receipt.requestId!==requestId) {status.textContent=app.tr('deviceUnknownReceipt');return}
      drafts.delete(session);
      if (composer.value===value) composer.value='';
      references=[];session=text(receipt.sessionId);
      await refresh(true);
    };
    if (row?.turnId&&row.busy) actions.append(action('stop',()=>mutate('session.stop',{turnId:row.turnId})));
    if (row?.activeTurnId&&role==='agent') actions.append(action('steer',()=>send('steer')));
    if (!row?.goal&&allowed('goal.set')) actions.append(action('goal',()=>send('queue',true)));
    actions.append(action(row?.busy?'queueMessage':'send',()=>send('queue'),true));
  }
  function draw() {
    mode='chat';
    const row=current(),workspace=rows(state.workspaces)[0];
    const pick=element('select');
    pick.setAttribute('aria-label',app.tr('session'));
    pick.append(option('',app.tr('newSession')));
    for (const s of rows(state.sessions)) pick.append(option(text(s.id),text(s.name)||text(s.id)));
    pick.value=session;
    pick.onchange=()=>{
      if (busy) {pick.value=session;return}
      drafts.set(session,{text:composer.value,references});
      session=pick.value;before='';
      const draft=drafts.get(session);
      composer.value=draft?.text??'';references=draft?.references??[];
      void task(()=>refresh(true));
    };
    navigation.replaceChildren(element('strong','',text(workspace?.name)),pick);
    if (workspace?.root) navigation.append(action('files',async()=>{history=[{id:workspace.root}];await folder()}));
    const last=content.scrollHeight-content.scrollTop-content.clientHeight<36;
    content.replaceChildren();
    if (before) content.append(action('jumpLatest',async()=>{before='';await refresh(true)}));
    const first=rows(state.messages)[0]?.turnId;
    if (first&&state.hasEarlier) content.append(action('deviceEarlier',async()=>{before=text(first);await refresh(true)}));
    for (const msg of rows(state.messages)) {
      const node=element('p',msg.role==='user'?'device-user':'',text(msg.text));
      content.append(node);
      if (msg.role==='approval'&&allowed('approval.resolve')) permissions(msg);
      if (msg.role==='question'&&allowed('question.answer')) question(msg);
      for (const file of rows(msg.files)) content.append(button(text(file.name),()=>void task(()=>preview(file,0)),undefined,'flat-button'));
    }
    if (row&&!before) {
      if (row.busy) content.append(element('p','muted',text(row.tool)||app.tr('goalRunning')));
      if (row.goal) {
        const goal=obj(row.goal),details=line();
        details.append(element('strong','',text(goal.objective)));
        if (allowed('goal.pause')&&row.mode!=='full'&&['active','paused'].includes(text(goal.status))) {
          const pause=goal.status==='active';
          details.append(action(pause?'goalPauseShort':'goalResumeShort',()=>mutate(pause?'goal.pause':'goal.resume',
            {goalId:goal.id,revision:goal.revision})));
        }
        content.append(details);
      }
      drawQueue(row);
    }
    compose(row);
    if (last&&!before) content.scrollTop=content.scrollHeight;
  }
  async function folder(offset=0) {
    const current=history.at(-1);
    if (!current) return;
    const result=await run('files.list',{id:current.id,offset});
    mode='files';footer.hidden=true;
    navigation.replaceChildren(action('session',()=>refresh(true)),element('strong','',text(current.name)||app.tr('files')));
    if (history.length>1) navigation.append(action('back',async()=>{history.pop();await folder()}));
    if (!offset) content.replaceChildren();
    for (const file of rows(result.items)) {
      const group=line();
      group.append(button(text(file.name),()=>void task(async()=>{
        if (file.folder) {history.push(file);await folder()}
        else await preview(file,0);
      }),undefined,'flat-button'));
      if (role==='agent') group.append(action('attach',async()=>{
        if (!references.some(ref=>ref.id===file.id)) references.push({kind:file.folder?'directory':'file',id:file.id,name:file.name});
        await refresh(true);
      }));
      content.append(group);
    }
    if (result.more) {
      const more=action('more',async()=>{await folder(offset+120);more.remove()});
      content.append(more);
    }
  }
  async function preview(file:Obj,index:number) {
    const result=await run(index&&allowed('preview.page')?'preview.page':'preview.open',{id:file.id,index,page:index});
    const wasFiles=mode==='files';
    if (!wasFiles) mode='preview';
    footer.hidden=true;
    navigation.replaceChildren(action('back',()=>wasFiles?folder():refresh(true)),element('strong','',text(file.name)));
    content.replaceChildren();
    if (result.type==='page'&&text(result.data).startsWith('/9j/')) {
      const image=element('img');
      image.alt=text(file.name);
      image.src='data:image/jpeg;base64,'+text(result.data);
      content.append(image);
      if (index>0) navigation.append(action('devicePreviousPage',()=>preview(file,index-1)));
      navigation.append(element('span','',(index+1)+' / '+String(integer(result.count)??1)));
      if ((integer(result.count)??0)>index+1) navigation.append(action('deviceNextPage',()=>preview(file,index+1)));
    } else if (result.type==='text'||result.type==='office') {
      const sheets=rows(result.sheets).map(sheet=>[text(sheet.name),...array(sheet.rows).map(row=>array(row).map(text).join('\t'))].join('\n'));
      const slides=rows(result.slides).map(slide=>text(slide.text));
      content.append(element('pre','',[...sheets,...slides].join('\n\n')||text(result.text)));
    } else throw new Error('Unsupported projection');
  }
  async function refresh(force=false) {
    const next=await run('state',{session:session||undefined,beforeTurnId:before||undefined});
    const stamp=JSON.stringify([next.cursor,next.revision,next.messages,next.sessions]);
    if (stamp!==revision||force) {state=next;revision=stamp;draw()}
  }
  const connect=(device:Obj)=>{
    close();
    panel.hidden=false;
    const owner=generation;
    header.append(element('strong','',text(device.name)),action('deviceRefresh',()=>refresh(true)),
      button(app.tr('deviceDisconnect'),close,undefined,'flat-button'));
    void task(async()=>{
      const peer=await api({action:'connect',host:device.id});
      if (generation!==owner) {await api({action:'disconnect',connection:peer.connection});return}
      connection=text(peer.connection);role=text(peer.role);
      await refresh(true);
      panel.scrollIntoView({block:'nearest'});
    });
  };
  const poll=window.setInterval(()=>{
    if (connection&&mode==='chat'&&!before&&!busy&&!document.hidden&&!content.contains(document.activeElement)&&
      !controls.contains(document.activeElement)) void task(()=>refresh());
  },2500);
  signal.addEventListener('abort',()=>{window.clearInterval(poll);close()},{once:true});
  return {connect,close};
}
