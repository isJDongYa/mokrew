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
import { array, obj, str, type Obj } from '@mokrew/contracts/json-values';
import { pendingMessages, pendingTarget, queueOrder } from '@mokrew/contracts/pending';
import { approvalTargetLabel, providerModels, sessionPermissionMode } from '@mokrew/contracts/schema';
import type { ApprovalTarget, Input, ModelSelection, Session, ToolCall, Turn, Workspace } from '@mokrew/contracts/schema';
import type { Entry } from './index.js';
import { invalid, MobileFiles, within } from './mobile-files.js';
import { relative } from 'node:path';

export type Snapshot=ReturnType<Entry['snapshot']>;
export type Access={
  s:Snapshot; one:Session|undefined; sessions:Session[]; workspace:Workspace; files:MobileFiles;
  agent:boolean; actions:Set<string>; tools:Set<string>; workspaceApproval:boolean;
};
const active=(turn?:Turn)=>['running','waiting','stopping'].includes(turn?.status??'');
export const calls=(turn?:Turn)=>turn?.steps.flatMap(step=>step.kind==='assistant'?step.tools:[])??[];
const allowedTools=new Set(['file_write','file_replace','file_replace_all','file_move','file_mkdir','file_delete',
  'document_edit','document_save','document_render','terminal_run','ask_user']);
export function canDecide(access: Access, call: ToolCall) {
  const {workspace,tools,agent,one}=access;
  return agent && !!one && sessionPermissionMode(one)!=='full' && !call.binding &&
    allowedTools.has(call.name) && tools.has(call.name) &&
    (call.authorization?.targets??[]).every(t=>t.kind==='operation'||!!workspace.path && within(workspace.path,t.value));
}
export function approval(access:Access,turn:Turn,call:ToolCall) {
  const auth=call.authorization, path=access.workspace.path;
  if (!auth || !path || !canDecide(access,call)) invalid();
  const display=(t:ApprovalTarget)=>({kind:t.kind,
    label:approvalTargetLabel(t,t.kind==='operation'?t.value:access.workspace.name+'/'+relative(path,t.value))});
  const targets=auth.targets.map(display);
  const directories=auth.directoryTargets??[];
  const directoryTargets=directories.every(t=>within(path,t.value))?directories.map(display):[];
  const ranges=targets.some(t=>t.kind==='file')?['file',...(directoryTargets.length?['directory']:[])]:
    targets.some(t=>t.kind==='directory')?['directory']:['operation'];
  const scopes=auth.once?['once']:access.workspaceApproval?['session','workspace']:['session'];
  const input=call.input;
  const details=[input.command,input.cwd,input.workdir,input.reason,...targets.map(t=>t.label)].filter(v=>typeof v==='string'&&v);
  if (input.env) details.push(JSON.stringify(Object.keys(obj(input.env))));
  return {turnId:turn.id,callId:call.id,approvalId:auth.id,once:!!auth.once,targets,directoryTargets,
    scopes,ranges,scope:scopes[0],target:ranges[0],details:[...new Set(details)].join('\n')||call.name};
}
function goalState(row:Session) {
  if (!row.goal) return;
  const {id,objective,status,reason,checkingTurnId,blockedTurnId,skipped,revision=0}=row.goal;
  const match=row.turns.findLast(t=>t.goalId===id && t.goalCheck?.result &&
    (t.goalCheck.goalRevision??t.goalRevisionAtStart??0)===revision);
  return {id,objective,status,reason,checkingTurnId,blockedTurnId,skipped,revision,result:match?.goalCheck?.result};
}
function stage(s:Snapshot,row:Session,turn:Turn|undefined,tools:ToolCall[]) {
  if (turn?.status==='stopping') return 'stopping';
  if (row.goal?.checkingTurnId) return 'checking';
  if (!turn || !active(turn)) return row.queuePaused?'paused':row.queue.length?'queued':'idle';
  if (tools.some(t=>t.state==='permission' && !t.authorization?.decision)) return 'approval';
  if (tools.some(t=>t.question && !t.question.answers)) return 'question';
  if (turn.status==='waiting') return tools.some(t=>t.result?.summary?.growthRestart)?'restart':'waiting';
  if (turn.pendingMedia) return 'media';
  if (turn.stage==='tools' || tools.some(t=>t.state==='running')) return 'tool';
  if (s.diagnostics?.notices?.some(d=>d.scope?.turnId===turn.id && ['model-retrying','model-rate-limit'].includes(d.code))) return 'rate-limit';
  const stream=s.streams?.[row.id];
  return stream?.turnId===turn.id && stream.text?'responding':'thinking';
}
function selection(value?:ModelSelection) {
  if (!value) return;
  const {providerId,modelId,thinking}=value;
  return {providerId,modelId,thinking:thinking && {level:thinking.level,mode:thinking.mode,budget:thinking.budget}};
}
function rowState(access:Access,row:Session) {
  const {s,actions}=access;
  const turn=row.turns.at(-1), tools=calls(turn), checking=row.goal?.checkingTurnId;
  const pending=tools.find(c=>['running','permission','pending'].includes(c.state));
  const model=actions.has('model.use')?selection(row.model??s.defaultModel):undefined;
  return {id:row.id,name:row.name,parentId:row.parentId,workspace:row.workspaceId,mode:sessionPermissionMode(row),
    updated:row.updatedAt,turnId:checking||turn?.id,activeTurnId:row.activeTurnId,requestId:turn?.input.requestId,
    status:checking?'running':turn?.status??'idle',stage:stage(s,row,turn,tools),
    busy:!!checking||active(turn)||!!row.replacement||!row.queuePaused && !!row.queue.length,
    tool:pending?.name,toolCount:tools.length,queueCount:row.queue.filter(i=>i.source.kind==='user'&&!i.directive&&!i.questionId).length,
    queuePaused:!!row.queuePaused,goal:goalState(row),promptLanguage:row.promptLanguage,
    model,activeModel:model && active(turn)?selection(turn?.model):undefined,template:actions.has('template.show')&&s.templates?.some(t=>t.source==='bundled'&&t.id===row.template?.id)?row.template:undefined,
    retryable:turn?.status==='failed' && turn.stage==='model' && !row.queue.length && !row.replacement,
    context:{used:turn?.estimate??turn?.usage?.input,limit:turn?.inputBudget,usage:turn?.usage,compressed:!!row.summaries?.length,summaries:row.summaries?.length??0}};
}
function references(access:Access,input:Input) {
  const result:Obj[]=[];
  for (const ref of input.references??[]) {
    if (ref.kind==='skill' && access.actions.has('skill.show')) {
      result.push({kind:ref.kind,id:ref.id,name:ref.name,version:ref.version});
    } else if (ref.kind==='file'||ref.kind==='directory') {
      const file=access.files.handle(ref.path,ref.kind);
      if (file) result.push(file);
    }
  }
  return result;
}
function outputs(access:Access,call:ToolCall,files:Map<string,Obj>,links:Map<string,Obj>) {
  const result=call.completion??call.result;
  if (!result?.ok) return;
  if (['web_search','web_read'].includes(call.name)) {
    const value=obj(result.value??result.summary);
    const items=[...array(value.pages),...array(value.results)];
    if (call.name==='web_read' && !items.length) items.push(...[call.input.url,...array(call.input.urls)].map(url=>({url})));
    for (const entry of items) {
      if (links.size>=12) break;
      const {url,title}=obj(entry);
      if (typeof url!=='string' || url.length>4096 || !URL.canParse(url)) continue;
      const parsed=new URL(url);
      if (!['http:','https:'].includes(parsed.protocol)||parsed.username||parsed.password) continue;
      links.set(parsed.href,{url:parsed.href,title:str(title)?.slice(0,240)??parsed.hostname});
    }
  }
  const paths=[result.value,result.summary].map(obj).flatMap(v=>[v.path,v.destination,v.outputPath,...array(v.files).slice(0,30)]);
  for (const view of result.views??[]) if (view.type==='file') paths.push(view.path??view.resource);
  if (['file_write','file_replace','document_save','file_move','file_copy'].includes(call.name)) paths.push(call.input.destination??call.input.path);
  for (const candidate of paths.slice(0,30)) {
    if (files.size>=12) break;
    const file=access.files.handle(str(candidate)??obj(candidate).path);
    if (file) files.set(file.id,{id:file.id,name:file.name,type:file.kind});
  }
}
function messages(access:Access,before:unknown) {
  const {one,s,sessions}=access;
  if (!one) return {messages:[],hasEarlier:false};
  const end=before?one.turns.findIndex(t=>t.id===before):one.turns.length;
  if (end<0) invalid();
  const rows:Obj[][]=[];
  let bytes=0,count=0;
  for (const turn of one.turns.slice(Math.max(0,end-40),end).reverse()) {
    const page:Obj[]=[],files=new Map<string,Obj>(),links=new Map<string,Obj>();
    const add=(role:string,text='',data:Obj={})=>{
      const row:Obj={role,text:text.slice(0,32000),turnId:turn.id,...data};
      page.push(row);
      return row;
    };
    const user=(input:Input)=>{
      const from=sessions.find(t=>t.id===input.source?.sessionId);
      add('user',input.text,{requestId:input.requestId,directive:input.directive,references:references(access,input),
        source:from?{kind:'session',sessionId:from.id,name:from.name}:undefined});
    };
    user(turn.input);
    let reply:Obj|undefined;
    for (const step of turn.steps) {
      if (step.kind==='supplement') { user(step.input); continue }
      if (step.text) reply=add('assistant',step.text);
      for (const call of step.tools) {
        outputs(access,call,files,links);
        const waiting=call.state==='permission' && call.authorization && !call.authorization.decision;
        const question=call.question && !call.question.answers;
        if ((waiting || question) && (!canDecide(access,call)||one.activeTurnId!==turn.id||
          turn.status==='stopping'||one.replacement?.targetTurnId===turn.id)) add('tool',call.name,{state:'pending'});
        else if (waiting) add('approval',call.name,approval(access,turn,call));
        else if (question && call.question) add('question','需要你的选择',{requestId:call.question.id,questions:call.question.questions});
        else if (call.state!=='done') add('tool',call.name,{state:call.state});
      }
    }
    const stream=s.streams?.[one.id];
    if (stream?.turnId===turn.id && stream.text) reply=add('assistant',stream.text,{streaming:true});
    if (turn.interruptedText) reply=add('assistant',turn.interruptedText,{interrupted:true});
    if (files.size||links.size) {
      reply??=add('assistant');
      if (files.size) reply.files=[...files.values()];
      if (links.size) reply.links=[...links.values()];
    }
    if (turn.status==='failed') add('error','本轮执行失败，请检查运行端');
    if (turn.status==='stopped') add('info','已停止');
    bytes+=Buffer.byteLength(JSON.stringify(page));
    count+=page.length;
    if (rows.length && (count>160||bytes>190000)) break;
    rows.unshift(page);
  }
  return {messages:rows.flat(),hasEarlier:end>rows.length};
}
export function template(value:unknown) {
  const {id,name,purpose,variants,entryVersion,source,body,language,version,category,tags}=obj(value);
  return {id,name,purpose,variants:array(variants).map(obj).map(({language,name,fallback})=>({language,name,fallback})),
    entryVersion,source,body,language,version,category,tags};
}
export function state(access:Access,args:Obj) {
  const {s,one,workspace,files,actions,agent}=access;
  const rows=access.sessions.map(row=>rowState(access,row));
  const queue:Obj[]=[],undelivered:Obj[]=[];
  const canQueue=agent && one && sessionPermissionMode(one)!=='full';
  if (canQueue) for (const item of pendingMessages(one)) {
    const target=item.kind==='undelivered'?undelivered:queue;
    target.push({...pendingTarget(item),position:item.position,text:item.input.text,references:references(access,item.input)});
  }
  const providers=actions.has('model.use')?(s.providers??[]).filter(p=>p.id).map(p=>{
    const modelDetails=providerModels(p).map(({id,label,thinking,contextWindow,inputLimit,outputLimit,vision,media})=>
      ({id,label,thinking,contextWindow,inputLimit,outputLimit,vision,media}));
    return {id:p.id,name:p.name,protocol:p.protocol,models:modelDetails.map(m=>m.id),modelDetails};
  }):[];
  return {
    capabilities:{firstSend:actions.has('message.send'),receipt:actions.has('message.receipt'),withdraw:false,
      fileSearch:true,officeProjection:actions.has('preview.page'),actions:[...actions]},
    tree:s.tree,version:s.version,revision:s.revision,cursor:s.cursor,selected:workspace.id,active:rows.some(v=>v.busy),
    providers,model:actions.has('model.use')?selection(s.defaultModel):undefined,
    templates:actions.has('template.show')?(s.templates??[]).filter(t=>t.source==='bundled').map(template):[],
    tools:agent?[...access.tools]:[],workspaces:[{id:workspace.id,name:workspace.name,root:files.root()}],
    sessions:rows,...messages(access,args.beforeTurnId),queue,undelivered,queuePaused:!!one?.queuePaused,
    queueOrder:canQueue?queueOrder(one):undefined,
  };
}
