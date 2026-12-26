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
import { createHash } from 'node:crypto';
import { array, integer, obj, type Obj } from '@mokrew/contracts/json-values';
import { providerModels, sessionPermissionMode, type Session, type Workspace } from '@mokrew/contracts/schema';
import { pendingMessages, pendingTarget, queueOrder } from '@mokrew/contracts/pending';
import { parseAnswers } from '@mokrew/contracts/questions';
import { invalid, required, MobileFiles, type AccessFiles, type ProjectFile } from './mobile-files.js';
import { approval, calls, canDecide, state, template, type Access, type Snapshot } from './mobile-state.js';
import { PeerViews, type ViewPort } from './mobile-views.js';

export type AccessPort = ViewPort & {
  snapshot(): Snapshot;
  run(op:string,args:Obj,signal:AbortSignal):Promise<unknown>;
  files:AccessFiles;
  project?:ProjectFile;
  skillFile?(id:string,path:string):Obj;
};
export type Grants={features:Set<string>;workspaceApproval:boolean;tools:Set<string>};
export const features=['models','skills','templates','browser','growth','scripts'];
const writable=(row:Session|undefined,agent:boolean)=>!!row && (sessionPermissionMode(row)==='read-only' ||
  agent && sessionPermissionMode(row)==='approval');
const language=(value:unknown)=>{
  if (value===undefined) return;
  if (value==='zh' || value==='zh-CN') return 'zh-CN';
  if (value==='en' || value==='en-US') return 'en-US';
  invalid();
};
function choice(ctx:Access,args:Obj) {
  if (!ctx.actions.has('model.use')) invalid();
  const providerId=required(args.providerId??args.provider),modelId=required(args.modelId,300);
  const p=ctx.s.providers.find(p=>p.id===providerId);
  const model=p && providerModels(p).find(m=>m.id===modelId);
  if (!model) invalid();
  const {level,mode,budget}=obj(args.thinking),cap=model.thinking,thinking:Obj={};
  if (level && level!=='default') {
    if (!cap.levels?.includes(required(level))) invalid();
    thinking.level=level;
  }
  if (mode && mode!=='default') {
    if (!cap.modes?.some(v=>v===mode)) invalid();
    thinking.mode=mode;
  }
  if (budget!=null) {
    if (!cap.budget || typeof budget!=='number' || integer(budget)===undefined ||
      budget<(cap.budget.min??0) || budget>(cap.budget.max??Number.MAX_SAFE_INTEGER)) invalid();
    thinking.budget=budget;
  }
  const adjusted=Object.keys(thinking).length>0;
  if (adjusted && cap.adjustable===false) invalid();
  return {providerId,modelId,thinking:adjusted?thinking:undefined};
}
function newTarget(ctx:Access,a:Obj) {
  const permissionMode=a.mode??(ctx.agent?'approval':'read-only');
  if (a.workspace!==ctx.workspace.id || permissionMode!=='read-only' && (!ctx.agent||permissionMode!=='approval')) invalid();
  if (a.template && (!ctx.actions.has('template.show') || !ctx.s.templates.some(t=>t.source==='bundled'&&t.id===a.template &&
    (!a.templateVersion||t.entryVersion===a.templateVersion)))) invalid();
  return {workspace:ctx.workspace.id,permissionMode,language:language(a.promptLanguage),template:a.template||undefined};
}
function receipt(value:unknown,requestId:string,session?:string) {
  const r=obj(value);
  if (r.requestId!==undefined && r.requestId!==requestId || session && r.sessionId!==session) invalid();
  return {requestId,sessionId:required(r.sessionId),turnId:r.turnId,pendingId:r.pendingId,goalId:r.goalId,state:r.state};
}
function skillPath(value:unknown) {
  const path=required(value,600);
  if (path.split('/').some(p=>!p||p.startsWith('.')||/[\\\u0000]/u.test(p))) invalid();
  return path;
}
function skillInfo(value:unknown) {
  const {id,name,description,scope}=obj(value);
  return {id,name,description,scope,readOnly:true};
}

/** Each projection is bound to one publication and peer. Never forward a caller's operation object. */
export class WorkspaceAccess {
  private readonly files:MobileFiles;
  private readonly views:PeerViews;
  private readonly boot:string|undefined;
  private readonly grants:Grants;
  private readonly requests=new Map<string,string>();
  constructor(private readonly port:AccessPort, private readonly workspace:Workspace, private readonly tree:string,grants?:Grants) {
    this.files=new MobileFiles(port.files,workspace.path??'',port.project);
    this.views=new PeerViews(port);
    const snapshot=port.snapshot();
    this.boot=snapshot.cursor?.boot;
    this.grants=grants??{features:new Set<string>(),tools:new Set(snapshot.available?.tools),workspaceApproval:false};
  }
  private context(role:string,args:Obj):Access {
    const s=this.port.snapshot(),w=this.workspace,agent=role==='agent';
    if (!w.path || !['view','chat','agent'].includes(role) || s.tree!==this.tree || s.cursor?.boot!==this.boot ||
      !s.workspaces.some(v=>v.id===w.id && v.path===w.path)) invalid();
    const sessions=s.sessions.filter(v=>!v.archive&&!v.goalChecker&&v.workspaceId===w.id);
    const one=sessions.find(t=>t.id===args.session);
    const actions=new Set(['state','files.list','preview.open']);
    const allow=(...ops:string[])=>ops.forEach(op=>{if (!s.available?.actions || s.available.actions.includes(op)) actions.add(op)});
    if (this.port.project) actions.add('preview.page');
    if (role!=='view') allow('session.new','message.send','message.receipt','session.stop');
    const {features,workspaceApproval}=this.grants;
    if (agent) {
      allow('approval.resolve','question.answer','session.permissionMode','message.queue','message.retry',
        'goal.set','goal.edit','goal.pause','goal.resume','goal.clear');
      if (features.has('models')) allow('model.use');
      if (features.has('skills')) allow('skill.list','skill.show','skill.files');
      if (features.has('templates')) allow('template.show');
      this.views.allow(actions,features);
    }
    const tools=new Set((s.available?.tools??[]).filter(t=>this.grants.tools.has(t) && (t!=='terminal_run'||features.has('scripts'))));
    return {s,one,sessions,workspace:w,files:this.files,agent,actions,tools,workspaceApproval};
  }
  async call(role:string,op:string,args:Obj,signal:AbortSignal):Promise<unknown> {
    signal.throwIfAborted();
    const ctx=this.context(role,args),{one,agent,actions,workspace,files}=ctx;
    if (!actions.has(op)) invalid();
    if (op==='state') return this.views.decorate(state(ctx,args),ctx);
    if (op==='files.list') return files.list(args);
    if (op==='preview.open'||op==='preview.page') return files.preview(op,args,signal);
    if (role==='view'||!agent && (args.delivery && args.delivery!=='queue'||array(args.references).length)) invalid();
    if (args.session!==undefined && !writable(one,agent)) invalid();
    const invoke=async(name:string,params:Obj)=>{
      signal.throwIfAborted();
      const now=this.context(role,args);
      if (!now.actions.has(name) || one && (!writable(now.one,agent)||now.one?.permissionMode!==one.permissionMode)) invalid();
      return this.port.run(name,params,signal);
    };
    const run=(params:Obj)=>invoke(op,params);
    const readSkill=async(value:unknown)=>{
      const id=required(value);
      if (id.includes('/')||id.includes('\\')) invalid();
      const item=obj(await invoke('skill.show',{id}));
      if (item.id!==id||item.scope!=='bundled') invalid();
      return item;
    };
    const references=async()=>{
      if (args.references!==undefined && !Array.isArray(args.references) || array(args.references).length>100) invalid();
      const refs:Obj[]=[];
      for (const ref of array(args.references).map(obj)) {
        if (ref.kind==='skill' && actions.has('skill.show')) {
          const {id,name,version}=await readSkill(ref.id);
          if (!version||version!==ref.version) invalid();
          refs.push({kind:'skill',id,name,version});
        } else refs.push(files.reference(ref.id,ref.kind,workspace.id));
      }
      return refs;
    };
    if (op==='skill.list') return {items:array(await run({})).map(skillInfo).filter(s=>s.scope==='bundled')};
    if (op==='skill.show'||op==='skill.files') {
      const item=await readSkill(args.id);
      if (op==='skill.files') {
        const files=await run({id:item.id,directory:args.directory?skillPath(args.directory):undefined});
        return {items:array(files).map(obj).map(({relativePath,name,kind})=>({relativePath,name,kind}))};
      }
      if (args.path && args.path!=='SKILL.md') {
        if (!this.port.skillFile) invalid();
        return {...skillInfo(item),...this.port.skillFile(required(item.id),skillPath(args.path))};
      }
      return {...skillInfo(item),body:item.body,version:item.version};
    }
    if (op==='template.show') {
      if (!ctx.s.templates.some(t=>t.source==='bundled'&&t.id===args.id)) invalid();
      return template(await run({id:args.id,language:language(args.language)}));
    }
    if (op==='session.new') {
      const created=obj(await run({...newTarget(ctx,args),name:'新会话'}));
      return {id:required(created.id)};
    }
    if (op==='message.receipt'||op==='message.send'||op==='goal.set') {
      const requestId=required(args.requestId),goal=op==='goal.set';
      const query=op==='message.receipt';
      const target=query?{}:one?{session:one.id}:newTarget(ctx,args);
      const delivery=args.delivery??'queue';
      if (delivery!=='queue' && (delivery!=='steer'||goal||!one||!one.activeTurnId||one.activeTurnId!==args.turnId)) invalid();
      const refs=query?[]:await references();
      const text=query?'':goal?required(args.objective,64000):refs.length&&!args.text?'':required(args.text,64000);
      const model=args.model?choice(ctx,obj(args.model)):one?.model;
      const params={...target,text,requestId,references:refs,model,mode:delivery==='queue'?'send':'steer',
        turnId:delivery==='steer'?required(args.turnId):undefined};
      const identity=createHash('sha256').update(JSON.stringify([op,role,params])).digest('hex');
      const previous=this.requests.get(requestId);
      if (previous && !query && previous!==identity) invalid();
      const status=obj(await invoke('message.receipt',{requestId,optional:true}));
      if (status.receipt) {
        const existing=ctx.sessions.find(t=>t.id===status.sessionId);
        if (!previous||!existing||!writable(existing,agent)||one && existing.id!==one.id) invalid();
        return receipt(status.receipt,requestId,existing.id);
      }
      if (query) return {state:'missing'};
      if (this.requests.size>=4096 && !previous) invalid();
      this.requests.set(requestId,identity);
      return receipt(await run(params),requestId,one?.id);
    }
    if (op==='growth.list') return this.views.list();
    if (!one) invalid();
    const session=one.id;
    if (op.startsWith('browser.')||op==='growth.invoke') return this.views.call(op,args,ctx,signal);
    if (op==='model.use') {
      if (args.scope && args.scope!=='session') invalid();
      const {providerId:provider,modelId,thinking}=choice(ctx,args);
      await run({session,scope:'session',provider,modelId,thinking});
    } else if (op==='session.permissionMode') {
      if (args.mode!=='read-only'&&args.mode!=='approval') invalid();
      await run({session,mode:args.mode});
    } else if (op==='session.stop') {
      const turnId=required(args.turnId);
      if (one.activeTurnId!==turnId && one.goal?.checkingTurnId!==turnId) invalid();
      await run({session,turnId});
    } else if (op==='message.retry') {
      const requestId=required(args.requestId);
      const params={session,turnId:required(args.turnId),requestId,model:args.model?choice(ctx,obj(args.model)):one.model};
      const result=receipt(await run(params),requestId,session);
      this.requests.set(requestId,createHash('sha256').update(JSON.stringify([op,role,params])).digest('hex'));
      return result;
    } else if (op.startsWith('goal.')) {
      if (!one.goal||one.goal.id!==args.goalId||args.revision!==undefined&&args.revision!==(one.goal.revision??0)) invalid();
      await run({session,goalId:one.goal.id,...op==='goal.edit'&&{revision:args.revision,text:required(args.objective,64000)}});
    } else if (op==='message.queue') {
      const action=required(args.action);
      if (!['pause','resume','move','clear','remove','edit','steer','recover'].includes(action)) invalid();
      const params:Obj={session,action};
      if (action==='move'||action==='clear') {
        if (args.order!==queueOrder(one)) invalid();
        params.order=args.order;
      }
      if (!['pause','resume','clear'].includes(action)) {
        const target=obj(args.target);
        const item=pendingMessages(one).find(i=>{
          const {id,kind,version,requestId}=pendingTarget(i);
          return id===target.id&&kind===target.kind&&version===target.version&&requestId===target.requestId;
        });
        if (!item) invalid();
        params.target=pendingTarget(item);
        if (action==='move') params.position=integer(args.position)??invalid();
        if (action==='steer') params.turnId=required(args.turnId);
        if (action==='edit') {
          const refs=args.references?await references():undefined;
          if (refs) params.references=refs;
          params.text=(refs??item.input.references).length&&!args.text?'':required(args.text,64000);
        }
      }
      const {requestId,pendingId,paused,removed}=obj(await run(params));
      return {requestId,pendingId,paused,removed};
    } else {
      const turn=one.turns.find(t=>t.id===one.activeTurnId);
      if (!turn||turn.id!==args.turnId||turn.status==='stopping'||turn.id===one.replacement?.targetTurnId) invalid();
      if (op==='approval.resolve') {
        const call=calls(turn).find(t=>t.id===args.callId && t.state==='permission' && t.authorization &&
          !t.authorization.decision && t.authorization.id===args.approvalId);
        if (!call || !canDecide(ctx,call)||args.decision!=='allow'&&args.decision!=='deny') invalid();
        const card=approval(ctx,turn,call);
        const params:Obj={sessionId:session,turnId:turn.id,callId:call.id,approvalId:card.approvalId,decision:args.decision};
        if (args.decision==='allow') {
          if (card.once) {
            if (args.scope && args.scope!=='once') invalid();
          } else {
            if (!card.scopes.includes(required(args.scope))||!card.ranges.includes(required(args.target))) invalid();
            Object.assign(params,{scope:args.scope,target:args.target});
          }
        }
        await run(params);
      } else if (op==='question.answer') {
        const call=calls(turn).find(t=>t.question && t.question.id===args.requestId && !t.question.answers);
        if (!call?.question||!canDecide(ctx,call)) invalid();
        await run({sessionId:session,turnId:turn.id,requestId:call.question.id,answers:parseAnswers(call.question.questions,args.answers)});
      } else invalid();
    }
    return {};
  }
}
