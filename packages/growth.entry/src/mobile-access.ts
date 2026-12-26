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
import { randomBytes } from 'node:crypto';
import { extname, join } from 'node:path';
import { integer, obj } from '@mokrew/contracts/json-values';
import type { Session, Workspace } from '@mokrew/contracts/schema';
import type { FileEnvironment } from '@mokrew/contracts/environment';
import type { Entry } from './index.js';

type Snapshot = ReturnType<Entry['snapshot']>;
type Fields = Record<string,unknown>;
export type AccessFiles = Pick<FileEnvironment,'readFileSync'|'readdirSync'|'realpathSync'|'statSync'>;
export type AccessPort = {
  snapshot(): Snapshot;
  run(op: string, args: Fields, signal: AbortSignal): Promise<unknown>;
  files: AccessFiles;
};
const live = (status?: string) => ['running','waiting','stopping'].includes(status ?? '');
function invalid(): never { throw new Error('本次访问超出授权范围或对象已经变化') }
function required(value: unknown, limit=140) {
  if (typeof value!=='string' || !value.trim() || value.length>limit) invalid();
  return value;
}
function messages(row: Session, snapshot: Snapshot, agent: boolean) {
  const result: Fields[] = [];
  function add(role: string, text?: string, fields: Fields={}) {
    if (text) result.push({role,text:text.slice(0,32000),...fields});
  }
  for (const turn of row.turns.slice(-40)) {
    add('user',turn.input.text);
    for (const step of turn.steps) {
      if (step.kind==='supplement') { add('user',step.input.text); continue }
      add('assistant',step.text);
      for (const tool of step.tools) {
        const auth=tool.authorization;
        if (agent && tool.state==='permission' && auth && !auth.decision) {
          const target=auth.targets.some(t=>t.kind==='file')?'file':auth.targets.some(t=>t.kind==='directory')?'directory':'operation';
          add('approval',tool.name,{turnId:turn.id,callId:tool.id,approvalId:auth.id,target,once:!!auth.once,
            details:JSON.stringify({input:tool.input,targets:auth.targets},null,2)});
        } else if (agent && tool.question && !tool.question.answers && !['stopped','stopping'].includes(turn.status)) {
          add('question','需要你的选择',{turnId:turn.id,requestId:tool.question.id,questions:tool.question.questions});
        } else add('tool',tool.name,{state:tool.state});
      }
    }
    const stream=snapshot.streams[row.id];
    if (stream?.turnId===turn.id) add('assistant',stream.text);
    add('assistant',turn.interruptedText);
    if (turn.status==='failed') add('error','本轮执行失败，请检查运行端');
    if (turn.status==='stopped') add('info','已停止');
  }
  for (const item of row.queue) add('user',item.text);
  return result.slice(-160);
}

/** Object handles belong to one target, workspace, peer and published incarnation. */
export class WorkspaceAccess {
  private readonly handles = new Map<string,string>();
  private readonly paths = new Map<string,string>();
  constructor(private readonly port: AccessPort, private readonly workspace: Workspace, private readonly tree: string) {}
  private issue(path: string) {
    const previous=this.paths.get(path);
    if (previous) return previous;
    if (this.paths.size>=12000) invalid();
    const id=randomBytes(18).toString('base64url');
    this.handles.set(id,path);
    this.paths.set(path,id);
    return id;
  }
  private file(op: string, args: Fields) {
    const path=this.handles.get(required(args.id));
    const fs=this.port.files;
    if (!path || fs.realpathSync(path)!==path) invalid();
    const stat=fs.statSync(path);
    if (op==='files.list') {
      if (!stat.isDirectory()) invalid();
      const offset=integer(args.offset) ?? 0;
      const entries=fs.readdirSync(path,{withFileTypes:true}).filter(f=>!f.name.startsWith('.') && (f.isFile() || f.isDirectory()));
      entries.sort((a,b)=>Number(b.isDirectory())-Number(a.isDirectory()) || a.name.localeCompare(b.name));
      return {items:entries.slice(offset,offset+120).map(f=>({id:this.issue(join(path,f.name)),name:f.name,folder:f.isDirectory()})),
        more:entries.length>offset+120};
    }
    if (!stat.isFile() || stat.size>8*1024*1024) invalid();
    const data=fs.readFileSync(path);
    const ext=extname(path).toLowerCase().slice(1);
    if (['docx','pptx','xlsx','pdf','jpeg','jpg','png','webp','gif'].includes(ext))
      return {type:ext==='jpg'?'jpeg':ext,data:data.toString('base64')};
    if (data.includes(0)) invalid();
    return {type:'text',text:data.subarray(0,320000).toString('utf8')+(data.length>320000?'\n…预览已截断':'')};
  }
  async call(role: string, op: string, args: Fields, signal: AbortSignal): Promise<unknown> {
    const s=this.port.snapshot(), w=this.workspace;
    if (!w.path || !['view','chat','agent'].includes(role) || s.tree!==this.tree ||
      !s.workspaces.some(v=>v.id===w.id && v.path===w.path)) invalid();
    const sessions=s.sessions.filter(v=>!v.archive && !v.goalChecker && v.workspaceId===w.id);
    const one=sessions.find(v=>v.id===args.session);
    const agent=role==='agent';
    if (op==='state') {
      const rows=sessions.map(v=>{
        const turn=v.turns.at(-1);
        return {id:v.id,name:v.name,parentId:v.parentId,workspace:v.workspaceId,mode:v.permissionMode,updated:v.updatedAt,
          turnId:turn?.id,status:turn?.status ?? 'idle',busy:live(turn?.status)||v.queue.length>0};
      });
      return {tree:s.tree,version:s.version,revision:s.revision,selected:w.id,providers:[],active:rows.some(v=>v.busy),
        workspaces:[{id:w.id,name:w.name,root:this.issue(w.path)}],sessions:rows,messages:one?messages(one,s,agent):[]};
    }
    if (op==='files.list' || op==='preview.open') return this.file(op,args);
    if (role==='view') invalid();
    const run=(params: Fields)=>this.port.run(op,params,signal);
    if (op==='session.new' && w.id===args.workspace) {
      const created=obj(await run({workspace:w.id,name:'新会话',permissionMode:agent?'approval':'read-only'}));
      return {id:required(created.id)};
    }
    if (!one || one.permissionMode==='full' || (!agent && one.permissionMode!=='read-only')) invalid();
    if (op==='message.send') {
      const requestId=required(args.requestId);
      const receipt=obj(await run({session:one.id,text:required(args.text,64000),requestId}));
      if (receipt.sessionId!==one.id) invalid();
      return {sessionId:one.id,requestId,state:receipt.state};
    }
    const turnId=required(args.turnId);
    if (op==='session.stop' && one.turns.at(-1)?.id===turnId && live(one.turns.at(-1)?.status))
      await run({session:one.id,turnId});
    else if (agent && op==='approval.resolve' && ['allow','deny'].includes(required(args.decision)))
      await run({sessionId:one.id,turnId,decision:args.decision,target:args.target,scope:'session',
        callId:required(args.callId),approvalId:required(args.approvalId)});
    else if (agent && op==='question.answer') await run({sessionId:one.id,turnId,requestId:required(args.requestId),answers:args.answers});
    else invalid();
    return {};
  }
}
