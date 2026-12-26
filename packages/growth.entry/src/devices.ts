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
import { constants, createCipheriv, createDecipheriv, generateKeyPair, privateDecrypt, randomBytes } from 'node:crypto';
import type { KeyObject } from 'node:crypto';
import { promisify } from 'node:util';
import { setTimeout as delay } from 'node:timers/promises';
import { decodeJson, obj, str } from '@mokrew/contracts/json-values';
import type { AccountEvents } from '@mokrew/contracts/account';
import { WorkspaceAccess } from './mobile-access.js';
import type { AccessPort } from './mobile-access.js';

type Fields = Record<string,unknown>;
type Publication = {
  workspace: string;
  epoch: string;
  key: KeyObject;
  controller: AbortController;
  peers: Map<string, WorkspaceAccess>;
  recent: Map<string,number>;
  tree: string;
  root: string;
  lastPoll: number;
};
function text(value: unknown) {
  const t=str(value);
  if (!t) throw new Error('设备请求无效');
  return t;
}
function token(value: unknown) {
  const t=text(value);
  if (!/^[A-Za-z0-9_-]{43}$/.test(t)) throw new Error('设备身份无效');
  return t;
}

// One fresh AES key per exchange, wrapped with the current publication's RSA public key.
// Both directions bind the authenticated role, device, publication and request ID.
function openPacket(packet: Fields, privateKey: KeyObject) {
  const pieces=text(packet.payload).split('.');
  const [wrapped,iv,ciphertext]=pieces.map(part=>Buffer.from(part,'base64url'));
  if (pieces.length!==3 || wrapped?.length!==256 || iv?.length!==12 || !ciphertext || ciphertext.length<17) throw new Error('无效消息');
  const key=privateDecrypt({key:privateKey,padding:constants.RSA_PKCS1_OAEP_PADDING,oaepHash:'sha256'},wrapped);
  const aad=(kind: string)=>Buffer.from(['mokrew-device-1',kind,packet.epoch,packet.peer,packet.id,packet.role].join('|'));
  const decipher=createDecipheriv('aes-256-gcm',key,iv);
  decipher.setAAD(aad('request'));
  decipher.setAuthTag(ciphertext.subarray(-16));
  const raw=Buffer.concat([decipher.update(ciphertext.subarray(0,-16)),decipher.final()]);
  const request=decodeJson(raw.toString('utf8'),obj);
  return {
    request,
    seal(body: Fields) {
      const nonce=randomBytes(12);
      const cipher=createCipheriv('aes-256-gcm',key,nonce);
      cipher.setAAD(aad('reply'));
      const bytes=Buffer.concat([cipher.update(JSON.stringify(body)),cipher.final(),cipher.getAuthTag()]);
      return nonce.toString('base64url')+'.'+bytes.toString('base64url');
    },
  };
}

export class DeviceHost {
  private readonly unsubscribe: () => void;
  private readonly lifetime=new AbortController();
  private publication: Publication | undefined;
  private registered: string | undefined;
  private opening=false;
  constructor(private readonly account: AccountEvents, private readonly port: AccessPort) {
    const changed=()=>{
      const auth=account.snapshot();
      if (auth.state!=='signed-in' || auth.profile?.id!==this.registered) {
        this.stop();
        this.registered=undefined;
      }
      if (auth.state==='signed-in' && !this.registered) void this.register(this.lifetime.signal).catch(()=>{});
    };
    this.unsubscribe=account.subscribe(changed);
    changed();
  }
  private async register(signal: AbortSignal) {
    const auth=this.account.snapshot();
    if (auth.state!=='signed-in' || !auth.profile) throw new Error('请先登录墨伴账号');
    if (this.registered===auth.profile.id) return;
    const platform=process.platform==='darwin'?'macos':process.platform==='win32'?'windows':'linux';
    const name={macos:'Mac',windows:'Windows',linux:'Linux'}[platform];
    await this.account.deviceRequest('devices',{action:'register',name:'Mokrew · '+name,platform},signal);
    if (this.account.snapshot().profile?.id!==auth.profile.id) throw new Error('账号已切换');
    this.registered=auth.profile.id;
  }
  private stop() {
    this.publication?.controller.abort();
    this.publication=undefined;
  }
  close() {
    this.unsubscribe();
    this.lifetime.abort();
    this.stop();
  }
  async manage(args: Fields, signal: AbortSignal) {
    await this.register(signal);
    const send=(data: Fields)=>this.account.deviceRequest('devices',data,signal);
    const active=this.publication;
    switch (args.action) {
      case 'list': {
        const state=await send({action:'list'});
        const scopes=this.port.snapshot().workspaces.filter(w=>w.path).map(({id,name})=>({id,name}));
        return {...state,scopes,workspace:active?.workspace ?? '',connected:!!active && Date.now()-active.lastPoll<30000};
      }
      case 'publish': {
        if (this.opening || active) throw new Error('请先关闭共享再调整范围');
        const snapshot=this.port.snapshot(), workspace=snapshot.workspaces.find(w=>w.id===args.workspace);
        if (!workspace?.path || !['view','chat','agent'].includes(text(args.mode))) throw new Error('请选择本机工作区和权限');
        const owner=this.registered;
        this.opening=true;
        try {
          const pair=await promisify(generateKeyPair)('rsa',{modulusLength:2048});
          signal.throwIfAborted();
          if (owner!==this.registered || this.lifetime.signal.aborted) throw new Error('登录已变化');
          const publicKey=pair.publicKey.export({format:'der',type:'spki'}).toString('base64url');
          const data=await send({action:'publish',publicKey,mode:args.mode});
          const publication: Publication={workspace:workspace.id,epoch:token(data.epoch),key:pair.privateKey,
            tree:snapshot.tree,root:workspace.path,controller:new AbortController(),peers:new Map<string, WorkspaceAccess>(),recent:new Map<string, number>(),lastPoll:Date.now()};
          this.publication=publication;
          void this.listen(publication);
          return {epoch:publication.epoch};
        } finally { this.opening=false }
      }
      case 'close': {
        const epoch=token(args.epoch);
        if (active && active.epoch!==epoch) throw new Error('运行端已变化');
        this.stop();
        return send({action:'close',epoch});
      }
      case 'invite':
      case 'decide': {
        if (!active || active.epoch!==args.epoch) throw new Error('请重新开启共享');
        const result=await send({action:args.action,epoch:active.epoch,peer:args.peer,role:args.role});
        if (args.action==='decide') active.peers.delete(text(args.peer));
        return result;
      }
      default: throw new Error('设备管理操作无效');
    }
  }
  private async listen(p: Publication) {
    const signal=p.controller.signal;
    while (!signal.aborted) {
      try {
        const packet=await this.account.deviceRequest('poll',{epoch:p.epoch},signal);
        p.lastPoll=Date.now();
        if (packet.id) await this.process(p,packet);
      } catch (e) {
        if (signal.aborted) break;
        if (e instanceof Error && ['device_changed','invalid_token','not_registered','signed_out'].includes(e.message)) {
          if (p===this.publication) this.stop();
          break;
        }
        await delay(1500,undefined,{signal,ref:false}).catch(()=>{});
      }
    }
  }
  private async process(p: Publication, packet: Fields) {
    const signal=p.controller.signal, id=token(packet.id),peer=token(packet.peer),role=text(packet.role);
    if (packet.epoch!==p.epoch || p!==this.publication || p.recent.has(id)) return;
    for (const [key,expiry] of p.recent) if (expiry<=Date.now()) p.recent.delete(key);
    if (p.recent.size>2000) return;
    p.recent.set(id,Date.now()+180000);
    const {request,seal}=openPacket(packet,p.key);
    const auth=await this.account.deviceRequest('devices',{action:'check',epoch:p.epoch,peer,role,proof:packet.proof},signal);
    if (auth.role!==role || role==='agent' && auth.own!==true || p!==this.publication) return;
    let body: Fields;
    try {
      const workspace=this.port.snapshot().workspaces.find(w=>w.id===p.workspace && w.path===p.root);
      if (!workspace) throw new Error('工作区已变化');
      let access=p.peers.get(peer);
      if (!access) {
        if (p.peers.size>=64) throw new Error('连接数量过多');
        access=new WorkspaceAccess(this.port,workspace,p.tree);
        p.peers.set(peer,access);
      }
      const result=await access.call(role,text(request.op),obj(request.args),signal);
      body={result};
    } catch { body={error:'操作被拒绝，请核对工作区、会话权限和当前任务状态'} }
    signal.throwIfAborted();
    await this.account.deviceRequest('reply',{id,epoch:p.epoch,peer,payload:seal(body)},signal);
  }
}
