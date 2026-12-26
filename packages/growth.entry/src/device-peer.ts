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
import { constants, createCipheriv, createDecipheriv, createPublicKey, publicEncrypt, randomBytes } from 'node:crypto';
import { decodeJson, integer, obj, type Obj } from '@mokrew/contracts/json-values';
import type { AccountEvents } from '@mokrew/contracts/account';
import { invalid, required } from './mobile-files.js';

export function token(value:unknown) {
  const t=required(value);
  if (!/^[A-Za-z0-9_-]{43}$/u.test(t)) invalid();
  return t;
}
const read=['state','files.list','preview.open','preview.page'];
const chat=['session.new','message.send','message.receipt','session.stop'];
const agent=['approval.resolve','question.answer','session.permissionMode','message.queue','message.retry',
  'goal.set','goal.edit','goal.pause','goal.resume','goal.clear','model.use','skill.list','skill.show','skill.files',
  'template.show','browser.list','browser.show','browser.observe','browser.act','growth.list','growth.invoke'];
function lease(raw:Obj,host:string) {
  const {publicKey,role,until}=raw;
  if (raw.host!==host || typeof publicKey!=='string'||!/^[A-Za-z0-9_-]{392}$/u.test(publicKey)||
    typeof role!=='string'||!['view','chat','agent'].includes(role)||typeof until!=='number'||
    !integer(until)||until<=Date.now()) invalid();
  const key=createPublicKey({key:Buffer.from(publicKey,'base64url'),type:'spki',format:'der'});
  if (key.asymmetricKeyType!=='rsa'||key.asymmetricKeyDetails?.modulusLength!==2048) invalid();
  return {host,publicKey,key,role,until,name:required(raw.name),epoch:token(raw.epoch),peer:token(raw.peer),ticket:token(raw.ticket)};
}
type Lease=ReturnType<typeof lease>;
function packet(grant:Lease,op:string,args:Obj) {
  const {host,epoch,peer,role,ticket}=grant;
  const id=randomBytes(32).toString('base64url'),secret=randomBytes(32),iv=randomBytes(12);
  const aad=(kind:string)=>Buffer.from(['mokrew-device-1',kind,epoch,peer,id,role].join('|'));
  const wrapped=publicEncrypt({key:grant.key,padding:constants.RSA_PKCS1_OAEP_PADDING,oaepHash:'sha256'},secret);
  const cipher=createCipheriv('aes-256-gcm',secret,iv);
  cipher.setAAD(aad('request'));
  const bytes=Buffer.concat([cipher.update(JSON.stringify({op,args})),cipher.final(),cipher.getAuthTag()]);
  if (bytes.length>300000) invalid();
  const payload=[wrapped,iv,bytes].map(b=>b.toString('base64url')).join('.');
  return {
    request:{host,epoch,id,ticket,payload},
    open(value:unknown) {
      const parts=required(value,17*1024*1024).split('.');
      const [nonce,data]=parts.map(s=>Buffer.from(s,'base64url'));
      if (parts.length!==2 || nonce?.length!==12||!data||data.length<17) invalid();
      const decipher=createDecipheriv('aes-256-gcm',secret,nonce);
      decipher.setAAD(aad('reply'));
      decipher.setAuthTag(data.subarray(-16));
      const reply=decodeJson(Buffer.concat([decipher.update(data.subarray(0,-16)),decipher.final()]).toString('utf8'),obj);
      if (reply.error || !reply.result) invalid();
      return obj(reply.result);
    },
  };
}

/** Keep the private lease inside this signed-in runtime. A UI can name one of its own
 * connections, never a relay ticket, peer role, key, or arbitrary account service route. */
export class DevicePeers {
  private readonly peers=new Map<string,{grant:Lease;controller:AbortController}>();
  constructor(private readonly account:AccountEvents) {}
  close() {
    for (const {controller} of this.peers.values()) controller.abort();
    this.peers.clear();
  }
  private async acquire(host:string,signal:AbortSignal) {
    const owner=this.account.snapshot().profile?.id;
    const data=await this.account.deviceRequest('devices',{action:'connect',host},signal);
    signal.throwIfAborted();
    if (!owner||this.account.snapshot().profile?.id!==owner) invalid();
    return lease(data,host);
  }
  async connect(value:unknown,signal:AbortSignal) {
    const host=token(value);
    for (const [id,row] of this.peers) {
      if (row.grant.host===host||row.grant.until<Date.now()-600000) this.disconnect(id);
    }
    if (this.peers.size>=12) invalid();
    const grant=await this.acquire(host,signal);
    const connection=randomBytes(32).toString('base64url');
    this.peers.set(connection,{grant,controller:new AbortController()});
    return {connection,name:grant.name,role:grant.role};
  }
  disconnect(value:unknown) {
    const id=token(value);
    this.peers.get(id)?.controller.abort();
    this.peers.delete(id);
    return {};
  }
  async call(args:Obj,abort:AbortSignal) {
    const id=token(args.connection),row=this.peers.get(id);
    if (!row) invalid();
    const signal=AbortSignal.any([abort,row.controller.signal]);
    const last=row.grant,op=required(args.op);
    if (!read.includes(op) && !(last.role!=='view' && chat.includes(op)) && !(last.role==='agent' && agent.includes(op))) invalid();
    if (last.until<Date.now()+30000) {
      const renewed=await this.acquire(last.host,signal);
      if (renewed.epoch!==last.epoch||renewed.peer!==last.peer||renewed.role!==last.role||renewed.publicKey!==last.publicKey) {
        this.disconnect(id);
        invalid();
      }
      row.grant=renewed;
    }
    const exchange=packet(row.grant,op,obj(args.args));
    const result=await this.account.deviceRequest('send',exchange.request,signal);
    signal.throwIfAborted();
    return exchange.open(result.payload);
  }
}
