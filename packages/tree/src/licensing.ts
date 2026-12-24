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
import { isList, isObject, stringFields } from '@mokrew/contracts/field-values';
import { existsSync, mkdirSync, readFileSync, rmdirSync } from 'node:fs';
import { join } from 'node:path';
import { atomicWrite } from '@mokrew/storage';
import { installation } from './installation.js';
import { verifyOrder } from './license-grant.js';
import type { LicenseInfo, Order } from './license-grant.js';

const files = new Map([
  ['en','LICENSE'], ['zh-CN','LICENSE.zh-CN'], ['notice','NOTICE'],
  ['components','LICENSES/third-party/components.json'], ['sbom','LICENSES/third-party/sbom.cdx.json'],
  ['third-party','LICENSES/third-party/THIRD-PARTY-NOTICES.txt'], ['source','LICENSES/release.json'],
  ...(['commercial/Commercial-Grants','contributor/MCCALA','notices/Notices','guidance/Guide','guidance/Examples'] as const)
    .flatMap(file => ['en','zh-CN'].map<[string, string]>(lang => [file.slice(file.indexOf('/') + 1)+'-'+lang,
      'LICENSES/'+file+(lang === 'en' ? '' : '.zh-CN')+'.txt'])),
]);
export function licenseText(key: string, release = installation()): string | undefined {
  const path = files.get(key);
  if (path) return readFileSync(release.legalMaterial(path),'utf8');
  return undefined;
}

export function licenseInfo(release = installation()): LicenseInfo {
  const source=licenseText('source',release);
  if(!source)throw new Error('缺少许可信息');
  const data:unknown=JSON.parse(source);
  if(!isObject(data)||typeof data.version!=='string'||typeof data.licenseVersion!=='string'
      ||typeof data.termsId!=='string'||typeof data.repository!=='string'||typeof data.source!=='string'
      ||typeof data.contact!=='string'||(data.status!=='effective'&&data.status!=='review')||!stringFields(data.issuers))
    throw new Error('许可信息无效');
  const {version,licenseVersion,termsId,repository,source:location,contact,status,issuers}=data;
  return {version,licenseVersion,termsId,repository,source:location,contact,status,issuers};
}

type Event = { time:string; operator:string; kind:'internal'|'special' } &
  ({ action:'add'|'remove' } | { action:'replace'; next:string; reason:string });
type Acceptance = { name:string; authority:string; termsId:string; version:string; time:string; action:'accept'; language:string };
type Data = { acceptances:Acceptance[]; orders:Record<string,{document:unknown; events:Event[]}> };
function validLedger(value:unknown):value is Data {
  if(!isObject(value)||!isList(value.acceptances)||!isObject(value.orders))return false;
  for(const entry of value.acceptances){
    if(!isObject(entry)||entry.action!=='accept'||typeof entry.name!=='string'||typeof entry.authority!=='string'
        ||typeof entry.termsId!=='string'||typeof entry.version!=='string'||typeof entry.time!=='string'
        ||typeof entry.language!=='string')return false;
  }
  for(const order of Object.values(value.orders)) {
    if(!isObject(order)||!Object.hasOwn(order,'document')||!isList(order.events))return false;
    for(const event of order.events){
      if(!isObject(event)||typeof event.operator!=='string'||typeof event.time!=='string'
          ||(event.kind!=='internal'&&event.kind!=='special'))return false;
      if(event.action==='replace'){
        if(typeof event.next!=='string'||typeof event.reason!=='string')return false;
      }else if(event.action!=='add'&&event.action!=='remove')return false;
    }
  }
  return true;
}

function loadLedger(file:string):Data {
  if(!existsSync(file))return {acceptances:[],orders:{}};
  const value:unknown=JSON.parse(readFileSync(file,'utf8'));
  if(!validLedger(value))throw new Error('本机许可记录格式无效');
  return value;
}

const stamp = (time: number) => new Date(time + 8 * 3600000).toISOString().slice(0,7);
function seats(events: Event[], kind: Event['kind'], now: number) {
  const active = new Set<string>(), counted = new Set<string>(), replaced = new Set<string>();
  const month = stamp(now);
  for (const entry of events) {
    if (entry.kind !== kind) continue;
    const current = stamp(Date.parse(entry.time)) === month;
    if (current) for (const id of active) counted.add(id);
    if (entry.action === 'add') active.add(entry.operator);
    else {
      active.delete(entry.operator);
      if (entry.action === 'replace') {
        active.add(entry.next);
        if (current) { counted.delete(entry.operator); replaced.add(entry.operator) }
      }
    }
    if (current) for (const id of active) counted.add(id);
  }
  for (const id of active) counted.add(id);
  return { active:[...active], counted:[...counted], replaced:[...replaced] };
}
function field(value:unknown, name:string) {
  if (typeof value !== 'string' || !value.trim() || value.length > 200 || /[\p{Cc}\p{Cf}]/u.test(value)) throw new Error('无效字段 '+name);
  return value.trim();
}
export function quote(receiptsUsdCents:number, seats:number) {
  if (![receiptsUsdCents,seats].every(n => Number.isSafeInteger(n) && n >= 0)) throw new Error('请输入美元美分及实际席位整数');
  const free = receiptsUsdCents <= 50_000_000 ? Math.min(20,seats) : 0;
  return { receiptsUsdCents, seats, free, paid:seats-free, requiresOrder:true };
}

export function licensing(directory:string, info:LicenseInfo, request:Record<string,unknown>, now = Date.now()) {
  const base = join(directory,'data','licenses');
  const file = join(base,'records.json');
  const lock = join(base,'.updating');
  const time = new Date(now).toISOString();
  const action = request.action;
  if (action === 'verify') return verifyOrder(request.document,info,now);
  if (!['status','accept','import','add','replace','remove','check'].includes(String(action))) throw new Error('未知许可操作');
  const write = action !== 'status' && action !== 'check';
  if (write) {
    mkdirSync(base,{recursive:true,mode:0o700});
    mkdirSync(lock,{mode:0o700});
  }
  try {
    const data=loadLedger(file);
    const orders = data.orders;
    function entry(key: string) {
      const record = orders[key];
      if (!Object.hasOwn(orders, key) || !record) throw new Error('无此订单');
      return record;
    }
    function valid(key: string) {
      return verifyOrder(entry(key).document, info, now);
    }
    function report(key:string) {
      try {
        const order = valid(key);
        const events = entry(key).events;
        return { order:key, valid:true, holder:order.holder, deployment:order.deployment, until:order.until,
          internal:order.internal && { seats:order.internal.seats,free:order.internal.free,paid:order.internal.seats-order.internal.free,
            reviewDue:order.internal.reviewMonth < stamp(now), ...seats(events,'internal',now) },
          special:order.special && { ...order.special, ...seats(events,'special',now) } };
      } catch (error) { return { order:key, valid:false, error:error instanceof Error ? error.message : String(error) } }
    }
    if (action === 'accept') {
      if (info.status !== 'effective' || request.termsId !== info.termsId || !['zh-CN','en'].includes(String(request.language)))
        throw new Error('请重新查阅当前版本许可');
      const name = field(request.name,'name');
      const authority = field(request.authority,'authority');
      data.acceptances.push({ name,authority,termsId:info.termsId,version:info.version,language:String(request.language),time,action });
    } else if (action === 'import') {
      const order = verifyOrder(request.document,info,now);
      if (Object.hasOwn(orders,order.order)) throw new Error('订单已存在，续期请签发新的订单号');
      let free = order.internal?.free ?? 0;
      for (const key of Object.keys(orders)) {
        let other: Order;
        try { other = valid(key) } catch { continue }
        if (other.group === order.group) free += other.internal?.free ?? 0;
      }
      if (free > 20) throw new Error('同一控制组的免费额度超过 20 席');
      Object.defineProperty(orders,order.order,{value:{document:request.document,events:[]},enumerable:true});
    } else if (action !== 'status') {
      const key = field(request.order,'order');
      const order = valid(key);
      const kind = request.kind;
      if (kind !== 'internal' && kind !== 'special') throw new Error('请选择 internal 或 special');
      const capacity = kind === 'internal' ? order.internal?.seats : order.special?.operators;
      if (capacity === undefined) throw new Error('订单未覆盖此用途');
      const events = entry(key).events;
      const state = seats(events,kind,now);
      const operator = field(request.operator,'operator');
      const active = state.active.includes(operator);
      if (action === 'check') {
        if (!active || order.deployment !== request.deployment || kind === 'special' &&
          !order.special?.rights.some(right => right === request.right)) throw new Error('未获得相应部署、人员或专项授权');
        return { authorized:true, order:key, kind, until:order.until, scope:kind === 'special' ? order.special?.scope : undefined };
      }
      if (action === 'add') {
        if (active || state.replaced.includes(operator)) throw new Error('重复分配或轮换原人员');
        if (!state.counted.includes(operator) && state.counted.length >= capacity) throw new Error('本月席位已满，真实换人请记录替换原因');
        events.push({ action, time, operator, kind });
      } else if (action === 'remove' || action === 'replace') {
        if (!active) throw new Error('该人员未分配席位');
        if (action === 'remove') events.push({ action,time,operator,kind });
        else {
          const next = field(request.next,'next');
          if (state.counted.includes(next) || state.replaced.includes(next)) throw new Error('不得以原人员轮换共用席位');
          events.push({action,time,operator,kind,next,reason:field(request.reason,'reason')});
        }
      } else throw new Error('未知席位操作');
    }
    if (write) atomicWrite(file,JSON.stringify(data)+'\n');
    return { acceptance:data.acceptances.findLast(a=>a.termsId===info.termsId && a.version===info.version),
      orders:Object.keys(orders).map(report) };
  } finally { if (write) rmdirSync(lock) }
}
