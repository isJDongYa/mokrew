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
import { randomUUID } from 'node:crypto';
import { array, obj, str, type Obj } from '@mokrew/contracts/json-values';
import { sessionPermissionMode } from '@mokrew/contracts/schema';
import { invalid, required } from './mobile-files.js';
import type { Access } from './mobile-state.js';

type Export={growth:string;operation:string;capability:string};
export type ViewPort={
  observePage?(session:string,id:string,action:Obj,signal:AbortSignal):Promise<Obj>;
  peerExports?():Export[];
  readExport?(capability:string,input:unknown,signal:AbortSignal):Promise<unknown>;
};
function publicUrl(value:unknown) {
  if (typeof value!=='string' || !URL.canParse(value)) return;
  const url=new URL(value);
  if (['http:','https:'].includes(url.protocol)&& !url.username && !url.password) return url.href;
  return;
}
function pages(ctx:Access) {
  return (ctx.s.browser??[]).filter(p=>p.backend==='embedded' && p.sessionId===ctx.one?.id && publicUrl(p.url))
    .map(({id,title,url})=>({id,title,url,interactive:true}));
}
type Observation={session:string;viewId:string;token:string;url:string;controls:Obj[]};
export class PeerViews {
  private readonly observations=new Map<string,Observation>();
  private readonly exports:Export[];
  constructor(private readonly port:ViewPort) {
    this.exports=port.peerExports?.()??[];
  }
  allow(actions:Set<string>,features:Set<string>) {
    if (features.has('browser')&&this.port.observePage) {
      for (const action of ['browser.list','browser.show','browser.observe','browser.act']) actions.add(action);
    }
    if (features.has('growth')&&this.port.peerExports&&this.port.readExport) {
      actions.add('growth.list');
      actions.add('growth.invoke');
    }
  }
  private current() {
    const live=new Set(this.port.peerExports?.().map(x=>x.capability));
    return this.exports.filter(x=>live.has(x.capability));
  }
  list() {
    const current=this.current();
    const packages=[...new Set(current.map(x=>x.growth))].map(id=>({id,name:id,
      tools:current.filter(x=>x.growth===id).map(x=>x.operation)}));
    return {packages};
  }
  decorate(state:Obj,ctx:Access) {
    const current=array(state.sessions).map(obj).find(t=>t.id===ctx.one?.id);
    if (current && current.mode!=='full' && ctx.actions.has('browser.list')) current.browser=pages(ctx);
    if (ctx.actions.has('growth.list')) state.growth=this.list().packages;
    return state;
  }
  async call(op:string,args:Obj,ctx:Access,signal:AbortSignal) {
    if (!ctx.one||sessionPermissionMode(ctx.one)==='full') invalid();
    const session=ctx.one.id;
    if (op==='growth.invoke') {
      const item=this.current().find(x=>x.growth===args.id&&x.operation===args.tool);
      if (!item || !this.port.readExport || Buffer.byteLength(JSON.stringify(args.input??{}))>32000) invalid();
      const value=await this.port.readExport(item.capability,args.input??{},signal);
      const text=(str(value)??str(obj(value).text)??JSON.stringify(value??null)).slice(0,64000);
      return {id:item.growth,tool:item.operation,text};
    }
    const items=pages(ctx);
    if (op==='browser.list') return {items};
    const id=required(args.id),page=items.find(p=>p.id===id);
    if (!page||!this.port.observePage) invalid();
    if (op==='browser.show') {
      const snapshot=await this.port.observePage(session,id,{action:'snapshot'},signal);
      const url=publicUrl(snapshot.url),data=required(snapshot.data,8*1024*1024);
      if (!url||!data.startsWith('iVBOR')) invalid();
      return {id,url,title:snapshot.title,data};
    }
    const action:Obj={};
    if (op==='browser.act') {
      const previous=this.observations.get(id);
      if (!previous||previous.viewId!==args.viewId||previous.session!==session||previous.url!==page.url) invalid();
      action.token=previous.token;
      action.action=args.action;
      if (args.action==='scroll') {
        if (typeof args.delta!=='number'||!Number.isFinite(args.delta)||Math.abs(args.delta)>5000) invalid();
        action.delta=args.delta;
      } else if (args.action==='click'||args.action==='type') {
        const control=previous.controls.find(c=>c.selector===args.selector);
        if (!control||args.action==='type'&&!control.editable) invalid();
        action.selector=required(control.selector);
        if (args.action==='type') action.text=required(args.text,4000);
      } else invalid();
      this.observations.delete(id);
    }
    const raw=await this.port.observePage(session,id,action,signal);
    const url=publicUrl(raw.url),viewId=randomUUID();
    if (!url) invalid();
    const controls=array(raw.controls).map(obj).slice(0,120).map(({label,selector,editable})=>({label,selector,editable}));
    this.observations.set(id,{session,viewId,token:required(raw.token),url,controls});
    return {id,viewId,url,title:raw.title,text:raw.text,width:raw.width,height:raw.height,controls};
  }
}
