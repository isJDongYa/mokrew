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
import { array, obj, str } from '@mokrew/contracts/json-values';
import { button, element } from '@mokrew/workbench/ui/elements';
import { remoteWorkspace } from './device-workspace.js';
import type { Label } from '@mokrew/workbench/workbench-ui';
import type { Workbench } from './web.js';

type Fields=Record<string,unknown>;
export function createDevicePanel(app: Workbench, body: HTMLElement, signal: AbortSignal) {

  const roles=[
    ['view',app.tr('deviceRead')],
    ['chat',app.tr('deviceChat')],
    ['agent',app.tr('deviceAgent')],
  ] satisfies [string,string][];
  const section=element('section','device-sharing');
  const heading=element('div','runtime-actions');
  const panel=element('div'), feedback=element('p','muted'), code=element('div','runtime-actions');
  const refresh=button(app.tr('deviceRefresh'),()=>void update(), 'refresh-cw','text-button');
  heading.append(element('strong','',app.tr('deviceTitle')),refresh);
  feedback.setAttribute('role','status');
  section.append(heading,panel,code,feedback);
  const join=element('div','runtime-actions'),invitation=element('input'),request=element('p','muted');
  invitation.placeholder=app.tr('deviceInvitation');
  invitation.setAttribute('aria-label',invitation.placeholder);
  join.append(invitation,button(app.tr('deviceClaim'),()=>void update({action:'claim',invitation:invitation.value}),undefined,'flat-button'));
  section.append(join,request);
  body.append(section);
  const peer=remoteWorkspace(app,section,signal);
  const checked=new Set<string>();
  const features:[string,Label][]=[['models','model'],['templates','template'],['skills','skills'],['browser','deviceBrowser'],
    ['growth','deviceGrowth'],['scripts','deviceScripts'],['workspaceApproval','deviceWorkspaceApproval']];
  let busy=false, current='', latest='', selected='', maximum='view';
  const call=(args: Fields)=>app.api('account.devices',args,signal,false,true).then(obj);
  function option(value: string,name: string) {
    const node=element('option','',name);
    node.value=value;
    return node;
  }
  function row(label: string) {
    const line=element('div','setting-row'),actions=element('div','runtime-actions');
    line.append(element('span','',label),actions);
    panel.append(line);
    return actions;
  }
  function draw(data: Fields) {
    const self=obj(data.self), epoch=str(self.epoch)??'';
    if (current!==epoch) { current=epoch;code.replaceChildren() }
    const scopes=array(data.scopes).map(obj);
    panel.replaceChildren();
    if (!epoch) {
      const workspace=element('select'), mode=element('select');
      workspace.setAttribute('aria-label',app.tr('deviceWorkspace'));
      mode.setAttribute('aria-label',app.tr('deviceMaximum'));
      for (const w of scopes) workspace.append(option(String(w.id),String(w.name)));
      for (const [id,label] of roles) mode.append(option(id,label));
      if (selected && scopes.some(w=>w.id===selected)) workspace.value=selected;
      mode.value=maximum;
      workspace.onchange=()=>{selected=workspace.value};
      const grants=element('div','runtime-actions device-grants');
      const configure=()=>{maximum=mode.value;grants.hidden=maximum!=='agent'};
      for (const [value,label] of features) {
        const check=element('input'),line=element('label');
        check.type='checkbox';
        check.checked=checked.has(value);
        check.onchange=()=>check.checked?checked.add(value):checked.delete(value);
        line.append(check,app.tr(label));
        grants.append(line);
      }
      mode.onchange=configure;
      configure();
      const start=button(app.tr('devicePublish'),()=>{
        void update({action:'publish',workspace:workspace.value,mode:mode.value,features:[...checked],workspaceApproval:checked.has('workspaceApproval')});
      },undefined,'primary-button');
      start.disabled=!workspace.value;
      row(app.tr('deviceLocal')).append(workspace,mode,start);
      panel.append(grants,element('p','muted',app.tr('deviceHint')));
    } else {
      const state=data.connected?app.tr('deviceSharing'):app.tr('deviceOffline');
      const active=roles.find(pair=>pair[0]===self.mode)?.[1]??'';
      const grants=features.filter(([f])=>array(data.features).includes(f)||f==='workspaceApproval'&&data.workspaceApproval);
      if (grants.length) panel.append(element('p','muted',grants.map(([,label])=>app.tr(label)).join(' · ')));
      const controls=row([state,scopes.find(w=>w.id===data.workspace)?.name,active].filter(Boolean).join(' · '));
      if (data.connected) controls.append(button(app.tr('deviceInvite'),()=>void update({action:'invite',epoch}),undefined,'flat-button'));
      controls.append(button(app.tr('deviceClose'),()=>void update({action:'close',epoch}),undefined,'flat-button'));
      for (const guest of array(data.visitors).map(obj)) {
        const role=guest.role;
        const label=role==='pending'?app.tr('devicePending'):role==='blocked'?app.tr('deviceRevoked'):roles.find(r=>r[0]===role)?.[1];
        const controls=row([guest.name,guest.own?app.tr('deviceOwn'):guest.account,label].join(' · '));
        const change=(value: string)=>void update({action:'decide',epoch,peer:guest.id,role:value});
        for (const [id,name] of roles.slice(0,roles.findIndex(r=>r[0]===self.mode)+1)) {
          if (id!==role && (guest.own || id!=='agent')) controls.append(button(name,()=>change(id),undefined,'flat-button'));
        }
        if (role!=='blocked') controls.append(button(role==='pending'?app.tr('deviceDeny'):app.tr('deviceRevoke'),()=>change('blocked'),undefined,'flat-button'));
      }
    }
    for (const d of array(data.devices).map(obj)) {
      const buttons=row([d.name,d.platform].join(' · '));
      buttons.append(element('span','muted',!d.open?app.tr('devicePrivate'):d.online?app.tr('deviceOnline'):app.tr('deviceOffline')));
      if (d.open && d.online && d.role!=='off') buttons.append(button(app.tr('connect'),()=>peer.connect(d),undefined,'primary-button'));
      if (!d.own) buttons.append(button(app.tr('deviceForget'),()=>{ peer.close();void update({action:'forget',host:d.id}) },undefined,'flat-button'));
    }
  }
  async function update(args?: Fields) {
    if (busy || signal.aborted) return;
    busy=true;
    try {
      if (args) {
        const result=await call(args);
        if (args.action==='claim') { invitation.value='';request.textContent=app.tr('deviceRequested') }
        if (args.action==='invite' && typeof result.code==='string') {
          const value='mokrew-account:1:'+result.code;
          const field=element('input');
          field.readOnly=true;field.value=value;
          field.setAttribute('aria-label',app.tr('deviceCode'));
          const copy=button(app.tr('deviceCopyCode'),()=>app.act(()=>navigator.clipboard.writeText(value)),'copy','text-button');
          code.replaceChildren(field,copy,element('span','muted',app.tr('deviceExpires')));
        }
      }
      const data=await call({action:'list'});
      const stamp=JSON.stringify(data);
      if (stamp!==latest || args) { draw(data);latest=stamp }
      feedback.textContent='';
    } catch {
      if (!args) {latest='';panel.replaceChildren();code.replaceChildren()}
      feedback.textContent=app.tr('deviceUnavailable');
    } finally { busy=false }
  }
  void update();
  const timer=window.setInterval(()=>{if (!document.hidden && !section.contains(document.activeElement)) void update()},12000);
  signal.addEventListener('abort',()=>window.clearInterval(timer),{once:true});
}
