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
import type { Workbench } from './web.js';

type Fields=Record<string,unknown>;
export function createDevicePanel(app: Workbench, body: HTMLElement, signal: AbortSignal) {
  const t=(cn: string,en: string)=>app.language==='zh-CN'?cn:en;
  const roles=[
    ['view',t('阅读','Read')],
    ['chat',t('只读会话','Read-only sessions')],
    ['agent',t('Agent 与审批','Agent and approvals')],
  ] satisfies [string,string][];
  const section=element('section','device-sharing');
  const heading=element('div','runtime-actions');
  const panel=element('div'), feedback=element('p','muted'), code=element('div','runtime-actions');
  const refresh=button(t('刷新','Refresh'),()=>void update(), 'refresh-cw','text-button');
  heading.append(element('strong','',t('我的设备与共享','My devices and sharing')),refresh);
  feedback.setAttribute('role','status');
  section.append(heading,panel,code,feedback);
  body.append(section);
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
      workspace.setAttribute('aria-label',t('共享工作区','Shared workspace'));
      mode.setAttribute('aria-label',t('最高权限','Maximum access'));
      for (const w of scopes) workspace.append(option(String(w.id),String(w.name)));
      for (const [id,label] of roles) mode.append(option(id,label));
      if (selected && scopes.some(w=>w.id===selected)) workspace.value=selected;
      mode.value=maximum;
      workspace.onchange=()=>{selected=workspace.value};
      mode.onchange=()=>{maximum=mode.value};
      const start=button(t('允许其他设备连接','Allow connections'),()=>{
        void update({action:'publish',workspace:workspace.value,mode:mode.value});
      },undefined,'primary-button');
      start.disabled=!workspace.value;
      row(t('此电脑','This computer')).append(workspace,mode,start);
      panel.append(element('p','muted',t('开启后，同账号设备可访问所选工作区。Agent 档允许手机提交任务和批准工具。其他账号需要逐台确认。',
        'Devices signed into this account can access the selected workspace. Agent access includes tool approvals. Review other accounts individually.')));
    } else {
      const state=data.connected?t('已开启','Sharing'):t('离线','Offline');
      const active=roles.find(pair=>pair[0]===self.mode)?.[1]??'';
      const controls=row([state,scopes.find(w=>w.id===data.workspace)?.name,active].filter(Boolean).join(' · '));
      if (data.connected) controls.append(button(t('邀请其他账号','Invite another account'),()=>void update({action:'invite',epoch}),undefined,'flat-button'));
      controls.append(button(t('关闭共享','Stop sharing'),()=>void update({action:'close',epoch}),undefined,'flat-button'));
      for (const guest of array(data.visitors).map(obj)) {
        const role=guest.role;
        const label=role==='pending'?t('待确认','Pending'):role==='blocked'?t('已撤销','Revoked'):roles.find(r=>r[0]===role)?.[1];
        const controls=row([guest.name,guest.own?t('同账号','My account'):guest.account,label].join(' · '));
        const change=(value: string)=>void update({action:'decide',epoch,peer:guest.id,role:value});
        for (const [id,name] of roles.slice(0,roles.findIndex(r=>r[0]===self.mode)+1)) {
          if (id!==role && (guest.own || id!=='agent')) controls.append(button(name,()=>change(id),undefined,'flat-button'));
        }
        if (role!=='blocked') controls.append(button(role==='pending'?t('拒绝','Deny'):t('撤销','Revoke'),()=>change('blocked'),undefined,'flat-button'));
      }
    }
    for (const d of array(data.devices).map(obj)) {
      row([d.name,d.platform].join(' · ')).append(element('span','muted',!d.open?t('未共享','Private'):d.online?t('在线','Online'):t('离线','Offline')));
    }
  }
  async function update(args?: Fields) {
    if (busy || signal.aborted) return;
    busy=true;
    try {
      if (args) {
        const result=await call(args);
        if (args.action==='invite' && typeof result.code==='string') {
          const value='mokrew-account:1:'+result.code;
          const field=element('input');
          field.readOnly=true;field.value=value;
          field.setAttribute('aria-label',t('五分钟内有效的一次性邀请','Single-use invitation, valid for five minutes'));
          const copy=button(t('复制邀请','Copy invitation'),()=>app.act(()=>navigator.clipboard.writeText(value)),'copy','text-button');
          code.replaceChildren(field,copy,element('span','muted',t('5 分钟内有效，领取后请核对账号','Expires in 5 minutes. Check the requesting account.')));
        }
      }
      const data=await call({action:'list'});
      const stamp=JSON.stringify(data);
      if (stamp!==latest || args) { draw(data);latest=stamp }
      feedback.textContent='';
    } catch {
      if (!args) {latest='';panel.replaceChildren();code.replaceChildren()}
      feedback.textContent=t('请确认本机账号已登录，设备服务可用，然后刷新。','Check your local sign-in and device service, then refresh.');
    } finally { busy=false }
  }
  void update();
  const timer=window.setInterval(()=>{if (!document.hidden && !section.contains(document.activeElement)) void update()},12000);
  signal.addEventListener('abort',()=>window.clearInterval(timer),{once:true});
}
