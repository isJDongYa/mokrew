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
import { itemAt, finite, isList, isObject, strings } from '@mokrew/contracts/field-values';
import { button, element, input, textButton } from '@mokrew/workbench/ui/elements';
import type { Workbench } from './web.js';
import type { Panel } from './panels.js';

type Seats = { active:string[]; counted:string[]; seats?:number; operators?:number; free?:number; reviewDue?:boolean; scope?:string; rights?:string[] };
interface Report {
  acceptance?: {name:string; time:string};
  orders: { order:string; holder?:string; until?:string; deployment?:string; error?:string; internal?:Seats; special?:Seats }[];
}

function isSeats(value:unknown):value is Seats {
  if(!isObject(value)||!strings(value.active)||!strings(value.counted))return false;
  return ['seats','operators','free'].every(key=>value[key]===undefined||finite(value[key]))
    && (value.scope===undefined||typeof value.scope==='string') && (value.rights===undefined||strings(value.rights))
    && (value.reviewDue===undefined||typeof value.reviewDue==='boolean');
}

function isReport(value:unknown):value is Report {
  if(!isObject(value)||!isList(value.orders))return false;
  const {acceptance}=value;
  if(acceptance!==undefined&&(!isObject(acceptance)||typeof acceptance.name!=='string'||typeof acceptance.time!=='string'))return false;
  for(const order of value.orders){
    if(!isObject(order)||typeof order.order!=='string'
      ||['holder','until','deployment','error'].some(key=>order[key]!==undefined&&typeof order[key]!=='string')
      ||order.internal!==undefined&&!isSeats(order.internal)||order.special!==undefined&&!isSeats(order.special))return false;
    if(!order.error&&(!order.holder||!order.until||!order.deployment))return false;
  }
  return true;
}

function isInstalled(value:unknown):value is {id:string;version:string;evidence:string}{
  return isObject(value)&&typeof value.id==='string'&&typeof value.version==='string'&&typeof value.evidence==='string';
}

export function createLicensePanel(app:Workbench, body:HTMLElement):Panel {
  const t = (zh:string,en:string) => app.language === 'en' ? en : zh;
  const controller = new AbortController();
  const {signal} = controller;
  const root = element('div','mokrew-legal');
  const identity = element('div','legal-identity');
  const toolbar = element('div','legal-toolbar');
  const documents = element('select');
  const language = element('select');
  documents.setAttribute('aria-label', t('文档','Document'));
  language.setAttribute('aria-label', t('文本语言','Document language'));
  for (const [id,label] of [
    ['license','Mokrew License'], ['notice',t('版权及来源','Copyright and origin')],
    ['Commercial-Grants',t('商业授权及订单','Commercial grants and orders')], ['MCCALA','MCCALA'],
    ['Notices',t('声明模板','Notice templates')], ['Guide',t('适用说明','Guide')],
    ['Examples',t('适用案例','Examples')], ['third-party',t('第三方声明','Third-party notices')],
    ['components',t('组件及对应源码','Components and sources')], ['sbom','CycloneDX SBOM'],
    ['growth-notices',t('已安装的 Growth','Installed Growth packages')],
    ['source',t('发行清单','Release manifest')],
  ] as const) documents.add(new Option(label,id));
  language.add(new Option('中文','zh-CN'));
  language.add(new Option('English','en'));
  language.value = app.language === 'en' ? 'en' : 'zh-CN';
  const reader = element('pre','legal-text');
  reader.tabIndex = 0;
  const feedback = element('div','legal-feedback');
  feedback.setAttribute('role','status');
  const controls = element('section','legal-controls');
  const record = element('section','legal-controls');
  const fail = (error:unknown) => { if (!signal.aborted) feedback.textContent = String(error) };
  body.append(root);
  root.append(identity,toolbar,reader,feedback,record,controls);
  let serial = 0;
  let termsId = '';
  let busy = false;
  const save = element('a','legal-link',t('下载','Download'));
  const filter = input(t('查找组件或作者','Find a component or author'),'','search');
  filter.placeholder = t('查找组件或作者','Find a component or author');
  const installed = element('select');
  installed.setAttribute('aria-label',t('已安装的版本','Installed version'));
  filter.hidden = installed.hidden = true;
  toolbar.append(documents,language,installed,filter,save);
  let blocks:string[] = [];
  const separator = '\n\n--------------------\n\n';
  function find() {
    const term = filter.value.trim().toLowerCase();
    const matches = term ? blocks.filter(block=>block.toLowerCase().includes(term)) : blocks;
    reader.textContent = matches.length ? matches.join(separator) : t('没有匹配的组件','No matching components');
    reader.scrollTop = 0;
  }
  filter.oninput = find;
  installed.onchange = () => { void render(true).catch(fail) };
  async function read(key:string) {
    const response = await fetch('/license/'+key,{signal,credentials:'omit'});
    if (!response.ok) throw new Error(t('文档无法读取','Cannot read document'));
    return response.text();
  }
  async function render(reuse = false) {
    const id = ++serial;
    const name = documents.value;
    const growth = name === 'growth-notices';
    language.disabled = ['source','notice','third-party','components','sbom','growth-notices'].includes(name);
    filter.value = '';
    blocks = [];
    installed.hidden = filter.hidden = true;
    const key = name === 'license' ? language.value : language.disabled ? name : name+'-'+language.value;
    reader.textContent = '';
    save.hidden = true;
    record.hidden = true;
    if (growth && !reuse) {
      const choices:unknown = await app.licenseAction({action:name},signal);
      if(!isList(choices)||!choices.every(isInstalled))throw new Error(t('组件清单无效','Invalid component list'));
      if (id !== serial || signal.aborted) return;
      installed.replaceChildren(...choices.map(c=>new Option(c.id+' '+c.version+' · '+c.evidence.slice(0,8),c.evidence)));
      if (!choices.length) {
        reader.textContent = t('没有额外安装的 Growth','No additional Growth packages installed');
        return;
      }
    }
    let text:string;
    if(growth){
      const notice:unknown=await app.licenseAction({action:name,evidence:installed.value},signal);
      if(!isObject(notice)||typeof notice.text!=='string')throw new Error(t('文档无法读取','Cannot read document'));
      text=notice.text;
    }else text=await read(key);
    if (id !== serial || signal.aborted) return;
    installed.hidden = !growth;
    filter.hidden = !growth && name !== 'third-party' && name !== 'components';
    if (filter.hidden) reader.textContent = text;
    else {
      if (name === 'components') {
        const inventory:unknown = JSON.parse(text);
        if(!isObject(inventory)||!isList(inventory.npm)||!isList(inventory.supplements)
            ||!isList(inventory.resources)||!isList(inventory.sources))throw new Error(t('组件清单无效','Invalid component list'));
        blocks = [...inventory.npm,...inventory.supplements,...inventory.resources,...inventory.sources].map(item=>JSON.stringify(item,null,2));
      } else blocks = text.split(separator);
      find();
    }
    reader.scrollTop = 0;
    reader.lang = language.disabled ? '' : language.value;
    reader.setAttribute('aria-label',itemAt(documents.selectedOptions, 0).text);
    if (growth) return;
    save.href = '/license/'+key;
    save.download = 'Mokrew-'+key+(['source','components','sbom'].includes(key) ? '.json' : '.txt');
    save.hidden = false;
    record.hidden = name !== 'license';
  }
  documents.onchange = language.onchange = () => { void render().catch(fail) };
  async function submit(action:string, args:Record<string,unknown> = {}) {
    if (busy) return;
    busy = true;
    feedback.textContent = '';
    try {
      const report:unknown = await app.licenseAction({action,...args},signal);
      if(!isReport(report))throw new Error(t('许可状态无效','Invalid license status'));
      if (signal.aborted) return;
      controls.replaceChildren(element('strong','',t('本机商业授权','Local commercial grants')));
      record.replaceChildren();
      if (report.acceptance) {
        record.append(element('span','muted',t('本机已确认','Accepted locally')+' · '+report.acceptance.name+' · '+report.acceptance.time.slice(0,10)));
      } else if (termsId) {
        const details = element('details');
        details.append(element('summary','',t('确认本版本许可','Accept this license version')));
        const form = element('div','legal-controls');
        const name = input(t('确认人姓名','Full name'));
        const authority = input(t('本人或授权代表身份','Personal capacity or representative authority'));
        const box = input(t('明确同意','Explicit acceptance'),'','checkbox');
        const agree = element('label','legal-consent');
        agree.append(box,element('span','',t('我已阅读并同意本版本许可，包括第 9.2 条的复刻约定。','I have read and agree to this license, including reconstruction terms in §9.2.')));
        const confirm = button(t('确认并保存','Accept and save'),()=> {
          if (box.checked) void submit('accept',{termsId,name:name.value,authority:authority.value,language:language.value});
        });
        confirm.disabled = true;
        box.onchange = () => { confirm.disabled = !box.checked };
        form.append(element('p','muted',t('请留意商业收费、服务、源码、终止及责任条款。姓名、身份、版本和时间仅在本机保存。此确认不授予商业权限。','Review charges, services, source, termination and liability. Name, authority, version and time stay on this host. Acceptance grants no business rights.')),
          name,authority,agree,confirm);
        details.append(form);
        record.append(details);
      }
      controls.append(element('p','muted',t('商业使用须先授权。总流水不超过 50 万美元时，同一控制组共享 20 个免费内部席位。对外服务与商业发行需另行授权。','Obtain business authorization before use. Groups at or below USD 500,000 share 20 free internal seats. Services and commercial distribution need separate grants.')));
      for (const order of report.orders) {
        const card = element('details','legal-order');
        card.append(element('summary','',order.order+' · '+(order.error || order.holder+' · '+order.deployment+' · '+order.until)));
        for (const kind of ['internal','special'] as const) {
          const seats = order[kind];
          if (!seats) continue;
          const block = element('div','legal-controls');
          const label = kind === 'internal' ? t('内部使用','Internal') : t('服务运营','Service operators');
          block.append(element('strong','',label+' · '+seats.counted.length+' / '+(seats.seats ?? seats.operators)));
          if (seats.scope) block.append(element('p','',seats.rights?.join(', ')+' · '+seats.scope));
          if (seats.reviewDue) block.append(element('p','muted',t('请完成本月资格复核','Monthly review due')));
          const operator = input(t('人员标识','Operator ID'));
          const next = input(t('接替者标识','Replacement ID'));
          const reason = input(t('真实换人原因','Reason for replacement'));
          const actions = element('div','legal-toolbar');
          const change = (action:string) => void submit(action,{ order:order.order,kind,operator:operator.value,next:next.value,reason:reason.value });
          actions.append(button(t('分配','Assign'),()=>change('add')),button(t('撤销','Remove'),()=>change('remove')),
            button(t('同席换人','Replace'),()=>change('replace')));
          block.append(element('span','muted',seats.active.join(' · ') || t('暂未分配','No assigned operators')),operator,next,reason,actions);
          card.append(block);
        }
        controls.append(card);
      }
      const file = input(t('选择授权凭证','Select signed grant'),'','file');
      file.accept = '.mokrew-grant,.json';
      file.hidden = true;
      file.onchange = async () => {
        try {
          const item = file.files?.[0];
          if (!item) return;
          if (item.size > 65536) throw new Error(t('文件过大','File too large'));
          const document:unknown=JSON.parse(await item.text());
      if(!isObject(document))throw new Error(t('凭证文件无效','Invalid grant document'));
      await submit('import',{document});
        } catch (error) { fail(error) }
        finally { file.value = '' }
      };
      controls.append(file,textButton(t('导入已签发的授权凭证','Import signed grant'),()=>file.click(),'file-key','flat-button'));
      if (action !== 'status') feedback.textContent = t('已在本机保存','Saved locally');
    } catch(error) {
      if (action === 'status') controls.textContent = t('在运行端执行 mk license status 查看商业授权。','Use mk license status on the runtime to manage grants.');
      else fail(error);
    } finally { busy = false }
  }
  async function open() {
    const info:unknown = JSON.parse(await read('source'));
    if(!isObject(info)||typeof info.version!=='string'||typeof info.termsId!=='string'||typeof info.repository!=='string'
        ||typeof info.source!=='string'||typeof info.contact!=='string')throw new Error(t('许可信息无效','Invalid license information'));
    if (info.status === 'effective') termsId = info.termsId;
    const title = element('strong','', 'Mokrew '+info.version);
    identity.append(title,element('span','muted','© 2026 陈建东 · Chen Jiandong'));
    const check = window.mokrew?.checkApplicationUpdate;
    if (check) {
      const updates = element('div','legal-toolbar');
      const status = element('span','muted');
      status.setAttribute('role','status');
      const label = (state:'dev'|'stable') => state === 'stable' ? t('稳定版','Stable') : t('开发版','Development');
      const releases = (version:string) => 'https://mokrew.com/releases/' + version.slice(0,version.lastIndexOf('.'))
        + '?lang=' + languageKey + '#v' + version;
      const languageKey = app.language === 'en' ? 'en' : 'zh-CN';
      const history = element('a','legal-link',t('更新记录','Release notes'));
      history.href = releases(info.version);
      history.target = '_blank';
      history.rel = 'noopener noreferrer';
      const website = element('a','legal-link',t('官方网站','Website'));
      website.href = 'https://mokrew.com/?lang=' + languageKey;
      website.target = '_blank';
      website.rel = 'noopener noreferrer';
      const action = textButton(t('检查更新','Check for updates'), () => { void refresh(true) }, 'refresh-cw');
      const offline = t('暂时无法检查更新','Unable to check for updates right now');
      async function refresh(manual:boolean) {
        action.disabled = true;
        status.replaceChildren(manual ? t('正在检查更新…','Checking for updates…') : '');
        try {
          if (!check) return;
          const data = await check();
          if (signal.aborted) return;
          title.textContent = 'Mokrew ' + data.version + (data.status ? ' · ' + label(data.status) : '');
          history.href = releases(data.version);
          if (data.update) {
            const next = data.update;
            const download = element('a','legal-link', t('前往下载','View download'));
            download.href = releases(next.version);
            download.target = '_blank';
            download.rel = 'noopener noreferrer';
            status.append(t('可更新至 ','Update available · ') + next.version + ' · ' + label(next.status) + ' ', download);
          } else if (manual || data.result === 'offline') {
            status.textContent = data.result === 'current' ? t('已是最新版本','You’re up to date')
              : data.result === 'unavailable' ? t('暂未开放下载','Downloads are not available yet')
              : data.result === 'offline' ? offline : t('未找到对应的发布记录','No matching release found');
          }
        } catch { if (!signal.aborted) status.textContent = offline }
        finally { action.disabled = false }
      }
      updates.append(action,history,website,status);
      identity.append(updates);
      void refresh(false);
    }
    const links = element('div','legal-toolbar');
    for (const [url,label] of [[info.repository,t('官方 GitHub','Official GitHub')],[info.source,info.sourceType === 'working-copy' ? t('索取本地构建源码','Request build source') : t('对应源码','Source code')],[info.contact,t('授权联系','Licensing contact')]] as const) {
      const link = element('a','legal-link',label);
      link.href = url;
      link.target = '_blank';
      link.rel = 'noopener noreferrer';
      links.append(link);
    }
    identity.append(links);
    await Promise.all([render(),submit('status')]);
  }
  void open().catch(fail);
  return {key:'about',dispose(){ controller.abort() }};
}
