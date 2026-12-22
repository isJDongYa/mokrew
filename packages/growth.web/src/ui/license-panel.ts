import { button, element, input, textButton } from '@mokrew/workbench/ui/elements';
import type { Workbench } from './web.js';
import type { Panel } from './panels.js';

type Seats = { active:string[]; counted:string[]; seats?:number; operators?:number; free?:number; reviewDue?:boolean; scope?:string; rights?:string[] };
interface Report {
  acceptance?: {name:string; time:string};
  orders: { order:string; holder:string; until:string; deployment:string; error?:string; internal?:Seats; special?:Seats }[];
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
  toolbar.append(documents,language,save);
  async function read(key:string) {
    const response = await fetch('/license/'+key,{signal,credentials:'omit'});
    if (!response.ok) throw new Error(t('文档无法读取','Cannot read document'));
    return response.text();
  }
  async function render() {
    const id = ++serial;
    const name = documents.value;
    language.disabled = ['source','notice','third-party'].includes(name);
    const key = name === 'license' ? language.value : language.disabled ? name : name+'-'+language.value;
    reader.textContent = '';
    save.hidden = true;
    record.hidden = true;
    const text = await read(key);
    if (id !== serial || signal.aborted) return;
    reader.textContent = text;
    reader.scrollTop = 0;
    reader.lang = language.disabled ? '' : language.value;
    reader.setAttribute('aria-label',documents.selectedOptions[0]!.text);
    save.href = '/license/'+key;
    save.download = 'Mokrew-'+key+(key === 'source' ? '.json' : '.txt');
    save.hidden = false;
    record.hidden = name !== 'license';
  }
  documents.onchange = language.onchange = () => { void render().catch(fail) };
  async function submit(action:string, args:Record<string,unknown> = {}) {
    if (busy) return;
    busy = true;
    feedback.textContent = '';
    try {
      const report:Report = await app.licenseAction({action,...args},signal);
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
          await submit('import',{ document:JSON.parse(await item.text()) });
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
    const info = JSON.parse(await read('source'));
    if (info.status === 'effective') termsId = info.termsId;
    identity.append(element('strong','', 'Mokrew '+info.version),element('span','muted','© 2026 陈建东 · Chen Jiandong'));
    const links = element('div','legal-toolbar');
    for (const [url,label] of [[info.repository,t('官方 GitHub','Official GitHub')],[info.source,info.sourceType === 'working-copy' ? t('索取本地构建源码','Request build source') : t('对应源码','Source code')],[info.contact,t('授权联系','Licensing contact')]]) {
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
