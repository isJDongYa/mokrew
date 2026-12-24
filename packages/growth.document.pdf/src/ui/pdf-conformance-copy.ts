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
import { button, element } from '@mokrew/workbench/ui/elements';
import { isList, numeric, records, stringValue } from '@mokrew/contracts/field-values';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

export function showPdfConformanceCopy(app:Workbench,options:Fields,source:{name:string;revision:number},signal:AbortSignal,
  run:(profile:string,signal:AbortSignal)=>Promise<Fields>,download:(profile:string,base64:string)=>void) {
  if(signal.aborted) return;
  const local=(zh:string,en:string)=>officeLabel(app,[zh,en]);
  const title=local('保存 PDF/A 副本','Save PDF/A copy');
  const dialog=element('dialog','pdf-scan-preview pdf-clean-copy pdf-conformance-copy');
  dialog.setAttribute('aria-label',title);
  const header=element('header');
  header.append(element('strong','',title),button(local('关闭','Close'),()=>dialog.close(),'x'));
  const body=element('div','pdf-clean-copy-options');
  const origin=element('p','pdf-conformance-source',source.name+' · '+local('修订 ','Revision ')+source.revision);
  const preservation=element('p','muted',local('保留当前页面、图形资源、字体、标签和交互。根据所选配置验证这些内容，并列出失败规则。',
    'Keeps the current pages, graphics resources, fonts, tags, and interactions. Validation checks them against the selected profile and lists any failed rules.'));
  const label=element('label','field');
  const profileLabel=local('PDF/A 配置','PDF/A profile');
  const selector=element('select');
  selector.setAttribute('aria-label',profileLabel);
  if(isList(options.profiles)) selector.append(...options.profiles.map(value=>new Option('PDF/A-'+value,String(value))));
  label.append(element('span','',profileLabel),selector);
  const status=element('p','muted');
  status.setAttribute('role','status');
  status.textContent=options.available===true ? 'veraPDF '+stringValue(options.version)
    : local('请在管理中心的环境页选择 veraPDF。','Choose veraPDF under Environment in Management Center.');
  const rules=element('ul','pdf-conformance-copy-rules');
  rules.hidden=true;
  const footer=element('footer','pdf-clean-copy-footer');
  const cancelController=new AbortController();
  const cancel=AbortSignal.any([signal,cancelController.signal]);
  let ready:string|undefined;
  const saveLabel=local('下载 PDF/A 副本','Download PDF/A copy');
  const save=button(saveLabel,()=>{ if(ready) download(selector.value,ready) },'download','primary-button');
  save.append(element('span','',saveLabel));
  save.disabled=true;
  function clear() {
    ready=undefined;
    save.disabled=true;
    rules.replaceChildren();
    rules.hidden=true;
    delete status.dataset.validation;
  }
  const verifyLabel=local('验证副本','Validate copy');
  const verify=button(verifyLabel,()=>app.act(async()=>{
    clear();
    verify.disabled=selector.disabled=true;
    status.textContent=local('正在验证所选配置','Validating selected profile');
    try {
      const result=await run(selector.value,cancel);
      if(cancel.aborted) return;
      const count=numeric(result.ruleFailures);
      const conformant=result.compliant===true && typeof result.base64==='string';
      status.dataset.validation=conformant?'valid':'failed';
      status.textContent=conformant
        ? local('验证通过','Validation passed')+' · '+stringValue(result.profile)
        : local(count+' 条规则未通过',count+' rules failed')+' · '+stringValue(result.profile);
      if(conformant) { ready=stringValue(result.base64); save.disabled=false; }
      for(const rule of records(result.failures)) {
        rules.append(element('li','',stringValue(rule.clause)+' / '+stringValue(rule.test)+' · '+stringValue(rule.description)));
      }
      rules.hidden=rules.childElementCount===0;
    } catch(error) {
      if(!cancel.aborted) status.textContent=error instanceof Error ? error.message : local('验证失败','Validation failed');
    } finally {
      if(!cancel.aborted) verify.disabled=selector.disabled=false;
    }
  }),'badge-check');
  verify.append(element('span','',verifyLabel));
  verify.disabled=selector.disabled=options.available!==true;
  selector.addEventListener('change',()=>{
    clear();
    status.textContent='veraPDF '+stringValue(options.version);
  });
  footer.append(verify,save);
  body.append(origin,preservation,label,status,rules);
  dialog.append(header,body,footer);
  const close=()=>dialog.close();
  signal.addEventListener('abort',close,{once:true});
  dialog.addEventListener('close',()=>{
    cancelController.abort();
    signal.removeEventListener('abort',close);
    dialog.remove();
  },{once:true});
  document.body.append(dialog);
  dialog.showModal();
}
