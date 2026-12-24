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
import type { PdfAccessPermission } from '@mokrew/contracts/pdf-protection';
import { button, element, field, input, textButton } from '@mokrew/workbench/ui/elements';

export type WordPdfProtection = {
  userPassword: string;
  ownerPassword: string;
  permissions: PdfAccessPermission[];
};

export function wordPdfProtection(t:(zh:string,en:string)=>string) {
  const panel=element('div','word-pdf-permissions');
  const dialog=element('dialog','word-pdf-details');
  const name=t('PDF 加密','PDF protection');
  dialog.setAttribute('aria-label',name);
  const form=element('form');
  const title=element('strong','',name);
  const status=element('output');
  const error=element('div','word-pdf-error');
  error.setAttribute('role','alert');
  let committed:WordPdfProtection|undefined;

  function pair(label:string,again:string) {
    const section=element('fieldset');
    section.append(element('legend','',label));
    const password=input(label,'','password'),confirm=input(again,'','password');
    for(const n of [password,confirm]) {
      n.autocomplete='new-password';
      n.spellcheck=false;
    }
    const reveal=button(t('显示','Show')+' '+label,()=>{
      const show=password.type==='password';
      password.type=confirm.type=show?'text':'password';
      reveal.setAttribute('aria-pressed',String(show));
    },'eye');
    const clear=button(t('清空','Clear')+' '+label,()=>{
      reset();changed();password.focus();
    },'x');
    const group=element('div','word-pdf-secret');
    group.append(password,reveal,clear);
    section.append(group,field(again,confirm));
    function reset(value='') {
      password.value=confirm.value=value;
      password.type=confirm.type='password';
      reveal.setAttribute('aria-pressed','false');
    }
    password.addEventListener('input',()=>{if(!password.value)confirm.value=''});
    return {section,password,confirm,reset};
  }
  const user=pair(t('打开文件密码','Open password'),t('确认打开文件密码','Confirm open password'));
  const owner=pair(t('编辑文件及内容提取密码','Permissions password'),t('确认编辑文件及内容提取密码','Confirm permissions password'));
  const permissions=element('fieldset');
  permissions.append(element('legend','',t('持有打开密码的读者权限','Reader permissions')));
  function option(label:string) {
    const n=input(label,'','checkbox');
    permissions.append(field(label,n));return n;
  }
  const modify=option(t('允许修改','Allow modification'));
  const copy=option(t('允许复制','Allow copying'));
  const annotate=option(t('允许添加批注','Allow annotations'));
  const quality=element('select');
  quality.setAttribute('aria-label',t('打印质量','Print quality'));
  quality.add(new Option(t('不允许打印','Do not allow printing'),'none'));
  quality.add(new Option(t('低质量打印','Low quality printing'),'low'));
  quality.add(new Option(t('不限打印','Unrestricted printing'),'all'));
  permissions.append(field(t('打印质量','Print quality'),quality));
  const confirm=element('button','primary-button',t('确定','OK'));
  confirm.type='submit';confirm.setAttribute('aria-label',confirm.textContent);
  const cancel=textButton(t('取消','Cancel'),()=>dialog.close(),'x');
  cancel.type='button';
  const actions=element('div','actions');actions.append(cancel,confirm);
  form.append(title,element('small','',t('此设置用于本次输出的所有 PDF，文稿本身不变。','Applies to every PDF in this export. The source document stays unchanged.')),
    user.section,owner.section,permissions,error,actions);
  dialog.append(form);
  function restoreRights(rights:PdfAccessPermission[]=[]) {
    modify.checked=rights.includes('content');copy.checked=rights.includes('copy');annotate.checked=rights.includes('annotations');
    quality.value=rights.includes('printHigh')?'all':rights.includes('print')?'low':'none';
  }
  function changed(){
    permissions.disabled=!owner.password.value;
    if(permissions.disabled)restoreRights();
    const same=user.password.value&&user.password.value===owner.password.value;
    const check=[user,owner];
    const mismatch=check.find(p=>p.password.value!==p.confirm.value);
    for(const p of check)p.confirm.setAttribute('aria-invalid',String(mismatch===p));
    const over=check.some(p=>new TextEncoder().encode(p.password.value).length>127);
    error.textContent=mismatch?t('两次输入的密码不一致。','Passwords do not match.'):
      same?t('请使用不同的打开密码和编辑密码。','Use different open and permissions passwords.'):
      over?t('每组密码最多为 127 个 UTF-8 字节。','Each password may contain up to 127 UTF-8 bytes.'):'';
    confirm.disabled=!!error.textContent;
  }
  form.addEventListener('input',changed);
  form.addEventListener('submit',event=>{
    event.preventDefault();changed();if(confirm.disabled)return;
    const rights:PdfAccessPermission[]=[];
    if(modify.checked)rights.push('content','assembly','form');
    if(copy.checked)rights.push('copy');
    if(annotate.checked)rights.push('annotations');
    if(quality.value!=='none')rights.push('print');
    if(quality.value==='all')rights.push('printHigh');
    const userPassword=user.password.value,ownerPassword=owner.password.value;
    committed=userPassword||ownerPassword?{userPassword,ownerPassword,permissions:rights}:undefined;
    status.textContent=committed?t('本次输出已设置密码','Password set for this export'):'';
    dialog.close();
  });
  const reset=()=>{user.reset();owner.reset();restoreRights();error.textContent=''};
  // A queued close from the previous edit must not erase a newly opened draft.
  dialog.addEventListener('close',()=>{if(!dialog.open)reset()});
  const open=textButton(name,()=>{
    user.reset(committed?.userPassword);owner.reset(committed?.ownerPassword);
    restoreRights(committed?.permissions);changed();dialog.showModal();user.password.focus();
  },'lock');
  panel.append(open,status,dialog);
  return {panel,read:()=>committed,dispose:()=>{reset();committed=undefined;status.textContent=''}};
}
