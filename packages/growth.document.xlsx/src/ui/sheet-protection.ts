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
import { choice, either, finite, optional, reader, shape, text } from '@mokrew/contracts/response-checks';
import type { SingleEdit, SheetWorkbench } from './sheet-workbench.js';
import { optionalField, isObject, type Fields } from '@mokrew/contracts/field-values';
import { decodeBase64 } from '@mokrew/workbench/ui/values';
import { button, element, field } from '@mokrew/workbench/ui/elements';
import type { Caption } from '@mokrew/workbench/ui/values';

const permissions: [string, Caption][] = [
  ['selectLockedCells',['选定锁定单元格','Select locked cells']],
  ['selectUnlockedCells',['选定未锁定单元格','Select unlocked cells']],
  ['formatCells',['设置单元格格式','Format cells']], ['formatColumns',['设置列格式','Format columns']],
  ['formatRows',['设置行格式','Format rows']], ['insertColumns',['插入列','Insert columns']],
  ['insertRows',['插入行','Insert rows']], ['insertHyperlinks',['插入超链接','Insert hyperlinks']],
  ['deleteColumns',['删除列','Delete columns']], ['deleteRows',['删除行','Delete rows']],
  ['sort',['排序','Sort']], ['autoFilter',['使用自动筛选','Use AutoFilter']],
  ['pivotTables',['使用数据透视表','Use PivotTables']], ['objects',['编辑对象','Edit objects']],
];

// Reopening protection for the same sheet keeps the last confirmed options.
// Neither credentials nor settings from a different document are retained.
const recentPermissions=new WeakMap<SheetWorkbench['tools']['app'],{document:string;pages:Map<string,Set<string>>}>();

function encoded(bytes:Uint8Array):string {
  return btoa(String.fromCharCode(...bytes));
}

async function passwordDigest(password:string, salt:Uint8Array) {
  const bytes=new Uint8Array(salt.length+2*password.length);
  bytes.set(salt);
  const data=new DataView(bytes.buffer);
  for(let i=0;i<password.length;i++) data.setUint16(salt.length+2*i,password.charCodeAt(i),true);
  try {
    return encoded(new Uint8Array(await crypto.subtle.digest('SHA-512',bytes)));
  } finally { bytes.fill(0) }
}

// Passwords stay local to the dialog. Only the OOXML verifier enters a range command.
export const readVerifier=reader(either(
  shape({kind:choice('legacy'),hash:text,characterSet:optional(text)}),
  shape({kind:choice('modern'),algorithm:text,hash:text,salt:text,spinCount:finite}),
),'worksheet protection verifier');

export async function rangePasswordVerifier(view:SheetWorkbench,sheetId:string,password:string) {
  const salt=crypto.getRandomValues(new Uint8Array(16));
  const digest=await passwordDigest(password,salt);
  const {verifier}=await view.sheetData('protection-verifier',{sheetId,unlock:false,salt:encoded(salt),digest});
  if(!verifier)throw Error(view.tools.label(['无法设置区域密码。','Could not set the range password.']));
  return readVerifier(verifier);
}

export function protectionAction(view:SheetWorkbench,sheetId:string|undefined,protection:Fields,book:boolean,unlock:boolean,owner?:HTMLElement) {
  const {tools}=view;
  const caption:Caption=book ? unlock?['取消工作簿结构保护','Unprotect workbook structure']:['保护工作簿结构','Protect workbook structure']
    : unlock?['取消工作表保护','Unprotect sheet']:['保护工作表','Protect sheet'];
  const verifier=book ? protection.workbookVerifier : protection.verifier;
  const prior=isObject(verifier) ? verifier : undefined;
  const protectedNow=book ? protection.lockStructure===true : protection.sheet===true;
  const supported=verifier==null || prior?.kind==='modern' && prior.algorithm==='SHA-512' && typeof prior.salt==='string'
    && prior.salt.length===24 && Number(prior.spinCount)<=1000000;
  const remove:SingleEdit=book ? {kind:'workbook.setSecurity',lockStructure:false,
    ...(prior && !protection.lockWindows ? {workbookVerifier:null}:{})}
    : {kind:'sheet.setProtection',sheetId:sheetId??'',protection:null};
  const glyph=book ? unlock?'shield-off':'shield' : unlock?'lock-open':'lock';
  if(unlock && verifier==null) return tools.command(caption,glyph,protectedNow ? remove : undefined);
  return tools.action(caption,glyph,anchor=>openProtectionDialog(view,sheetId,(owner??anchor).getBoundingClientRect(),
    {book,unlock,...optionalField('prior', prior),remove,caption}),{disabled:(!book && !sheetId) || unlock!==protectedNow || !supported || Boolean(!unlock && prior)});
}

export function openProtectionDialog(view:SheetWorkbench,sheetId:string|undefined,position:DOMRect,
  {book=false,unlock=false,prior,remove,caption=['保护工作表','Protect sheet']}:
  {book?:boolean;unlock?:boolean;prior?:Fields;remove?:SingleEdit;caption?:Caption}={}) {
    const {tools}=view,{app}=tools;
    const local=(zh:string,en:string)=>tools.label([zh,en]);
    const panel=element('div','menu form-popover sheet-protection');
    panel.setAttribute('role','dialog');
    const form=element('form');
    const title=book && !unlock ? local('保护工作簿','Protect workbook') : tools.label(caption);
    panel.dataset.kind=book?'book':'sheet';
    panel.setAttribute('aria-label',title);
    form.append(element('strong','',title));
    const secret=(caption:string,parent=form)=>{
      const control=element('input');
      control.type='password';
      control.maxLength=255;
      control.autocomplete=unlock?'current-password':'new-password';
      control.setAttribute('aria-label',caption);
      parent.append(field(caption,control));
      return control;
    };
    const password=secret(unlock ? local('密码','Password') : local('密码（可选）','Password (optional)'));
    password.required=unlock;
    const choices=new Map<string,HTMLInputElement>();
    const activeId=view.localData.scope.id;
    const recent=recentPermissions.get(app);
    const pages=recent?.document===activeId?recent.pages:new Map<string,Set<string>>();
    const previous=sheetId?pages.get(sheetId):undefined;
    if(!book && !unlock) {
      const list=element('fieldset');
      list.append(element('legend','',local('允许用户执行以下操作','Allow users to')));
      for(const [key,label] of permissions) {
        const box=element('input');
        box.type='checkbox';
        box.name=key;
        box.checked=previous?previous.has(key):key==='selectLockedCells'||key==='selectUnlockedCells';
        choices.set(key,box);
        const item=element('label');
        item.append(box,document.createTextNode(tools.label(label)));
        list.append(item);
      }
      form.append(list);
    }
    const error=element('span','sheet-protection-error');
    error.setAttribute('role','alert');
    const actions=element('div','sheet-data-actions');
    const apply=element('button','primary-button',local('确定','OK'));
    apply.type='submit';
    actions.append(button(local('取消','Cancel'),()=>app.popups.close(true)),apply);
    form.append(error,actions);
    panel.append(form);
    const submit=()=>{
      if(apply.disabled || !panel.isConnected) return;
      error.textContent='';
      apply.disabled=true;
      const flags=Object.fromEntries([...choices].map(([key,box])=>[key,!box.checked]));
      void (async()=>{
        let credentials:Fields={};
        if(password.value) {
          const salt=unlock ? decodeBase64(String(prior?.salt))
            : crypto.getRandomValues(new Uint8Array(16));
          const digest=await passwordDigest(password.value,salt);
          if(!panel.isConnected) return;
          credentials=await view.sheetData('protection-verifier',{sheetId:book?null:sheetId,unlock,salt:encoded(salt),digest});
          if(!panel.isConnected) return;
          if(unlock?!credentials.unlockTicket:!credentials.verifier) throw new Error(local('无法验证密码。','Could not verify password.'));
        }
        if(unlock){
          if(!remove)return;
          await tools.dispatch({...remove,...optionalField('unlockTicket',typeof credentials.unlockTicket==='string'?credentials.unlockTicket:undefined)});
        }else{
            const verifier=credentials.verifier?readVerifier(credentials.verifier):undefined;
          if(book)await tools.dispatch({kind:'workbook.setSecurity',lockStructure:true,...optionalField('workbookVerifier',verifier)});
            else if(sheetId)await tools.dispatch({kind:'sheet.setProtection',sheetId,protection:{sheet:true,objects:true,scenarios:true,...flags,...optionalField('verifier',verifier)}});
        }
        if(sheetId&&!book&&!unlock){
          pages.set(sheetId,new Set([...choices].filter(([,box])=>box.checked).map(([key])=>key)));
          recentPermissions.set(app,{document:activeId,pages});
        }
        if(panel.isConnected) app.popups.close(true);
      })().catch((reason: unknown)=>{
        apply.disabled=false;
        error.textContent=reason instanceof Error ? reason.message : String(reason);
        if(panel.isConnected) password.select();
      });
    };
    form.onsubmit=event=>{
      event.preventDefault();
      if(apply.disabled) return;
      if(unlock || !password.value) { submit(); return }
      const popup=element('div','menu form-popover sheet-protection');
      const heading=local('确认密码','Confirm password');
      popup.dataset.kind='confirm';
      popup.setAttribute('role','dialog');
      popup.setAttribute('aria-label',heading);
      const verify=element('form');
      verify.append(element('strong','',heading));
      const repeated=secret(local('重新输入密码','Re-enter password'),verify);
      repeated.required=true;
      const warning=element('span','muted',local('密码区分大小写。请妥善保管，遗忘后无法恢复。',
        'Passwords are case sensitive. Keep a copy in a safe place. Lost passwords cannot be recovered.'));
      const mismatch=element('span','sheet-protection-error');
      mismatch.setAttribute('role','alert');
      const footer=element('div','sheet-data-actions');
      const ok=element('button','primary-button',local('确定','OK'));
      ok.type='submit';
      footer.append(button(local('取消','Cancel'),()=>app.popups.close(true)),ok);
      verify.append(warning,mismatch,footer);
      popup.append(verify);
      verify.onsubmit=e=>{
        e.preventDefault();
        if(password.value!==repeated.value) {
          mismatch.textContent=local('两次输入的密码不一致。','The passwords do not match.');
          repeated.select();
          return;
        }
        app.popups.close(false);
        submit();
      };
      app.popups.open(position,popup,false,true,'bottom',()=>{
        repeated.value='';
        if(panel.isConnected) password.select();
      });
      repeated.focus();
    };
    app.popups.open(position,panel,true,true,'bottom',()=>{ password.value='' });
    password.focus();
}
