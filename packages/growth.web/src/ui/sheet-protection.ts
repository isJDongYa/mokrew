import { button, element, field } from './dom.js';
import type { Caption, Fields } from './office-ribbon.js';
import type { OfficeView } from './office-workbench.js';

const permissions: [string, Caption][] = [
  ['formatCells',['设置单元格格式','Format cells']], ['formatColumns',['设置列格式','Format columns']],
  ['formatRows',['设置行格式','Format rows']], ['sort',['排序','Sort']], ['autoFilter',['使用自动筛选','Use AutoFilter']],
];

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

export function protectionAction(view:OfficeView,sheetId:string|undefined,protection:Fields,book:boolean,unlock:boolean) {
  const {tools}=view;
  const {app}=tools;
  const local=(zh:string,en:string)=>tools.label([zh,en]);
  const caption:Caption=book ? unlock?['取消工作簿结构保护','Unprotect workbook structure']:['保护工作簿结构','Protect workbook structure']
    : unlock?['取消工作表保护','Unprotect sheet']:['保护工作表','Protect sheet'];
  const prior=(book ? protection.workbookVerifier : protection.verifier) as Fields|undefined;
  const protectedNow=book ? protection.lockStructure===true : protection.sheet===true;
  const supported=!prior || prior.kind==='modern' && prior.algorithm==='SHA-512' && typeof prior.salt==='string'
    && prior.salt.length===24 && Number(prior.spinCount)<=1000000;
  const remove:Fields=book ? {kind:'workbook.setSecurity',lockStructure:false,
    ...(prior && !protection.lockWindows ? {workbookVerifier:null}:{})}
    : {kind:'sheet.setProtection',sheetId,protection:null};
  const glyph=book ? unlock?'shield-off':'shield' : unlock?'lock-open':'lock';
  if(unlock && !prior) return tools.command(caption,glyph,protectedNow ? remove : undefined);
  return tools.action(caption,glyph,anchor=>{
    const panel=element('div','menu form-popover sheet-protection');
    panel.setAttribute('role','dialog');
    panel.setAttribute('aria-label',tools.label(caption));
    const form=element('form');
    form.append(element('strong','',tools.label(caption)));
    if(book) form.append(element('span','muted',local('结构保护限制工作表的增删、移动和重命名。文件加密需单独设置。',
      'Structure protection restricts worksheet creation, deletion, moving and renaming. File encryption is separate.')));
    const secret=(caption:string)=>{
      const control=element('input');
      control.type='password';
      control.maxLength=255;
      control.autocomplete=unlock?'current-password':'new-password';
      control.setAttribute('aria-label',caption);
      form.append(field(caption,control));
      return control;
    };
    const password=secret(unlock ? local('密码','Password') : local('密码（可选）','Password (optional)'));
    password.required=unlock;
    const confirm=unlock ? undefined : secret(local('确认密码','Confirm password'));
    const choices=new Map<string,HTMLInputElement>();
    if(!book && !unlock) {
      const list=element('fieldset');
      list.append(element('legend','',local('允许用户执行以下操作','Allow users to')));
      for(const [key,label] of permissions) {
        const box=element('input');
        box.type='checkbox';
        box.name=key;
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
    form.onsubmit=event=>{
      event.preventDefault();
      if(apply.disabled) return;
      if(confirm && password.value!==confirm.value) {
        error.textContent=local('两次输入的密码不一致。','The passwords do not match.');
        confirm.focus();
        return;
      }
      error.textContent='';
      apply.disabled=true;
      const flags=Object.fromEntries([...choices].map(([key,box])=>[key,!box.checked]));
      void (async()=>{
        let credentials:Fields={};
        if(password.value) {
          const salt=unlock ? Uint8Array.from(atob(String(prior?.salt)),ch=>ch.charCodeAt(0))
            : crypto.getRandomValues(new Uint8Array(16));
          const digest=await passwordDigest(password.value,salt);
          if(!panel.isConnected) return;
          credentials=await view.sheetData('protection-verifier',{sheetId:book?null:sheetId,unlock,salt:encoded(salt),digest});
          if(!panel.isConnected) return;
          if(unlock?!credentials.unlockTicket:!credentials.verifier) throw new Error(local('无法验证密码。','Could not verify password.'));
        }
        await tools.dispatch(unlock ? {...remove,...credentials}
          : book ? {kind:'workbook.setSecurity',lockStructure:true,...(credentials.verifier ? {workbookVerifier:credentials.verifier}:{})}
          : {kind:'sheet.setProtection',sheetId,protection:{sheet:true,objects:true,scenarios:true,...flags,...credentials}});
        if(panel.isConnected) app.popups.close(true);
      })().catch(reason=>{
        apply.disabled=false;
        error.textContent=reason instanceof Error ? reason.message : String(reason);
        password.select();
      });
    };
    app.popups.open(anchor,panel,true,false,'bottom',()=>{
      password.value='';
      if(confirm) confirm.value='';
    });
    password.focus();
  },{disabled:(!book && !sheetId) || unlock!==protectedNow || !supported || Boolean(!unlock && prior)});
}
