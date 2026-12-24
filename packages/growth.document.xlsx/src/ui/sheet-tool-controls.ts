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
import { readVerifier, openProtectionDialog, rangePasswordVerifier } from './sheet-protection.js';
import { isStringList } from './sheet-inputs.js';
import type { SheetWorkbench } from './sheet-workbench.js';
import { button, element, field, input } from '@mokrew/workbench/ui/elements';
import {sheetRange} from '@mokrew/document/sheet-layout';
import { omitUndefined, itemAt, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type {RangePicker} from './sheet-page-setup.js';
import type { Workbench } from '@mokrew/growth.web/ui/web';

export function gridPickButton(app:Workbench, panel:HTMLElement, control:HTMLInputElement|HTMLTextAreaElement, pick:RangePicker, single=false) {
  const local=(zh:string,en:string)=>app.language.startsWith('zh')?zh:en;
  return button(local('从工作表选择','Select on sheet'),()=>{
    const floating=element('div','sheet-setup-picker');
    const target=input(control.placeholder,control.value);
    const finishPick=pick(value=>{target.value=single?itemAt(value.split(':'), 0):value});
    if(!finishPick)return;
    const layer=panel.closest<HTMLElement>('.overlay-layer');
    const abort=new AbortController();
    function finish(ok:boolean){
      abort.abort();
      floating.remove();
      finishPick?.();
      if (layer)layer.hidden=false;
      if (!panel.isConnected)return;
      if(ok){
        control.value=target.value;
        control.dispatchEvent(new Event('input',{bubbles:true}));
        control.dispatchEvent(new Event('change',{bubbles:true}));
      }
      control.focus();
    }
    floating.append(target,button(local('确定','OK'),()=>finish(true)),button(local('取消','Cancel'),()=>finish(false)));
    document.body.append(floating);
    if(layer)layer.hidden=true;
    window.addEventListener('keydown',event=>{
      if(event.key==='Escape'||event.key==='Enter'){
        event.stopImmediatePropagation();event.preventDefault();finish(event.key==='Enter');
      }
    },{signal:abort.signal,capture:true});
  },'scan');
}

export function sheetSymbols(app:Workbench,anchor:HTMLElement,font:string,insert:(value:string)=>void) {
  const local=(zh:string,en:string)=>app.language.startsWith('zh')?zh:en;
  const panel=element('div','menu sheet-symbols');
  const typeface=input(local('字体','Font'),font||'Arial');
  const set=element('div','sheet-symbol-set');
  const group=element('select');
  group.setAttribute('aria-label',local('符号类别','Symbol category'));
  const groups=[
    [local('常用符号','Common'),'✓✔✕✗○●◎◯□■△▲▽▼◇◆☆★※`©®™℃℉°‰µ㎡㎝㎏¥€£¢₩'],
    [local('数学','Math'),'±×÷−≈≠≤≥∞∑∏∫√∂∆π∈∉⊂⊃∩∪∠⊥≡²³¹½¼¾'],
    [local('箭头和序号','Arrows and numbers'),'←↑→↓↔↕⇒⇐⇔➜①②③④⑤⑥⑦⑧⑨⑩ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ'],
    [local('希腊字母','Greek'),'ΑΒΓΔΕΖΗΘΙΚΛΜΝΞΟΠΡΣΤΥΦΧΨΩαβγδεζηθικλμνξοπρστυφχψω'],
  ];
  groups.forEach(([label],i)=>group.add(new Option(label,String(i))));
  function paint(){
    set.style.fontFamily=typeface.value;
    set.replaceChildren(...Array.from(itemAt(itemAt(groups, group.selectedIndex), 1),symbol=>{
      const node=button(symbol,()=>{app.popups.closeAll();insert(symbol)});
      node.title='U+'+(symbol.codePointAt(0)??0).toString(16).toUpperCase().padStart(4,'0');
      return node;
    }));
  }
  group.onchange=typeface.oninput=paint;
  const code=input(local('字符代码','Unicode code'),'');
  code.placeholder='U+03A9';
  const glyph=element('output');
  const codeButton=button(local('插入字符','Insert character'),()=>{
    if(glyph.textContent){app.popups.closeAll();insert(glyph.textContent)}
  });
  codeButton.disabled=true;
  code.oninput=()=>{
    const raw=code.value.trim().replace(/^(?:U\+|0x)/iu,'');
    const point=/^[a-f0-9]{1,6}$/iu.test(raw)?Number.parseInt(raw,16):0;
    const valid=point>=32&&point<=0x10ffff&&(point<0xd800||point>0xdfff)&&point!==0xfffe&&point!==0xffff;
    glyph.textContent=valid?String.fromCodePoint(point):'';
    codeButton.disabled=!valid;
  };
  code.onkeydown=event=>{if(event.key==='Enter'&&!event.isComposing){event.preventDefault();codeButton.click()}};
  const picker=element('div','sheet-symbol-code');
  picker.append(code,glyph,codeButton);
  const common=element('div','sheet-symbol-common');
  common.setAttribute('aria-label',local('常用符号','Common symbols'));
  for(const symbol of '✓×±÷℃©®→πΩ')common.append(button(symbol,()=>{app.popups.closeAll();insert(symbol)}));
  panel.append(typeface,group,common,set,picker);
  paint();
  app.popups.open(anchor,panel);
}

function absoluteRanges(refs:unknown) {
  return isStringList(refs)?refs.map(ref=>String(ref).replace(/\$?([a-z]+)\$?(\d+)/giu,
    (_,col:string,row:string)=>'$'+col.toUpperCase()+'$'+row)).join(','):'';
}

function localRanges(text:string) {
  const parts=text.trim().replace(/^=/u,'').split(/\s*[,，]\s*|\s+/u);
  if(parts.some(ref=>!ref||/[!=]/u.test(ref)||!sheetRange(ref)))return;
  return parts.map(ref=>ref.replaceAll('$','').toUpperCase());
}

// The list and its nested editors share one modal layer. Nothing reaches the
// workbook until the list is confirmed, even when a child editor was confirmed.
export function editAllowedRanges(view:SheetWorkbench,anchor:HTMLElement,sheetId:string,items:Fields[],range:string,
    locked:boolean,locate:(ref:string)=>void,pick:RangePicker,manage:boolean) {
  const {tools}=view,{app}=tools;
  const t=(zh:string,en:string)=>tools.label([zh,en]);
  const panel=element('div','menu form-popover sheet-allowed-ranges');
  panel.setAttribute('role','dialog');
  const position=anchor.getBoundingClientRect();
  const list=element('div','allowed-list');
  const rows=element('div','allowed-rows');
  rows.setAttribute('role','listbox');
  rows.setAttribute('aria-label',t('已有区域','Existing ranges'));
  const status=element('div','sheet-protection-error');
  status.setAttribute('role','alert');
  const draft=items.map(({name,ranges,verifier,securityDescriptors,source})=>({
    name:stringValue(name),ranges:isStringList(ranges)?[...ranges]:[],verifier:verifier?readVerifier(verifier):undefined,securityDescriptors:isStringList(securityDescriptors)?securityDescriptors:undefined,source}));
  const original=JSON.stringify(draft);
  const title=t('允许用户编辑区域','Allow Users to Edit Ranges');
  const heading=element('strong','allowed-heading',title);
  const root=element('div','allowed-manager');
  const signal=new AbortController();
  let selected=draft.length?0:-1;
  let back:(()=>void)|undefined;
  let busy=false;
  function screen(mode:string,name:string,content:HTMLElement,previous?:()=>void){
    status.textContent='';
    panel.dataset.step=mode;
    panel.setAttribute('aria-label',name);
    heading.textContent=name;
    panel.replaceChildren(heading,content,status);
    back=previous;
  }
  function protectOrCommit(protect:boolean){
    if(busy)return;
    if(locked){app.popups.close(true);return}
    const next=JSON.stringify(draft)===original?undefined:
      {kind:'sheet.setProtectedRanges' as const,sheetId,ranges:draft.length?draft.map(item=>omitUndefined(item)):null};
    const finish=()=>{
      if(panel.isConnected)app.popups.close(true);
      if(protect)openProtectionDialog(view,sheetId,position);
    };
    if(!next){finish();return}
    busy=root.inert=true;
    void tools.dispatch(next).then(finish,(error: unknown)=>{
      busy=root.inert=false;
      status.textContent=error instanceof Error?error.message:String(error);
    });
  }
  const add=button(t('新建','New'),()=>edit(-1));
  const modify=button(t('修改','Modify'),()=>edit(selected));
  const remove=button(t('删除','Delete'),()=>{
    draft.splice(selected,1);
    selected=Math.min(selected,draft.length-1);
    refresh();
  });
  const go=button(t('定位区域','Go to range'),()=>{
    const ref=draft[selected]?.ranges[0];
    if(ref){app.popups.closeAll();locate(ref)}
  });
  const protect=button(t('保护工作表','Protect sheet'),()=>protectOrCommit(true));
  const ok=button(t('确定','OK'),()=>protectOrCommit(false),undefined,'primary-button');
  add.disabled=protect.disabled=locked;
  function select(index:number){
    selected=index;
    modify.disabled=remove.disabled=locked||!draft[selected];
    go.disabled=!draft[selected];
    for(const [i,row] of Array.from(rows.children).entries()){
      row.setAttribute('aria-selected',String(selected===i));
      if(row instanceof HTMLElement)row.tabIndex=selected===i?0:-1;
    }
  }
  function refresh(){
    rows.replaceChildren(...draft.map((item,i)=>{
      const row=button(item.name,()=>select(i));
      row.setAttribute('role','option');
      row.dataset.rangeName=item.name;
      const address=absoluteRanges(item.ranges);
      row.replaceChildren(element('span','',item.name),element('span','',address));
      row.title=item.name+'  '+address;
      row.ondblclick=()=>{if(!locked)edit(i)};
      row.onkeydown=e=>{
        if(e.key==='Enter'&&!locked){e.preventDefault();edit(i)}
        if(['ArrowUp','ArrowDown'].includes(e.key)){
          e.preventDefault();
          select(Math.min(draft.length-1,Math.max(0,i+(e.key==='ArrowDown'?1:-1))));
          const active=rows.children[selected];
          if(active instanceof HTMLElement)active.focus();
        }
        if(e.key==='Delete'&&!locked){e.preventDefault();remove.click()}
      };
      return row;
    }));
    select(selected);
  }
  function manager(){
    screen('list',title,root);
    refresh();
    rows.children[selected]?.scrollIntoView({block:'nearest'});
  }
  function edit(index:number){
    const item=draft[index];
    const editing=!!item;
    const caption=editing?t('修改区域','Modify Range'):t('新区域','New Range');
    const form=element('form','allowed-editor');
    let n=1;
    while(draft.some(r=>r.name.toLowerCase()===(t('区域','Range')+n).toLowerCase()))n++;
    const name=input(t('区域名称','Range name'),item?.name??t('区域','Range')+n);
    const refs=input(t('范围','References'),absoluteRanges(item?.ranges??[range]));
    const password=input(t('区域密码','Range password'),'','password');
    password.autocomplete='new-password';
    password.maxLength=name.maxLength=255;
    refs.onchange=()=>{const parsed=localRanges(refs.value);if(parsed)refs.value=absoluteRanges(parsed)};
    const fieldLine=element('div','allowed-reference');
    const picker=gridPickButton(app,panel,refs,handler=>pick(value=>{
      const parsed=localRanges(value);
      if(parsed)handler('='+absoluteRanges(parsed));
    }));
    fieldLine.append(refs,picker);
    let verifier=item?.verifier;
    const editor=()=>{screen(editing?'modify':'new',caption,form,manager);name.select()};
    const confirm=(change:boolean,done:()=>void)=>{
      const body=element('form','allowed-editor');
      const fresh=input(t('新密码','New password'),'','password');
      const repeat=input(t('重新输入密码','Re-enter password'),'','password');
      for(const control of [fresh,repeat]){control.autocomplete='new-password';control.maxLength=255}
      if(change)body.append(field(fresh.placeholder,fresh));
      body.append(field(repeat.placeholder,repeat));
      body.append(element('small','muted',t('密码区分大小写。请妥善保管，遗忘后无法恢复。',
        'Passwords are case sensitive. Keep a copy in a safe place.')));
      const apply=element('button','primary-button',t('确定','OK'));
      apply.type='submit';
      const footer=element('div','allowed-actions');
      footer.append(button(t('取消','Cancel'),editor),apply);
      body.append(footer);
      body.onsubmit=event=>{
        event.preventDefault();
        if(busy)return;
        const value=change?fresh.value:password.value;
        if(value!==repeat.value){
          status.textContent=t('两次输入的密码不一致。','The passwords do not match.');
          repeat.select();return;
        }
        busy=body.inert=true;
        void (value?rangePasswordVerifier(view,sheetId,value):Promise.resolve(undefined)).then(result=>{
          if(!body.isConnected)return;
          verifier=result;
          fresh.value=repeat.value=password.value='';
          done();
        }).catch((e: unknown)=>{status.textContent=e instanceof Error?e.message:String(e)})
          .finally(()=>{busy=body.inert=false});
      };
      screen('confirm',change?t('更改区域密码','Change Range Password'):t('确认密码','Confirm Password'),body,editor);
      (change?fresh:repeat).focus();
    };
    form.append(field(t('标题','Title'),name),element('span','',t('引用单元格','Refers to cells')),fieldLine);
    if(item?.verifier)form.append(button(t('密码…','Password…'),()=>confirm(true,editor)));
    else form.append(field(password.placeholder,password));
    const actions=element('div','allowed-actions');
    const apply=element('button','primary-button',t('确定','OK'));
    apply.type='submit';
    actions.append(button(t('取消','Cancel'),manager),apply);
    form.append(actions);
    form.onsubmit=event=>{
      event.preventDefault();
      const id=name.value.trim(),ranges=localRanges(refs.value);
      if(!id||!ranges||draft.some((other,i)=>index!==i&&other.name.toLowerCase()===id.toLowerCase())){
        status.textContent=t('请填写唯一标题和本工作表内的有效范围。','Enter a unique title and valid local ranges.');
        (ranges?name:refs).select();
        return;
      }
      const accept=()=>{
        const entry={name:id,ranges,verifier,securityDescriptors:item?.securityDescriptors,source:item?.source};
        if(item)draft[index]=entry;else draft.push(entry);
        draft.sort((a,b)=>a.name.localeCompare(b.name,app.language,{numeric:true}));
        selected=draft.indexOf(entry);
        manager();
      };
      if(password.value)confirm(false,accept);else accept();
    };
    editor();
  }
  const headers=element('div','allowed-columns');
  headers.append(element('span','',t('标题','Title')),element('span','',t('引用单元格','Refers to cells')));
  list.append(headers,rows);
  const sidebar=element('div','allowed-buttons');
  sidebar.append(add,modify,remove);
  if(manage)sidebar.append(go);
  const content=element('div','allowed-content');
  content.append(list,sidebar);
  const footer=element('div','allowed-actions');
  footer.append(protect,button(t('取消','Cancel'),()=>app.popups.close(true)),ok);
  root.append(element('div','',locked?t('保护期间只能查看和定位。','Unprotect the sheet to edit ranges.'):
    t('工作表受保护时使用密码取消锁定的区域','Ranges unlocked by a password when the sheet is protected')),content,footer);
  manager();
  app.popups.open(position,panel,true,true,'bottom',()=>signal.abort());
  window.addEventListener('keydown',e=>{
    if(e.key==='Escape'&&(back||busy)&&!panel.closest<HTMLElement>('.overlay-layer')?.hidden){
      e.preventDefault();e.stopImmediatePropagation();
      if(!busy)back?.();
    }
  },{capture:true,signal:signal.signal});
}
