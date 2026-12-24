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
import { type Check, finite, flag, list, optional, reader, shape, text } from '@mokrew/contracts/response-checks';
import {button,element} from '@mokrew/workbench/ui/elements';
import { officeLabel } from '@mokrew/workbench/ui/values';
import { optionalField, type Fields } from '@mokrew/contracts/field-values';
import {openPathPicker} from '@mokrew/workbench/ui/path-picker';
import type {Workbench} from '@mokrew/growth.web/ui/web';

type Source={id:string;revision:number;name:string;path?:string};
type Inventory={
  documentId:string;revision:number;digest:string;signed:boolean;
  fields:{id:string;name:string;type:string;pages:number[];readOnly:boolean;selectable:boolean;signatureStatus?:string}[];
  annotations:{id:string;page:number;subtype:string;locked:boolean;selectable:boolean}[];
};
type Report={policy:string;before:Inventory;after:Inventory};

const isSource = shape<Source>({id: text, revision: finite, name: text, path: optional(text)});
const isInventory = shape<Inventory>({
  documentId: text, revision: finite, digest: text, signed: flag,
  fields: list(shape({
    id: text, name: text, type: text, pages: list(finite), readOnly: flag,
    selectable: flag, signatureStatus: optional(text),
  })),
  annotations: list(shape({id: text, page: finite, subtype: text, locked: flag, selectable: flag})),
});
const isReport = shape<Report>({policy: text, before: isInventory, after: isInventory});

export async function showPdfFinalization(app:Workbench,scope:Fields&{workspace?:string},
    active:Source,signal:AbortSignal,draft:boolean){
  app.popups.closeAll();
  const t=(zh:string,en:string)=>officeLabel(app,[zh,en]);
  const title=t('文档定稿','Finalize document');
  const selection={...scope,id:active.id,revision:active.revision};
  const review=async<T>(content:Check<T>,plan?:Fields)=>{
    const read = reader(shape({ document: isSource, content }), 'PDF finalization');
    const result=read(await app.api('document.preview',
      {...selection,view:'finalization-review',...(plan?{plan}:{})},signal));
    signal.throwIfAborted();
    if(result.document.revision!==active.revision||result.document.id!==active.id)
      throw new Error(t('PDF 已修改，请重新预检。','The document changed. Review the copy again.'));
    return result.content;
  };
  const source=await review(isInventory);
  const dialog=element('dialog','pdf-table-editor pdf-finalization');
  dialog.setAttribute('aria-label',title);
  const close=()=>dialog.close();
  const summary=element('div','pdf-finalization-summary');
  summary.setAttribute('role','status');
  const items=element('div','pdf-finalization-items');
  const changes:HTMLInputElement[]=[];
  const instructions=source.signed?t('检测到签名记录。副本保留原始字节，不改写页面、字段或批注。签名有效性和证书信任请另行核实。',
    'This document contains signature records. The copy keeps the original bytes. Check signature validity and certificate trust separately.')
    :t('选择要固化的字段或批注。所选外观将成为页面内容，未选对象及正文保留原有编辑能力。此操作不签名、不脱敏，也不阻止后续修改。',
      'Choose fields and comments to bake into the page. Other content keeps its editing permissions. This does not sign, redact or prevent later changes.');
  dialog.append(element('h3','',title+' · '+active.name),element('p','muted',instructions));
  if(draft)dialog.append(element('p','pdf-finalization-draft',t('当前草稿未提交，预检保留草稿。请先提交或取消草稿，才能另存定稿副本。',
    'This draft has not been applied. Review leaves it intact. Apply or cancel the draft before saving a separate copy.')));
  const option=(id:string,kind:string,label:string,enabled:boolean)=>{
    const row=element('label','office-flatten-option');
    const check=element('input');
    check.type='checkbox';check.value=id;check.dataset.kind=kind;check.disabled=!enabled;
    check.setAttribute('aria-label',label);
    row.append(check,element('span','',label));
    items.append(row);changes.push(check);
  };
  if(source.fields.length)items.append(element('strong','',t('表单字段','Form fields')));
  for(const field of source.fields){
    const signed=field.signatureStatus==='signed';
    const state=field.type==='Sig'?(signed?t('已签字段','Signed field'):t('签名字段','Signature field')):
      field.readOnly?t('只读','Read-only'):t('表单字段','Form field');
    option(field.id,'field',field.name+' · '+state+' · '+t('页 ','Pages ')+field.pages.join(', ')+
      (field.selectable?'':t(' · 保留',' · Preserve')),field.selectable);
  }
  if(source.annotations.length)items.append(element('strong','',t('批注与页面对象','Annotations and page objects')));
  for(const item of source.annotations)option(item.id,'annotation',
    t('第 '+item.page+' 页','Page '+item.page)+' · '+item.subtype+' · '+item.id+
    (!item.selectable?t(' · 保留',' · Preserve'):''),item.selectable);
  const empty=!source.signed&&!changes.some(item=>!item.disabled);
  if(empty)items.append(element('p','muted',t('没有可单独固化的字段或批注。','There are no fields or annotations to flatten.')));
  const footer=element('div','pdf-table-actions');
  const cancel=button(t('取消','Cancel'),close);
  const check=button(t('预检定稿','Review copy'),()=>void inspect());
  const write=button(t('另存定稿副本','Save finalized copy'),()=>saveAs(),undefined,'primary-button');
  footer.append(cancel,check,write);
  dialog.append(items,summary,footer);
  let reviewed:Fields|undefined;
  const chosen=(kind:string)=>changes.filter(item=>item.dataset.kind===kind&&item.checked&&!item.disabled).map(item=>item.value);
  function clear(){
    reviewed=undefined;
    summary.textContent='';
    write.disabled=true;
    check.disabled=empty||!source.signed&&!changes.some(item=>item.checked&&!item.disabled);
  }
  items.addEventListener('change',clear);
  async function inspect(){
    if(check.disabled)return;
    check.disabled=true;write.disabled=true;items.inert=true;
    const plan={documentId:source.documentId,revision:source.revision,digest:source.digest,
      policy:source.signed?'preserve-signatures':'flatten',fieldIds:chosen('field'),annotationIds:chosen('annotation')};
    try{
      const {after}=await review(isReport,plan);
      if(!dialog.open)return;
      const fields=after.fields.filter(item=>item.type!=='Sig'&&!item.readOnly).map(item=>item.name);
      const signatures=after.fields.filter(item=>item.type==='Sig').length;
      const annotations=after.annotations.filter(item=>!item.locked&&item.subtype!=='Link');
      const note=source.signed?t('保留原签名及文件权限，所有原始字节保持不变。','Signature records, permissions and all bytes are preserved.')
        :t('固化 '+plan.fieldIds.length+' 个字段、'+plan.annotationIds.length+' 条批注。可填写字段 '+(fields.join('、')||'无')+
            '。保留 '+after.annotations.length+' 个页面对象，其中未锁定的非链接批注 '+annotations.length+' 条。保留 '+signatures+' 个签名字段，未新增签名。',
          'Flatten '+plan.fieldIds.length+' fields and '+plan.annotationIds.length+' annotations. Fillable fields '+(fields.join(', ')||'none')+
            '. Keep '+after.annotations.length+' page objects including '+annotations.length+' unlocked non-link annotations. Keep '+signatures+' signature fields. No signature added.');
      summary.textContent=note;reviewed=plan;write.disabled=draft;
    }catch(error){
      summary.textContent=error instanceof Error?error.message:String(error);
    }finally{check.disabled=false;items.inert=false}
  }
  function saveAs(){
    const plan=reviewed;
    if(!plan||write.disabled||signal.aborted)return;
    const name=active.name.replace(/\.pdf$/iu,'')+'-final.pdf';
    openPathPicker(app,{kind:'save',name,...optionalField('path', active.path),title:t('另存定稿副本','Save finalized copy'),
      ...optionalField('workspace', scope.workspace),accept:app.tr('save'),
      async confirm([path]){
        if(!dialog.open||plan!==reviewed||signal.aborted)throw new Error(t('请重新预检。','Review the copy again.'));
        await app.api('document.save',{...selection,path,plan,copy:'pdf-finalized',confirmed:true},signal);
      },accepted:()=>{close();app.alert(t('已保存独立定稿副本。','Finalized copy saved.'))}});
  }
  clear();
  signal.addEventListener('abort',close,{once:true});
  dialog.addEventListener('close',()=>{signal.removeEventListener('abort',close);dialog.remove()},{once:true});
  document.body.append(dialog);
  dialog.showModal();
}
