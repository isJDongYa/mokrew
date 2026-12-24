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
import { pdfId, type PdfEdit } from './pdf-edit.js';
import { element } from '@mokrew/workbench/ui/elements';
import { itemAt, numeric, object, records, stringValue } from '@mokrew/contracts/field-values';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import type {PdfPagePlacement} from './pdf-page-placement.js';
import {editablePdfField} from './office-pdf.js';

export function showPdfFillPlacement(app:Workbench,position:PdfPagePlacement,snapshot:Fields,date:boolean,apply:(edit:PdfEdit)=>Promise<void>){
  const {page,box,widgetId,anchor,signal}=position;
  const local=(zh:string,en:string)=>officeLabel(app,[zh,en]);
  const access=object(snapshot.pdfAccess);
  const target=widgetId?records(snapshot.formFields).find(item=>records(item.widgets).some(w=>w.id===widgetId)):undefined;
  const destinations=[
    ...(access.annotate===false?[]:[{value:'annotation',label:local('可移动的文字批注','Movable text annotation')}]),
    ...(access.modify===false||snapshot.pdfCertifiedAnnotationsOnly===true?[]:[{value:'content',label:local('页面正文','Page content')}]),
  ];
  if(widgetId ? (!target || target.type!=='Tx'||!editablePdfField(target)||access.form===false) : !destinations.length){
    anchor.remove();
    app.alert(widgetId?local('此处已有字段，请按原控件类型填写。','An existing field requires its own control.'):
      local('当前文档不允许在空白处写入。','This document does not allow additions.'));
    return;
  }
  const fields:Parameters<Workbench['form']>[1]=[];
  const current=new Date();
  const today=[current.getFullYear(),current.getMonth()+1,current.getDate()].map(n=>String(n).padStart(2,'0')).join('-');
  const fixed=stringValue(target?.dateFormat);
  if(!target)fields.push({id:'destination',label:local('写入位置','Write to'),value:itemAt(destinations, 0).value,options:destinations});
  fields.push({id:'text',label:date?local('本地日期','Local date'):local('填写文字','Text to fill'),
    type:date?'date':'text',value:date?today:stringValue(target?.value)});
  if(date)fields.push({id:'format',label:local('日期格式','Date format'),value:fixed||'yyyy-mm-dd',
    options:(fixed?[fixed]:['yyyy-mm-dd','mm/dd/yyyy','m/d/yyyy']).map(value=>({value,label:value}))});
  function display(value:string,format?:string){
    if(!date || !value || format==='yyyy-mm-dd')return value;
    const [year,month,day]=value.split('-');
    return format==='m/d/yyyy'?Number(month)+'/'+Number(day)+'/'+year:month+'/'+day+'/'+year;
  }
  const [x,y,right,top]=box;
  const dispose=()=>{anchor.remove();signal.removeEventListener('abort',dispose)};
  signal.addEventListener('abort',dispose,{once:true});
  app.pdfForm(anchor,fields,async values=>{
    const text=display(values.text??'',values.format);
    if(!text.trim())throw new Error(local('请输入内容。','Enter a value.'));
    if(target){
      if(numeric(target.maxLength)&&[...text].length>numeric(target.maxLength))throw new Error(local('内容超出字段上限。','Value exceeds the field limit.'));
      return apply({operation:'setFormFieldValue',fieldName:pdfId(target.name),value:text});
    }
    if(values.destination==='content')return apply({operation:'appendText',pageNumber:page,x,y:y+5,fontSize:12,text});
    await apply({operation:'addFreeTextAnnotation',pageNumber:page,x,y,width:right-x,height:top-y,text});
  },undefined,dispose,form=>{
    const summary=element('div','pdf-range-summary');
    summary.setAttribute('role','status');
    const update=()=>{
      const controls=[...form.querySelectorAll<HTMLInputElement|HTMLSelectElement>('input,select')];
      const settings=Object.fromEntries(fields.map((f,i)=>[f.id,itemAt(controls, i).value]));
      const destination=target ? local('写入字段 ','Write to field ')+target.name
        : destinations.find(entry=>entry.value===settings.destination)?.label;
      summary.textContent=local('第 ','Page ')+page+local(' 页','')+' · '+destination+'\n'+display(settings.text??'',settings.format);
    };
    form.prepend(summary);form.addEventListener('input',update);form.addEventListener('change',update);update();
  });
}
