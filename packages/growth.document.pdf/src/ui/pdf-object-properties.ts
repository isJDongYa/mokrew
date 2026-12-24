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
import { isBox } from '@mokrew/contracts/pdf-values';
import type { PdfSelection } from './pdf-selection.js';
import { button, element, field, input } from '@mokrew/workbench/ui/elements';
import { numbers, isList, numeric, object, records, stringValue } from '@mokrew/contracts/field-values';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import { pdfAnnotationColor, pdfAnnotationUpdateOperation, pdfEditableAnnotation } from './office-pdf-annotations.js';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import { pdfNativeEditNotice } from './pdf-inline-text.js';
import { pdfNumberProperty } from './pdf-number-property.js';

type Edit = (edit: Fields) => Promise<void>;

function colorHex(value: unknown, fallback: string): string {
  return numbers(value) && value.length === 3
    ? '#' + value.map(component => Math.round(Math.min(1, Math.max(0, component)) * 255).toString(16).padStart(2, '0')).join('')
    : fallback;
}
const rgb = (hex: string) => [1, 3, 5].map(offset => parseInt(hex.slice(offset, offset + 2), 16) / 255);
const round = (value: unknown) => String(Math.round(numeric(value) * 100) / 100);

export function pdfObjectProperties(app: Workbench, selection: PdfSelection, edit: Edit, unit:number,
  replaceImage?: (anchor:HTMLElement,page:number,image:Fields)=>void): HTMLElement | undefined {
  const local = (caption: Caption) => officeLabel(app, caption);
  const panel = element('section', 'pdf-object-properties');
  const action=(operation:string,details:Fields)=>edit({operation,...details,pageNumber:selection.page});
  function caption(values: Caption) {
    panel.setAttribute('aria-label', local(values));
    panel.append(element('h4', '', local(values)));
  }
  function note(values:Caption) {
    panel.append(element('p','pdf-object-property-note',local(values)));
  }
  function numberField(name:Caption,current:unknown,write:(value:number)=>Promise<void>,min?:number,max?:number) {
    panel.append(pdfNumberProperty(app,local(name),current===undefined?'':round(current),write,min,max));
  }
  function colorField(name: Caption, current: unknown, fallback: string, write: (value: number[]) => Promise<void>) {
    const label = local(name);
    const control = input(label, colorHex(current, fallback), 'color');
    control.addEventListener('change',()=>app.act(()=>write(rgb(control.value))));
    panel.append(field(label, control));
  }

  const selectedField = selection.field;
  if (selectedField && typeof selectedField.ref === 'string' && typeof selectedField.id === 'string'
      && selectedField.terminal === true && ['Tx','Ch','Btn'].includes(stringValue(selectedField.type))) {
    caption(['表单字段属性', 'Form field properties']);
    if (selection.fieldWidgets && selection.fieldWidgets.length>1) {
      const name=stringValue(selectedField.name);
      note(['主字段 · '+name,'Primary field · '+name]);
      const widgets=selection.fieldWidgets;
      const mixed=new Set(widgets.map(({field})=>[field.type,field.flags,field.defaultAppearance,field.maxLength].join('/'))).size>1;
      const count=widgets.length;
      note([count+' 个控件 · '+(mixed?'混合属性':'相同输入属性')+' · 共同操作为对齐、分布和独立复制。下方属性仅修改主字段。',
        count+' widgets · '+(mixed?'Mixed properties':'Matching input settings')+' · Align, distribute or copy together. Properties below edit the primary field only.']);
    }
    const count=records(selectedField.widgets).length;
    if(count>1)note(['共享值 · '+count+' 个控件。复制为独立字段可分别填写。','Shared value · '+count+' widgets. Duplicate as a separate field to fill independently.']);
    const identity=element('dl','pdf-field-identity');
    const display=(value:unknown)=>value==null ? '—' : isList(value) ? value.join(', ') : String(value);
    const secret=selectedField.type==='Tx' && (numeric(selectedField.flags)&8192)!==0;
    for (const [name,value] of [
      [local(['字段名','Field name']),display(selectedField.name)],
      [local(['当前值','Current value']),secret ? '••••' : display(selectedField.value)],
      [local(['默认值','Default value']),secret ? '••••' : display(selectedField.defaultValue)],
    ] as const) identity.append(element('dt','',name),element('dd','',value));
    panel.append(identity);
    const fieldId = selectedField.id;
    const description = local(['字段说明','Field description']);
    const current = stringValue(selectedField.alternateName);
    const control = input(description,current);
    control.addEventListener('change', () => {
      if (control.value!==current) app.act(()=>action('updateFormField',{fieldId,alternateName:control.value}));
    });
    panel.append(field(description,control));
    const selectedWidget = object(selectedField.widget);
    const widget = pdfEditableAnnotation(selectedWidget) && records(selectedField.widgets).find(candidate =>
      candidate.id === selectedWidget.id && candidate.pageNumber === selection.page && typeof candidate.ref === 'string');
    const rect = widget && isBox(widget.rect)
      ? widget.rect : undefined;
    if (widget && rect) {
      const [left,bottom,right,top] = rect;
      const width = right - left, height = top - bottom;
      if (width > 0 && height > 0) {
        note(['坐标沿 PDF 页面原始 X/Y 轴计算，原点为页面坐标 (0, 0)。','Coordinates use the PDF page’s original X/Y axes and origin (0, 0).']);
        const geometry=(change:Fields)=>action('updateFormField',{fieldId,widgetId:widget.id,x:left,y:bottom,width,height,...change});
        numberField(['字段左位置（页面单位）','Field left position (page units)'],left,x=>geometry({x}));
        numberField(['字段下位置（页面单位）','Field bottom position (page units)'],bottom,y=>geometry({y}));
        numberField(['字段宽度（页面单位）','Field width (page units)'],width,width=>geometry({width}),.01);
        numberField(['字段高度（页面单位）','Field height (page units)'],height,height=>geometry({height}),.01);
      }
    }
    return panel;
  }

  const annotation = selection.annotation;
  if (annotation && typeof annotation.id === 'string' && pdfEditableAnnotation(annotation) && annotation.subtype !== 'FileAttachment') {
    const operation = pdfAnnotationUpdateOperation(stringValue(annotation.subtype));
    const color = pdfAnnotationColor(annotation.color);
    const opacity = annotation.opacity;
    const hasOpacity = typeof opacity === 'number' && Number.isFinite(opacity) && opacity >= 0 && opacity <= 1;
    if (operation && (color || hasOpacity)) {
      caption(['批注属性','Annotation properties']);
      const details = {annotationId:annotation.id};
      if (color) colorField(['批注颜色','Annotation color'],annotation.color,color,
        value=>action(operation,{...details,color:value}));
      if (hasOpacity) numberField(['批注不透明度（%）','Annotation opacity (%)'],opacity*100,
        value=>action(operation,{...details,opacity:value/100}),0,100);
      return panel;
    }
  }

  const run = selection.text;
  const target = object(run?.editTarget);
  const restriction=pdfNativeEditNotice(run);
  if (restriction && typeof run?.text==='string') {
    caption(['文字属性', 'Text properties']);
    panel.append(element('p','pdf-object-property-note',local(restriction)));
    return panel;
  }
  if (run && typeof run.text === 'string' && run.text && Object.keys(target).length && !run.ocrBlock
      && (!selection.selectedText || selection.textRange)) {
    caption(['文字属性', 'Text properties']);
    const appearance = object(run.editorAppearance);
    const {start, end} = selection.textRange ?? {start:0, end:run.text.length};
    const setStyle = (style: Fields) => action('setTextStyle', {target,start,end,style});
    const fontLabel = local(['字体系列', 'Font family']);
    const families = element('select');
    const name = stringValue(appearance.fontName ?? run.fontName);
    families.setAttribute('aria-label', fontLabel);
    if (name) families.title = name;
    families.append(new Option(name || local(['原字体', 'Original font']), ''),
      ...['Helvetica','Times','Courier'].map(family => new Option(family, family)));
    families.addEventListener('change',()=>{if(families.value) app.act(()=>setStyle({family:families.value}))});
    panel.append(field(fontLabel, families));
    numberField(['字号（pt）','Font size (pt)'], run.fontSize, size => setStyle({size}), 1, 300);
    colorField(['文字颜色','Text color'], appearance.color, '#000000', color => setStyle({color}));
    const styles = element('div', 'pdf-object-property-buttons');
    for (const [key, label, icon] of [
      ['bold',['粗体','Bold'],'bold'], ['italic',['斜体','Italic'],'italic'],
      ['underline',['下划线','Underline'],'underline'], ['strike',['删除线','Strikethrough'],'strikethrough'],
    ] as const) {
      const active = appearance[key] === true;
      const control=button(local(label),()=>app.act(()=>setStyle({[key]:!active})),icon);
      control.setAttribute('aria-pressed', String(active));
      styles.append(control);
    }
    panel.append(styles);
    numberField(['字符间距（pt）','Character spacing (pt)'], appearance.spacing, spacing => setStyle({spacing}), -50, 50);
    numberField(['文字不透明度（%）','Text opacity (%)'], (Number(appearance.opacity ?? 1))*100,
      opacity => setStyle({opacity:opacity/100}), 0, 100);
    return panel;
  }

  const image = selection.image;
  if (image && object(image.replacementTarget).nodeId && replaceImage) {
    caption(['嵌套图片','Nested image']);
    note(['仅替换当前实例。其他位置继续使用原图。','Replace this occurrence only. Other placements keep the original image.']);
    panel.append(button(local(['替换图片','Replace image']),event=>
      event.currentTarget instanceof HTMLElement && replaceImage(event.currentTarget,selection.page,image),'image-up'));
    return panel;
  }
  const imageTarget = object(image?.editTarget);
  const placement = object(image?.editablePlacement);
  if (image && typeof image.name === 'string' && Object.keys(imageTarget).length && numeric(placement.width) > 0) {
    caption(['图片属性', 'Image properties']);
    note(['X/Y 从内容流的 PDF 坐标 (0, 0) 量起，指图片旋转前的左下角。视图旋转不改变这些数值。',
      'X/Y measure from the PDF content stream origin (0, 0) to the image’s lower-left corner before its own rotation. Rotating the view leaves these values fixed.']);
    const details = {target:imageTarget,imageName:image.name};
    const place = (change:Fields) => action('setImagePlacement',{...details,...placement,...change});
    numberField(['横向位置（pt）','Horizontal position (pt)'], numeric(placement.x)*unit, x=>place({x:x/unit}));
    numberField(['纵向位置（pt）','Vertical position (pt)'], numeric(placement.y)*unit, y=>place({y:y/unit}));
    numberField(['图片宽度（pt）','Image width (pt)'], numeric(placement.width)*unit, width=>place({width:width/unit}), .01*unit);
    numberField(['图片高度（pt）','Image height (pt)'], numeric(placement.height)*unit, height=>place({height:height/unit}), .01*unit);
    numberField(['旋转（°）','Rotation (°)'], placement.rotation ?? 0, rotation=>place({rotation}));
    numberField(['图片不透明度（%）','Image opacity (%)'], Number(image.opacity ?? 1)*100,
      opacity=>action('setImageOpacity',{...details,opacity:opacity/100}), 0, 100);
    panel.append(button(local(['水平翻转','Flip horizontally']),()=>app.act(()=>place({flipX:placement.flipX!==true})),'flip-horizontal'));
    if (replaceImage) panel.append(button(local(['替换图片','Replace image']),event=>
      event.currentTarget instanceof HTMLElement && replaceImage(event.currentTarget,selection.page,image),'image-up'));
    return panel;
  }

  if (selection.form?.editableFill) {
    caption(['图形属性','Graphic properties']);
    colorField(['填充颜色','Fill color'], selection.form.fillColor, '#5e97e6',
      fillColor => action('setFormInstanceFill',{target:selection.form,fillColor}));
    return panel;
  }
  return undefined;
}
