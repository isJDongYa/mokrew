import { button, element, field, input } from './dom.js';
import { numeric, object, officeLabel, records, stringValue } from './office-ribbon.js';
import type { Caption, Fields } from './office-ribbon.js';
import { pdfAnnotationColor, pdfAnnotationUpdateOperation, pdfEditableAnnotation } from './office-pdf-annotations.js';
import type { PdfSelection } from './office-workbench.js';
import type { Workbench } from './web.js';

type Edit = (edit: Fields) => Promise<void>;

function colorHex(value: unknown, fallback: string): string {
  return Array.isArray(value) && value.length === 3 && value.every(Number.isFinite)
    ? '#' + value.map(component => Math.round(Math.min(1, Math.max(0, component)) * 255).toString(16).padStart(2, '0')).join('')
    : fallback;
}
const rgb = (hex: string) => [1, 3, 5].map(offset => parseInt(hex.slice(offset, offset + 2), 16) / 255);
const round = (value: unknown) => String(Math.round(numeric(value) * 100) / 100);

export function pdfObjectProperties(app: Workbench, selection: PdfSelection, edit: Edit): HTMLElement | undefined {
  const local = (caption: Caption) => officeLabel(app, caption);
  const panel = element('section', 'pdf-object-properties');
  const action = (operation: string, details: Fields) => app.act(() => edit({ operation, ...details, pageNumber: selection.page }));
  function caption(values: Caption) {
    panel.setAttribute('aria-label', local(values));
    panel.append(element('h4', '', local(values)));
  }
  function numberField(name: Caption, current: unknown, write: (value: number) => void, min?: number, max?: number) {
    const label = local(name);
    const control = input(label, current === undefined ? '' : round(current), 'number');
    control.step = 'any';
    if (min !== undefined) control.min = String(min);
    if (max !== undefined) control.max = String(max);
    control.addEventListener('change', () => {
      if (control.value !== '' && control.reportValidity() && Number.isFinite(control.valueAsNumber)) write(control.valueAsNumber);
    });
    panel.append(field(label, control));
  }
  function colorField(name: Caption, current: unknown, fallback: string, write: (value: number[]) => void) {
    const label = local(name);
    const control = input(label, colorHex(current, fallback), 'color');
    control.addEventListener('change', () => write(rgb(control.value)));
    panel.append(field(label, control));
  }

  const selectedField = selection.field;
  if (selectedField && typeof selectedField.ref === 'string' && typeof selectedField.id === 'string'
      && selectedField.terminal === true && ['Tx','Ch','Btn'].includes(stringValue(selectedField.type))) {
    caption(['表单字段属性', 'Form field properties']);
    const fieldId = selectedField.id;
    const description = local(['字段说明','Field description']);
    const current = stringValue(selectedField.alternateName);
    const control = input(description,current);
    control.addEventListener('change', () => {
      if (control.value !== current) action('updateFormField',{fieldId,alternateName:control.value});
    });
    panel.append(field(description,control));
    const selectedWidget = object(selectedField.widget);
    const widget = pdfEditableAnnotation(selectedWidget) && records(selectedField.widgets).find(candidate =>
      candidate.id === selectedWidget.id && candidate.pageNumber === selection.page && typeof candidate.ref === 'string');
    const rect = widget && Array.isArray(widget.rect) && widget.rect.length === 4 && widget.rect.every(Number.isFinite)
      ? widget.rect as [number,number,number,number] : undefined;
    if (widget && rect) {
      const [left,bottom,right,top] = rect;
      const width = right - left, height = top - bottom;
      if (width > 0 && height > 0) {
        const sized = (width:number,height:number) => action('updateFormField',{fieldId,widgetId:widget.id,width,height});
        numberField(['字段宽度（页面单位）','Field width (page units)'],width,newWidth=>sized(newWidth,height),.01);
        numberField(['字段高度（页面单位）','Field height (page units)'],height,newHeight=>sized(width,newHeight),.01);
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
    families.addEventListener('change', () => { if (families.value) setStyle({family:families.value}); });
    panel.append(field(fontLabel, families));
    numberField(['字号（pt）','Font size (pt)'], run.fontSize, size => setStyle({size}), 1, 300);
    colorField(['文字颜色','Text color'], appearance.color, '#000000', color => setStyle({color}));
    const styles = element('div', 'pdf-object-property-buttons');
    for (const [key, label, icon] of [
      ['bold',['粗体','Bold'],'bold'], ['italic',['斜体','Italic'],'italic'],
      ['underline',['下划线','Underline'],'underline'], ['strike',['删除线','Strikethrough'],'strikethrough'],
    ] as const) {
      const active = appearance[key] === true;
      const control = button(local(label), () => setStyle({[key]:!active}), icon);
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
  const imageTarget = object(image?.editTarget);
  const placement = object(image?.editablePlacement);
  if (image && typeof image.name === 'string' && Object.keys(imageTarget).length && numeric(placement.width) > 0) {
    caption(['图片属性', 'Image properties']);
    const details = {target:imageTarget,imageName:image.name};
    const place = (change:Fields) => action('setImagePlacement',{...details,...placement,...change});
    numberField(['横向位置（pt）','Horizontal position (pt)'], placement.x, x=>place({x}));
    numberField(['纵向位置（pt）','Vertical position (pt)'], placement.y, y=>place({y}));
    numberField(['图片宽度（pt）','Image width (pt)'], placement.width, width=>place({width}), .01);
    numberField(['图片高度（pt）','Image height (pt)'], placement.height, height=>place({height}), .01);
    numberField(['旋转（°）','Rotation (°)'], placement.rotation ?? 0, rotation=>place({rotation}));
    numberField(['图片不透明度（%）','Image opacity (%)'], Number(image.opacity ?? 1)*100,
      opacity=>action('setImageOpacity',{...details,opacity:opacity/100}), 0, 100);
    panel.append(button(local(['水平翻转','Flip horizontally']),()=>place({flipX:placement.flipX!==true}),'flip-horizontal'));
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
