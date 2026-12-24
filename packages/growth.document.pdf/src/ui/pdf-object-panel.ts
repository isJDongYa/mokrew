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
import { button, element, field } from '@mokrew/workbench/ui/elements';
import { itemAt, object, stringValue } from '@mokrew/contracts/field-values';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { PdfObjectPick, PdfPickBox } from './pdf-object-picks.js';
import type { Workbench } from '@mokrew/growth.web/ui/web';

const svgNamespace='http://www.w3.org/2000/svg';

export function pdfObjectClipOverlay(item:PdfObjectPick,width:number,height:number): SVGSVGElement {
  const overlay=document.createElementNS(svgNamespace,'svg');
  overlay.classList.add('pdf-object-clip-overlay');
  overlay.setAttribute('aria-hidden','true');
  overlay.setAttribute('viewBox','0 0 '+width+' '+height);
  overlay.setAttribute('preserveAspectRatio','none');
  function rect(box:PdfPickBox,kind:string): SVGRectElement {
    const outline=document.createElementNS(svgNamespace,'rect');
    outline.dataset.kind=kind;
    outline.setAttribute('x',String(box[0]));
    outline.setAttribute('y',String(height-box[3]));
    outline.setAttribute('width',String(box[2]-box[0]));
    outline.setAttribute('height',String(box[3]-box[1]));
    return outline;
  }
  overlay.append(rect(item.originalBounds,'original'));
  const commands=['M','L','C','Z'];
  for (const clip of item.clips) {
    const geometry: string[]=[];
    for (let index=0;index<clip.points.length;) {
      const op=itemAt(clip.points, index++);
      const length=op===3 ? 0 : op===2 ? 6 : 2;
      geometry.push(commands[op]+clip.points.slice(index,index+length).join(' '));
      index+=length;
    }
    const path=document.createElementNS(svgNamespace,'path');
    path.dataset.kind='clip';
    path.setAttribute('d',geometry.join(' '));
    const [a,b,c,d,x,y]=clip.transform;
    path.setAttribute('transform','matrix('+[a,-b,c,-d,x,height-y].join(' ')+')');
    overlay.append(path);
  }
  if (!item.transparent) overlay.append(rect(item.bounds,'visible'));
  return overlay;
}

export function mountPdfObjectPanel(app:Workbench,parent:HTMLElement,options:{
  page:number; total:number; objects:PdfObjectPick[]; current?:string; clips:boolean;
  jump:(page:number)=>void; select:(key:string)=>void; toggleClips:()=>void; close:()=>void;
}): void {
  const local=(zh:string,en:string)=>officeLabel(app,[zh,en]);
  const panel=element('section','pdf-object-panel');
  const title=local('页面对象','Page objects');
  panel.setAttribute('aria-label',title);
  const header=element('header');
  const page=element('select');
  const pageLabel=local('物理页','Physical page');
  page.setAttribute('aria-label',pageLabel);
  for (let number=1; number<=options.total; number++) page.append(new Option(String(number),String(number)));
  page.value=String(options.page);
  page.addEventListener('change',()=>options.jump(Number(page.value)));
  header.append(field(pageLabel,page),button(local('关闭对象列表','Close object list'),options.close,'x'));
  panel.append(header);
  const selected=options.objects.find(item=>item.key===options.current);
  const toggle=button(local('显示裁切边界','Show clipping outlines'),options.toggleClips,'crop');
  toggle.disabled=!selected;
  toggle.setAttribute('aria-pressed',String(options.clips));
  panel.append(toggle);
  if (selected && options.clips) {
    const legend=element('div','pdf-object-clip-legend');
    for (const [kind,label] of [['original',local('原始边框','Original bounds')],['clip',local('裁切路径','Clipping path')],
      ['visible',local('可见范围','Visible bounds')]] as const) {
      if (kind==='clip' && !selected.clips.length) continue;
      if (kind==='visible' && selected.transparent) continue;
      const key=element('span','',label);
      key.dataset.kind=kind;
      legend.append(key);
    }
    panel.append(legend);
  }
  const resourceKey=(item:PdfObjectPick)=>item.kind==='image' ? stringValue(item.value.resourceId)
    : item.kind==='form' && typeof item.value.formObjectNumber==='number' ? `form:${item.value.formObjectNumber}:${item.value.formGenerationNumber ?? 0}` : '';
  const resourceCounts=new Map<string,number>();
  for (const item of options.objects) {
    const key=resourceKey(item);
    if (key) resourceCounts.set(key,(resourceCounts.get(key) ?? 0)+1);
  }
  const categories=[['image',local('图片','Images')],['form',local('复用图形','Form XObjects')],['path',local('矢量路径','Vector paths')]] as const;
  for (const [kind,label] of categories) {
    const items=options.objects.filter(item=>item.kind===kind);
    if (!items.length) continue;
    const details=element('details');
    details.open=true;
    details.append(element('summary','',label+' · '+items.length));
    for (const [index,item] of items.entries()) {
      const name=stringValue(item.value.name ?? item.value.formName) || label;
      const caption=name+' · '+(index+1);
      const row=button(caption,()=>options.select(item.key),undefined,'pdf-object-row');
      row.dataset.pdfObjectKey=item.key;
      if (item.key===options.current) row.setAttribute('aria-current','true');
      const editable=kind==='image' ? Boolean(object(item.value.editTarget ?? item.value.replacementTarget).nodeId)
        : kind==='form' ? item.value.editableFill===true : item.value.vectorLayer===true && !item.clips.length;
      const shared=resourceCounts.get(resourceKey(item)) ?? 1;
      const scope=shared<=1 ? '' : kind==='image' ? local('本页共用图片资源 · '+shared+' 个实例','Shared image resource · '+shared+' instances on this page')
        : local('本页共用 Form 资源 · '+shared+' 个实例','Shared Form resource · '+shared+' instances on this page');
      const level=typeof item.value.paintOrder==='number' ? local('绘制顺序 ','Paint order ')+item.order : '';
      row.dataset.pdfObjectKind=kind;
      row.dataset.pdfObjectAccess=editable?'editable':'locate';
      row.replaceChildren(element('span','',caption),element('span','muted',
        [item.transparent?local('完全透明','Fully transparent'):local('可见','Visible'),
          editable?local('可编辑','Editable'):local('仅可定位','Locate only'),scope,level].filter(Boolean).join(' · ')));
      details.append(row);
    }
    panel.append(details);
  }
  if (!options.objects.length) panel.append(element('span','muted',local('当前页没有可定位的图形对象。','No graphics are available to locate on this page.')));
  parent.append(panel);
}
