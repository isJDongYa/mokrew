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
import { object, isList } from '@mokrew/contracts/field-values';
import type { PdfSelection } from './pdf-selection.js';
import { button, element } from '@mokrew/workbench/ui/elements';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { PdfCanvasTool } from './pdf-reader.js';

type Fields = Record<string,unknown>;
type Label = (caption:Caption)=>string;

export function placePdfTextTools(toolbar:HTMLElement,viewport:HTMLElement,rects:DOMRect[]):boolean {
  const bounds=viewport.getBoundingClientRect();
  const selected=rects.filter(rect=>rect.width && rect.height
    && rect.bottom>=bounds.top && rect.top<=bounds.bottom && rect.right>=bounds.left && rect.left<=bounds.right);
  const first=selected[0];
  if (!first) return false;
  const view=toolbar.getBoundingClientRect();
  const x=Math.max(bounds.left+5,Math.min(first.left,bounds.right-view.width-7));
  const sideY=Math.max(bounds.top+5,Math.min(first.top,bounds.bottom-view.height-5));
  const placements:[number,number][]=[[x,first.top-view.height-8],[first.right+8,sideY],[first.left-view.width-8,sideY],[x,first.bottom+8]];
  const position=placements.find(([left,top])=>left>=bounds.left+4 && top>=bounds.top+4
    && left+view.width<=bounds.right-4 && top+view.height<=bounds.bottom-4
    && !selected.some(rect=>rect.left<left+view.width && rect.right>left && rect.bottom>top && rect.top<top+view.height));
  if (!position) return false;
  toolbar.style.left=position[0]+'px';
  toolbar.style.top=position[1]+'px';
  return true;
}

function pdfPictureCaption(image:Fields,label:Label):string {
  const position=object(image.editablePlacement);
  const opacity=Math.round(Number(image.opacity??1)*100);
  const angle=Number(Number(position.rotation??0).toFixed(2));
  return [angle+'°',position.flipX?label(['已水平翻转','Flipped horizontally']):label(['未翻转','Unflipped']),
    label(['不透明度 ','Opacity '])+opacity+'%',String(image.name??'')].filter(Boolean).join(' · ');
}

export function pdfRunCaption(run:Fields, label:Label):string {
  const style=object(run.editorAppearance);
  const color=isList(style.color) && style.color.length===3
    ? '#'+style.color.map(c=>Math.round(Math.min(1,Math.max(0,Number(c)))*255).toString(16).padStart(2,'0')).join('').toUpperCase() : '';
  return [String(style.fontName ?? run.fontName ?? '').replace(/^[A-Z]{6}\+/u,''),
    style.bold && label(['粗体','Bold']),style.italic && label(['斜体','Italic']),
    run.fontSize && Number(Number(run.fontSize).toFixed(2))+' pt',color].filter(Boolean).join(' · ');
}

// Keep the exit actions outside the overflow area, including while the ribbon is folded.
export function createPdfContext(label:Label) {
  const root=element('div','pdf-context');
  root.hidden=true;
  root.setAttribute('role','toolbar');
  root.setAttribute('aria-label',label(['PDF 当前工具','Active PDF tool']));
  const title=element('strong','pdf-context-title');
  title.setAttribute('role','status');
  const common=element('div','pdf-context-common');
  const details=element('div','pdf-context-details');
  const summary=element('span','pdf-context-summary');
  const settings=element('div','pdf-context-settings');
  const draft=element('div','pdf-context-draft');
  const finish=element('div','pdf-context-finish');
  const more=button(label(['更多当前工具','More tool options']),()=>{
    const open=root.toggleAttribute('data-expanded');
    more.setAttribute('aria-expanded',String(open));
    if (open) Array.from(details.querySelectorAll<HTMLElement>('button:enabled,select:enabled,input:enabled'))
      .find(control=>control.getClientRects().length)?.focus({preventScroll:true});
    else restore();
  },'ellipsis');
  more.setAttribute('aria-expanded','false');
  root.addEventListener('keydown',event=>{
    if (event.key!=='Escape'||event.defaultPrevented) return;
    event.preventDefault();
    event.stopPropagation();
    collapse();
    restore();
  });
  function collapse() {
    root.removeAttribute('data-expanded');
    more.setAttribute('aria-expanded','false');
  }
  let restore=()=>{};
  details.append(summary,settings,draft);
  root.append(common,title,details,more,finish);
  function update(tool:PdfCanvasTool, selection:PdfSelection|undefined, drawing:string|undefined, cropping:boolean, placement?:Caption, resizable=false) {
    const writing=draft.childElementCount>0;
    const text=selection?.text;
    const image=selection?.image;
    const caption:Caption=writing ? ['文字编辑','Edit text'] : cropping ? ['裁剪图片','Crop image']
      : drawing==='text-area' ? ['放置正文','Place text'] : drawing ? placement ?? ['放置工具','Placement']
      : tool==='form' ? ['设计字段','Design fields'] : tool==='fill' ? ['填写表单','Fill form']
      : tool==='annotation' ? ['批注','Comment'] : tool==='link' ? ['编辑链接','Edit links']
      : tool==='redaction' ? ['遮盖标记','Redactions']
      : image ? ['图片编辑','Edit image'] : text ? ['文字对象','Text object']
      : tool==='content' ? ['编辑内容','Edit content'] : ['选择对象','Select object'];
    const name=label(caption);
    if(title.textContent!==name) { title.textContent=name;collapse() }
    root.dataset.tool=tool;
    summary.textContent=writing ? '' : drawing==='text-area' ? label(['单击空白处添加正文，单击原文可改字','Click blank space to add text or existing text to edit'])
      : drawing ? label(drawing==='annotation-point' ? ['单击放置批注 · Esc 取消','Click to place a comment · Esc cancels']
        : drawing==='annotation-area' ? ['拖框放置批注 · Esc 取消','Drag a comment box · Esc cancels']
        : drawing==='image-point' ? resizable ? ['单击放置或拖框定尺寸 · Esc 取消','Click to place or drag to size · Esc cancels']
          : ['单击放置图片 · Esc 取消','Click to place an image · Esc cancels']
        : ['Esc 取消当前操作','Esc cancels the current action']) : tool==='form'||tool==='fill' ? String(selection?.field?.name ?? '')
      : tool==='annotation'||tool==='link' ? String(selection?.annotation?.contents ?? '')
      : tool==='content'||tool==='general' ? text ? pdfRunCaption(text,label) : image ? pdfPictureCaption(image,label) : '' : '';
  }
  return {root,common,details,summary,settings,draft,finish,update,collapse,
    focusTarget:(focus:()=>void)=>{restore=focus}};
}

export type PdfContext=ReturnType<typeof createPdfContext>;
