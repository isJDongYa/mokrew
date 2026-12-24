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
import { optionalField, object as obj, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import { cursor, type MenuAction } from '@mokrew/workbench/ui/elements';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import type { PdfSelection } from './pdf-selection.js';
import type { mountPdfReader } from './pdf-reader.js';
import { pdfEditableAnnotation } from './office-pdf-annotations.js';

export interface MenuHost {
  app: Workbench;
  documentRoot: HTMLElement;
  readonly document?: { id:string; revision:number; mode:string } | undefined;
  readonly page: number;
  readonly snapshot: Fields;
  readonly reader?: Pick<NonNullable<ReturnType<typeof mountPdfReader>>, 'contextWidget'|'contextImage'> | undefined;
  pageCaption(page:number): string;
  commandControl(tab:string, command:string): HTMLElement | undefined;
  apply(edit:PdfEdit): Promise<void>;
}
interface MenuActions {
  host: MenuHost;
  runCommand(tab:string, command:string): void;
  select(selection:PdfSelection): void;
  properties(field:boolean): void;
  replaceImage(page:number, image:Fields): void;
  cropImage(page:number, image:Fields): void;
}

export function createPdfContextMenu(actions: MenuActions) {
  const { host, select, properties } = actions;
  const { app, documentRoot } = host;
  const local = (caption: Caption) => officeLabel(app, caption);
  return (event:MouseEvent, target:Element) => {
    const state = host.document;
    if (state?.mode !== 'edit') return;
    const { id, revision } = state;
    const current = () => host.document?.id === id && host.document.mode === 'edit' && host.document.revision === revision;
    const form = host.reader?.contextWidget(target,event.clientX,event.clientY);
    const access = obj(host.snapshot.pdfAccess);
    if (form) {
      event.preventDefault();
      const {page,widget,field} = form;
      const editable = pdfEditableAnnotation(widget) && access.form !== false && field.terminal === true;
      select({page,field:{...field,widget},fieldWidgets:[{field,widget}]});
      const origin = cursor(event);
      const reason = editable ? text(field.alternateName ?? field.name) : local(['PDF 字段已锁定或文档限制编辑。',
        'The PDF field is locked or document permissions restrict editing.']);
      app.popups.menu(origin,[{
        label:local(['字段属性','Field properties']),icon:'sliders-horizontal',
        run:()=>{ if (current()) properties(true) },
      },{
        label:local(['编辑字段说明','Edit field description']),icon:'square-pen',separated:true,disabled:!editable,
        run:()=>app.form(origin,[{id:'description',label:local(['字段说明','Field description']),value:text(field.alternateName)}],
          async values=>{
            if (!current()) throw new Error(local(['PDF 已修改，请重新选择字段','The PDF changed. Select the field again.']));
            await host.apply({operation:'updateFormField',fieldId:pdfId(field.id),...optionalField('alternateName',values.description)});
          }),
      }],{caption:reason});
      return;
    }
    const picked = host.reader?.contextImage(target,event.clientX,event.clientY);
    if (picked) {
      const {page,image} = picked;
      const permitted = Boolean(Object.keys(obj(image.editTarget)).length && access.modify !== false
        && host.snapshot.pdfCertifiedAnnotationsOnly !== true);
      event.preventDefault();
      select({page,image});
      app.popups.menu(cursor(event),[{
        label:local(['替换图片','Replace image']),icon:'image-up',disabled:!permitted,
        run:()=>{ if (current()) actions.replaceImage(page,image) },
      },{
        label:local(['在页上裁剪图片','Crop image on page']),icon:'crop',disabled:!permitted || documentRoot.dataset.pdfTool !== 'content',
        run:()=>{ if (current()) actions.cropImage(page,image) },
      },{
        label:local(['属性窗格','Properties pane']),icon:'sliders-horizontal',separated:true,
        run:()=>{ if (current()) properties(false) },
      }],{...(!(permitted) && { caption: local(['此图片的绘制方式或文档权限限制了编辑。','The image drawing or document permissions restrict editing.']) })});
      return;
    }
    const page = Number(target.closest<HTMLElement>('.pdf-stage')?.dataset.page);
    if (page !== host.page || documentRoot.matches('[data-pdf-drawing],[data-pdf-pan]') ||
      !['general','content'].includes(documentRoot.dataset.pdfTool ?? 'general') ||
      target.closest('input,textarea,select,button,a,[contenteditable],.pdf-page-widget,.pdf-popup-note')) return;
    const menu:MenuAction[] = [];
    const add = (tab:string,command:string,icon:string,separated=false) => {
      const control = host.commandControl(tab,command);
      if (!(control instanceof HTMLButtonElement) || !control.dataset.officeCommand) return;
      menu.push({
        label:control.dataset.officeCommand,icon,disabled:control.disabled,separated,
        run:()=>{ if (current() && page === host.page) actions.runCommand(tab,command) },
      });
    };
    add('page','Page size','scaling');
    add('edit','Review and edit table','table-2',true);
    add('convert','Preview table conversion to Excel','table-2');
    if (!menu.length) return;
    event.preventDefault();
    app.popups.menu(cursor(event),menu,{caption:host.pageCaption(page)});
  };
}
