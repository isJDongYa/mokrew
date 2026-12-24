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
import { attachmentThumbnail } from '@mokrew/document/ui/office-attachment-thumbnail';
import { element } from '@mokrew/workbench/ui/elements';
import { optionalField, itemAt, numeric, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { Caption } from '@mokrew/workbench/ui/values';
import { wordSplitButton } from './word-split-button.js';
import type { WordWorkbench } from './word-workbench.js';
import type { OfficeFile } from '@mokrew/document/ui/office-workbench';

const fallbackFormats = ['png', 'jpg', 'jpeg', 'gif'];
const inserted: Caption = ['插入附件', 'Insert attachment'];
const replace: Caption = ['替换对象后备图', 'Replace object fallback image'];

export function renderWordEmbeddedObject(object: Fields, image: (resource: string) => HTMLImageElement,
  local: (label: Caption) => string): HTMLElement {
  const label = stringValue(object.name || object.programId) || local(['嵌入对象', 'Embedded object']);
  const preview = stringValue(object.previewResourceId);
  const surface = element('span', 'word-embedded-object');
  surface.title = label;
  surface.dataset.wordEmbeddedObject = stringValue(object.drawingId ?? object.id);
  if (preview) {
    const picture = image(preview);
    picture.alt = label;
    const width = numeric(object.width);
    const height = numeric(object.height);
    if (width > 0) picture.style.inlineSize = width + 'pt';
    if (height > 0) picture.style.blockSize = height + 'pt';
    surface.append(picture);
  } else surface.append(element('span', 'word-embedded-label', label));
  return surface;
}

const objectTitle: Caption = ['插入对象','Insert object'];
const plainFiles = ['txt','csv','tsv'];

function filePreview(file: Pick<OfficeFile,'name'|'base64'>, content: boolean) {
  let text = '';
  if (content && plainFiles.includes(file.name.split('.').at(-1)?.toLowerCase() ?? '')) {
    const data = Uint8Array.from(atob(file.base64.slice(0,4096)),c=>c.charCodeAt(0));
    text = new TextDecoder().decode(data).trim().split(/[\r\n]/u)[0]?.trim() ?? '';
  }
  return { fileName: 'attachment-preview.png', mimeType: 'image/png' as const,
    base64:attachmentThumbnail(text || file.name, content ? 'note' : 'document') };
}

function objectDialog(view: WordWorkbench, anchor: HTMLElement, afterParagraphId?: string) {
  const {tools} = view;
  const choice=(value:string, title:Caption)=>({value,label:tools.label(title)});
  const fresh = {id:'source',value:'new'};
  tools.app.form(anchor.getBoundingClientRect(), [
    {id:'source',label:tools.label(['来源','Source']),value:'new',options:[
      choice('new',['新建','Create new']),choice('file',['来自文件','From file'])]},
    {id:'type',label:tools.label(['对象类型','Object type']),value:'txt',enabledWhen:fresh,options:[
      choice('txt',['纯文本 (.txt)','Plain text (.txt)']),choice('csv',['逗号分隔值 (.csv)','Comma-separated values (.csv)'])]},
    {id:'name',label:tools.label(['文件名','File name']),value:tools.label(['记录','Record']),enabledWhen:fresh},
    {id:'body',label:tools.label(['内容','Content']),type:'textarea',enabledWhen:fresh},
    {id:'display',label:tools.label(['显示方式','Display as']),value:'icon',options:[
      choice('icon',['图标和文件名','Icon and file name']),choice('content',['首行文字预览','First line of text'])]},
    {id:'binding',label:tools.label(['文件关系','File relationship']),value:'embed',enabledWhen:{id:'source',value:'file'},
      options:[choice('embed',['嵌入副本','Embed a copy']),choice('link',['链接到本地文件','Link to local file'])]},
  ],async values=>{
    const content=values.display==='content';
    const insert=async (data:Pick<OfficeFile,'name'|'base64'>,linkPath?:string) => {
      await tools.dispatch({kind:'word.insertFileAttachment',fileName:data.name,...optionalField('afterParagraphId',afterParagraphId),
        ...(linkPath?{linkPath}:{base64:data.base64}),drawAspect:content?'content':'icon',previewImage:filePreview(data,content)});
    };
    if(values.source==='file'){
      view.file(objectTitle,anchor,content?plainFiles:[],async file=>insert(file,values.binding==='link'?file.path:undefined));
      return;
    }
    const stem=values.name?.trim(),body=values.body??'';
    if(!stem||!body.trim())throw new Error(tools.label(['请填写文件名和内容','Enter a file name and content']));
    const extension='.'+values.type;
    const bytes=new TextEncoder().encode(body);
    let binary='';
    for(let i=0;i<bytes.length;i+=8192)binary+=String.fromCharCode(...bytes.subarray(i,i+8192));
    await insert({name:stem.toLowerCase().endsWith(extension)?stem:stem+extension,base64:btoa(binary)});
  },undefined,(form,read):undefined=>{
    form.classList.add('word-object-dialog');
    const note=element('p','word-object-info');
    const update=()=>{
      const state=read();
      note.textContent=tools.label(state.source==='file'&&state.binding==='link'
        ? ['仅保存本地路径和预览。不会自动打开或更新链接。','Only the local path and preview are saved. Links do not open or update automatically.']
        : ['文件保存在文档内，不启动外部程序。','The document keeps a copy without starting another application.']);
    };
    form.addEventListener('change',update);form.prepend(note);update();
  });
}

export function wordEmbeddedObjectTools(view: WordWorkbench, word: Fields, afterParagraphId: string | undefined,
  editable: boolean, inTable: boolean, selected?: Fields): HTMLElement[] {
  const { tools } = view;
  const disabled = !editable || inTable || word.documentFamily === 'strict';
  const add = tools.action(inserted, 'paperclip', anchor => view.file(inserted, anchor, [], async data => {
    await tools.dispatch({ kind: 'word.insertFileAttachment', fileName: data.name, base64: data.base64, ...optionalField('afterParagraphId',afterParagraphId),
      previewImage:filePreview(data,false) });
  }), { disabled });
  const objects = embeddedObjects(records(word.blocks)).filter(item=>!selected || item.drawingId===selected.drawingId);
  const select = tools.action(replace, 'image-up', anchor => {
    const pick = (id: string) => view.file(replace, anchor, fallbackFormats, async data => {
      if (data.mime!=='image/jpeg' && data.mime!=='image/png' && data.mime!=='image/gif') throw new Error(tools.label(['不支持的预览图格式','Unsupported preview format']));
      const picture = new Image();
      picture.src = 'data:' + data.mime + ';base64,' + data.base64;
      await picture.decode();
      await tools.dispatch({ kind: 'word.setEmbeddedObjectPreview', drawingId: id,
        previewImage: { fileName: data.name, mimeType: data.mime, base64: data.base64 } });
    });
    if (objects.length === 1) pick(stringValue(itemAt(objects, 0).drawingId));
    else tools.app.popups.menu(anchor.getBoundingClientRect(), objects.map(object => ({
      label: stringValue(object.name) || stringValue(object.drawingId),
      run: () => pick(stringValue(object.drawingId)),
    })));
  }, { disabled: !editable || !objects.length });
  const body:Caption=['插入文件内容','Insert text from file'];
  const content=tools.action(body,'file-input',anchor=>view.selectFieldSource(body,anchor,['docx'],async data=>{
    await tools.dispatch({kind:'word.insertDocumentContent',sourceName:data.name,...optionalField('sourceSha256',data.sourceSha256),
      ...optionalField('sourceAddress',data.sourceAddress),base64:data.base64,...optionalField('afterParagraphId',afterParagraphId)});
  }),{disabled:!editable||inTable});
  content.title=tools.label(['在当前段落后插入本地 DOCX 正文，沿用当前页面设置。','Insert a local DOCX after this paragraph using the current page layout.']);
  add.title=tools.label(['保留本地文件作为附件。','Keep the local file as an attachment.']);
  const attachments=objects.filter(o=>o.attachmentName);
  const update:Caption=['替换附件文件','Replace attachment file'];
  const change=tools.action(update,'paperclip',anchor=>{
    const pick=(target:Fields)=>view.file(update,anchor,[],async data=>{
      await tools.dispatch({kind:'word.replaceFileAttachment',drawingId:stringValue(target.drawingId),fileName:data.name,base64:data.base64,
        previewImage:filePreview(data,target.drawAspect==='content')});
    });
    if(attachments.length===1)pick(itemAt(attachments, 0));
    else tools.app.popups.menu(anchor.getBoundingClientRect(),attachments.map(target=>({
      label:stringValue(target.attachmentName),run:()=>pick(target),
    })));
  },{disabled:!editable||!attachments.length});
  const create=tools.action(objectTitle,'file-plus',anchor=>objectDialog(view,anchor,afterParagraphId),{disabled});
  const arrow=tools.action(['对象附件','Object options'],'chevron-down',anchor=>{
    const item=(caption:Caption,button:HTMLButtonElement)=>({label:tools.label(caption),disabled:button.disabled,run:()=>button.click()});
    tools.app.popups.menu(anchor,[
      item(['附件…','Attachment…'],add),item(['对象…','Object…'],create),item(['文件中的文字…','Text from file…'],content),
    ]);
  },{compact:true,disabled:content.disabled&&create.disabled});
  arrow.setAttribute('aria-haspopup','menu');
  return [content,wordSplitButton(add,arrow),create,select,...(attachments.length?[change]:[])];
}

function embeddedObjects(blocks: Fields[]): Fields[] {
  return blocks.flatMap(block => {
    if (block.drawingKind === 'embedded-object' && block.shapeId) return [block];
    if (block.type === 'table') return records(block.rows).flatMap(row =>
      records(row.cells).flatMap(cell => embeddedObjects(records(cell.blocks))));
    return [];
  });
}
