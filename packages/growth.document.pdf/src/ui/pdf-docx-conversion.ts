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
import { finite, flag, optional, reader, shape, text } from '@mokrew/contracts/response-checks';
import { optionalField, isObject } from '@mokrew/contracts/field-values';
import { downloadFile } from '@mokrew/workbench/ui/download';
import { button, element, input, textButton } from '@mokrew/workbench/ui/elements';
import { numeric, object, records, stringValue } from '@mokrew/contracts/field-values';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import { pdfPasswordRequiredCode } from '@mokrew/contracts/pdf-protection';
import { requestDocumentPassword } from '@mokrew/document/ui/document-protection';
import { openPathPicker } from '@mokrew/workbench/ui/path-picker';
import { pdfPageRange } from '@mokrew/document/ui/page-range';

const isConversionSource = shape({
  id: text, path: text, name: text, format: text, revision: finite, version: text, dirty: flag,
  sourceState: optional(text),
});
const readConversionSource = reader(isConversionSource, 'conversion source');
const readConversionPreview = reader(shape({content: isObject, document: isConversionSource}), 'document.preview');
const readSavedPath = reader(shape({path: text}), 'document.save');

export function showPdfDocxConversion(app:Workbench,result:Fields,lifetime:AbortSignal,
  render:(word:Fields,viewport:HTMLElement)=>HTMLElement[],
  saveAndOpen?:(preview:HTMLDialogElement)=>void) {
  if(lifetime.aborted) return;
  const local=(zh:string,en:string)=>officeLabel(app,[zh,en]);
  const title=local('PDF 文字转 Word','PDF text to Word');
  const preview=element('dialog','pdf-scan-preview pdf-docx-conversion');
  preview.setAttribute('aria-label',title);
  const header=element('header');
  header.append(element('strong','',title),button(local('关闭','Close'),()=>preview.close(),'x'));
  const tools=element('div','pdf-pptx-conversion-tools');
  const count=numeric(result.estimatedPages);
  if(count>0) tools.append(element('span','muted',local(count+' 页的阅读顺序根据位置推断',
    'Reading order inferred from position on '+count+(count===1?' page':' pages'))));
  const saving=saveAndOpen?local('保存并打开','Save and open'):local('下载 DOCX','Download DOCX');
  const save=button(saving,()=>saveAndOpen?saveAndOpen(preview):app.act(async()=>{
    const blob=await app.resourceBlob(stringValue(result.resource));
    if(preview.open && !lifetime.aborted) downloadFile(blob,stringValue(result.filename));
  }),saveAndOpen?'save':'download');
  save.append(element('span','',saving));
  tools.append(save);
  const report=object(result.report);
  const details=element('details','pdf-conversion-details');
  const summary=element('summary','',report.mode==='fixed'?local('固定版面，整页图片不可直接改字','Fixed layout. Page images contain no editable text.'):
    local('流式排版，文字可能重新分页','Flow layout. Pagination may change.'));
  const counts=[report.paragraphs,report.tables,report.cells,report.pictures].map(n=>numeric(n));
  details.append(summary,element('p','',local(`原生段落 ${counts[0]}，表格 ${counts[1]}，单元格 ${counts[2]}，图片 ${counts[3]}`,
    `${counts[0]} paragraphs, ${counts[1]} tables, ${counts[2]} cells, ${counts[3]} pictures`)));
  for (const table of records(report.inferredTables)){
    const {page,rows,columns,empty}=table;
    const note=local(`第 ${page} 页按横线和文字位置推断出 ${rows} 行 ${columns} 列。空白 ${empty} 格，请核对合并关系。`,
      `Page ${page} has an inferred ${rows} × ${columns} table with ${empty} empty cells. Check merged cells.`);
    summary.append(local(' · 推断表格',' · Inferred table'));
    details.append(element('p','',note));
  }
  const reasons:Record<string,string>={
    'no-text-layer':local('无文字层','No text layer'),'fixed-layout':local('固定版面','Fixed layout'),
    'image-without-text':local('扫描图像尚未识别','Image has no OCR text'),'flow-layout':local('流式排版不保留绘图路径','Flow omits drawing paths'),
    'not-body':local('未迁移批注或控件','Annotation or widget omitted'),
    'unavailable-image-codec':local('无法直接迁移图像编码','Image codec could not be transferred')};
  for(const [key,name] of [['rasterized',local('整页图片','Page images')],['missingText',local('文字缺失','Missing text')],
    ['omitted',local('未迁移','Omissions')]] as const){
    const rows=records(report[key]);
    if(rows.length)summary.append(' · '+name+' '+rows.length);
    for(const row of rows)details.append(element('p','',name+' · '+numeric(row.page)+' · '+
      (reasons[stringValue(row.reason)]??stringValue(row.reason))));
  }
  const urls:string[]=[];
  const layout=element('div','pdf-docx-conversion-layout');
  layout.append(details);
  const attachImages=async()=>{
    const media=new Map(records(result.media).map(item=>[stringValue(item.key),stringValue(item.resource)]));
    const resources=new Map<string,string>();
    for(const img of viewport.querySelectorAll<HTMLImageElement>('img[data-word-page-image]')){
      const key=img.dataset.wordPageImage??'';
      const id=media.get(key);
      if(!id)continue;
      let url=resources.get(id);
      if(!url){
        const blob=await app.resourceBlob(id);
        if(!preview.open||lifetime.aborted)return;
        url=URL.createObjectURL(blob);urls.push(url);resources.set(id,url);
      }
      img.src=url;
    }
  };
  const viewport=element('div','document-pages pdf-docx-conversion-pages');
  layout.append(viewport);
  preview.append(header,tools,layout);
  const cancel=()=>preview.close();
  lifetime.addEventListener('abort',cancel,{once:true});
  preview.addEventListener('close',()=>{
    lifetime.removeEventListener('abort',cancel);
    for(const url of urls)URL.revokeObjectURL(url);
    preview.remove();
  },{once:true});
  document.body.append(preview);
  preview.showModal();
  try {
    viewport.replaceChildren(...render(object(result.word),viewport));
    app.act(attachImages);
  } catch(error) {
    preview.close();
    throw error;
  }
  return preview;
}

type Source={id:string;path:string;name:string;format:string;revision:number;version:string;dirty:boolean;sourceState?:string};
type Recent={path:string;name:string;revision:number;version:string;range:string;layout:string};
const recent=new WeakMap<Workbench,Map<string,Recent>>();

export function wordPdfImport(app:Workbench,workspace:string|undefined,path:string|undefined,lifetime:AbortSignal,
  render:(word:Fields,viewport:HTMLElement)=>HTMLElement[],open:(path:string)=>Promise<void>) {
  if (lifetime.aborted || !app.localRuntime) return;
  app.popups.closeAll();
  const t=(zh:string,en:string)=>officeLabel(app,[zh,en]);
  const title=t('PDF 转 Word','PDF to Word');
  const dialog=element('dialog','word-story-dialog editor-close-dialog word-pdf-import');
  dialog.setAttribute('aria-label',title);
  const heading=element('header','word-story-dialog-title'),form=element('div','word-story-dialog-form');
  const controller=new AbortController(),{signal}=controller;
  const close=()=>dialog.close();
  heading.append(element('strong','',title),button(t('关闭','Close'),close,'x'));
  const parent=(file?:string)=>file?.replace(/[\\/][^\\/]+$/u,'');
  const scope=workspace??'';
  const saved=recent.get(app)??new Map<string,Recent>();
  recent.set(app,saved);
  let source:Source|undefined,total=0;
  const name=element('div','muted',t('尚未选择文件','No file selected'));
  const range=input(t('转换页码范围','Pages to convert'));
  const layout=element('select');
  const mode=t('版面模式','Layout');
  layout.setAttribute('aria-label',mode);
  layout.append(new Option(t('流式排版，可编辑文字和表格','Reflow with editable text and tables'),'flow'),
    new Option(t('固定版面，每页转成一张图片','Fixed layout with one image per page'),'fixed'));
  const status=element('div','muted');status.setAttribute('role','status');
  status.style.overflowWrap=name.style.overflowWrap='anywhere';
  const history=saved.get(scope);
  const select=textButton(t('选择本地 PDF','Choose local PDF'),()=>{
    let next='';
    openPathPicker(app,{kind:'file',extensions:['pdf'],...(workspace !== undefined && { workspace }),title:t('选择本地 PDF','Choose local PDF'),accept:app.tr('confirm'),
      ...optionalField('initialDirectory', parent(source?.path??path)),confirm:async([p])=>{next=p},accepted:()=>load(next)});
  },'folder-open');
  const useRecent=button(t('最近选择','Recent selection'),()=>{if(history)void load(history.path)});
  useRecent.hidden=!history;
  if(history)useRecent.title=history.name+' · '+history.range;
  const options=element('div','word-story-options');
  options.append(select,useRecent);
  const actions=element('div','word-story-actions');
  const start=textButton(t('预览 DOCX','Preview DOCX'),()=>void convert(),'file-text','primary');
  actions.append(button(t('取消','Cancel'),close),start);
  const row=(caption:string,control:HTMLElement)=>{
    const item=element('label','word-story-field');
    item.append(element('span','',caption),control);
    return item;
  };
  form.append(options,name,row(range.placeholder,range),row(mode,layout),
    element('small','muted',t('目标格式为 Word 文档 (.docx)。每次最多选 80 页。无文字层的图像页保留为图片。','Creates a Word document (.docx) from up to 80 pages. Image-only pages remain pictures.')),status,actions);
  dialog.append(heading,form);
  dialog.addEventListener('close',()=>{
    lifetime.removeEventListener('abort',close);
    controller.abort();dialog.remove();
  },{once:true});
  lifetime.addEventListener('abort',close,{once:true});
  document.body.append(dialog);dialog.showModal();busy(false);select.focus();

  function busy(working:boolean){
    select.disabled=useRecent.disabled=working;
    range.disabled=layout.disabled=start.disabled=working||!source;
  }
  function local(){
    signal.throwIfAborted();
    if (!app.localRuntime)throw new Error(t('请重新连接本机。','Reconnect to the local workspace.'));
  }
  const error=(e:unknown)=>{if(!signal.aborted)status.textContent=e instanceof Error?e.message:String(e)};
  async function load(file:string){
    if(signal.aborted || !dialog.open)return;
    source=undefined;total=0;range.value='';layout.value='flow';busy(true);
    name.textContent=file.split(/[\\/]/u).at(-1)??file;
    status.textContent=t('正在读取页面…','Reading pages…');
    try{
      local();
      if(!/\.pdf$/iu.test(file)||/^(?:[a-z]+:\/\/|\\\\|\/\/)/iu.test(file))
        throw new Error(t('请选择本地 PDF。','Choose a local PDF.'));
      const loadSource=(password?:string,live=signal)=>app.api('document.open',{workspace,path:file,editor:false,password},live,false,true).then(readConversionSource);
      const doc=await loadSource().catch((e:unknown)=>{
        if(!isObject(e)||e.code!==pdfPasswordRequiredCode)throw e;
        return requestDocumentPassword(app,name.textContent??file,pdfPasswordRequiredCode,loadSource,signal);
      });
      if(!doc){status.textContent=t('已取消解锁。','Unlock cancelled.');return}
      if(doc.format!=='pdf')throw new Error(t('需要 PDF 文件。','A PDF file is required.'));
      const info=readConversionPreview(await app.api('document.preview',
        {workspace,id:doc.id,view:'workbench',pageLimit:0},signal,false,true));
      local();
      if(object(info.content.pdfAccess).copy===false)throw new Error(t('该 PDF 禁止复制。','Copying this PDF is restricted.'));
      total=numeric(info.content.pageCount);
      if(!Number.isSafeInteger(total)||total<1)throw new Error(t('无法读取页数。','Cannot read the page count.'));
      source=info.document;
      name.textContent=source.name+' · '+total+t(' 页',' pages')+(source.dirty?t(' · 含未保存的编辑',' · Includes unsaved edits'):'');
      const same=history && history.path===source.path && history.version===source.version && history.revision===source.revision;
      range.value=same?history.range:total===1?'1':'1–'+Math.min(total,80);
      layout.value=same?history.layout:'flow';
      status.textContent=t('可用短横线和逗号选择页码，例如 1–3, 5。','Use a dash or comma to select pages, such as 1–3, 5.');
    }catch(e){error(e)}finally{busy(false)}
  }

  async function convert(){
    const pdf=source;
    if (!pdf || start.disabled) return;
    const pages=pdfPageRange(range.value,total,80);
    if(!pages.length){status.textContent=t('页码范围无效，请检查页数与顺序。','Invalid page range. Check the count and order.');range.focus();return}
    const pdfLayout=layout.value;
    const request={workspace,id:pdf.id,revision:pdf.revision,pages,pdfLayout};
    const check=(current:Source)=>{
      local();
      if(current.sourceState || current.version!==pdf.version || current.revision!==pdf.revision)
        throw new Error(t('PDF 已更改，请重新选择并预览。','The PDF changed. Reselect it and preview again.'));
    };
    busy(true);status.textContent=t('正在转换所选页面…','Converting selected pages…');
    try{
      local();
      const result=readConversionPreview(await app.api('document.preview',
        {...request,view:'pdf-docx-conversion'},signal,false,true));
      check(result.document);
      showPdfDocxConversion(app,result.content,signal,render,preview=>{
        let savedPath='';
        openPathPicker(app,{kind:'save',...(workspace !== undefined && { workspace }),title:t('保存转换后的 DOCX','Save converted DOCX'),accept:t('保存并打开','Save and open'),
          ...optionalField('initialDirectory', parent(pdf.path)),name:pdf.name.replace(/\.pdf$/iu,'')+t('-转换.docx','-converted.docx'),
          confirm:async([target])=>{
            local();
            if (!/\.docx$/iu.test(target))throw new Error(t('文件扩展名应为 .docx。','Use a .docx filename.'));
            check(readConversionSource(await app.api('document.status',{workspace,id:pdf.id,checkSource:true,keepDraft:true},signal,false,true)));
            const saved=readSavedPath(await app.api('document.save',
              {...request,copy:'pdf-office-conversion',format:'docx',path:target},signal,false,true));
            savedPath=saved.path;
          },
          accepted:async()=>{
            if(!savedPath)return;
            app.refreshFiles([savedPath]);preview.close();close();
            await open(savedPath);
          }});
      });
      saved.set(scope,{path:pdf.path,name:pdf.name,revision:pdf.revision,version:pdf.version,layout:pdfLayout,range:range.value});
      status.textContent=t('已生成预览，可更换页码重新转换。','Preview ready. Change the range to convert again.');
    }catch(e){error(e)}finally{busy(false)}
  }
  return dialog;
}
