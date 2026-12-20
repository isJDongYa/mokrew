import { button, element } from '@mokrew/workbench/ui/elements';
import { numeric as number, object as obj, records as list, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import { captureDocumentRevision, type OutputHost } from '@mokrew/document/ui/document-output';
import { safeFilename, downloadFile } from '@mokrew/workbench/ui/download';
import { decodeBase64, officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { showPdfAnnotationExport, type PdfAnnotationImportPreview } from './pdf-annotation-import.js';
import { showPdfCleanCopy, type PdfCleanCopyOptions } from './pdf-clean-copy.js';
import { showPdfImageOutput } from './pdf-image-output.js';
import type { ScanExport } from './pdf-scan-panel.js';

export type PdfOutputHost = OutputHost & {
  readonly page: number;
  commit(): Promise<unknown> | undefined;
  read(fields: Fields, signal?: AbortSignal): Promise<{document: {id:string;revision:number;name:string};content:Fields}>;
};

export function createPdfOutput(host: PdfOutputHost) {
  const { app, read } = host;
  const local = (caption: Caption) => officeLabel(app, caption);
  const capture = () => captureDocumentRevision(host, local(['文档已更改，请重新导出','The document changed. Export again.']));

  function images(pages: number[], template='{name}-{page}') {
    if (!host.signal || !host.document) return;
    const source = capture();
    showPdfImageOutput(app, pages, number(host.snapshot.pageCount), source.signal, async (options,signal) => {
      source.check();
      const result = await read({view:'scan-export',mode:'page',template,...options},signal);
      source.check(result.document);
      return result.content as ScanExport;
    }, downloadFile);
  }

  async function commit() {
    const owner = host.document?.id;
    await host.commit();
    await host.pending;
    if (host.lifetime.aborted || !owner || host.document?.id !== owner) {
      throw new Error(local(['请重新选择当前文档。','Select the current document again.']));
    }
  }

  async function exportData(kind: 'text' | 'structured' | 'page-image' | 'form-data' | 'annotation-data', options: Fields = {}) {
    if (!host.document) return;
    if (obj(host.snapshot.pdfAccess).copy === false) throw new Error(local(['当前 PDF 权限不允许导出内容。', 'The current PDF permissions restrict content export.']));
    await commit();
    if (kind === 'page-image') return images([host.page]);
    const source = capture();
    const filename = host.document.name.replace(/\.pdf$/iu, '');
    let body: Blob, suffix: string;
    if (kind==='text'||kind==='structured') {
      const result = await read({view:'text',textFormat:kind==='text'?'plain':'structured',...options},source.signal);
      source.check(result.document);
      const { content } = result;
      const skipped=list(content.skipped).map(row=>number(row.page));
      const issues=list(content.unresolved).map(row=>number(row.page));
      const partial=content.complete!==true;
      if (partial) {
        const detail=[...new Set([...skipped,...issues])].slice(0,20).join(', ');
        app.alert(local([`部分文字或定位未解析。请查看结构化结果，涉及页码 ${detail}`,
          `Some text or positions were unresolved. Check the structured export for pages ${detail}.`]));
      }
      const tail=(options.pageNumbers?'-pages':'')+(partial?'-partial':'');
      suffix=tail+(kind==='structured'?'.json':'.txt');
      if(kind==='structured') body=new Blob([JSON.stringify(content)],{type:'application/json'});
      else {
        const byPage=new Map(list(content.pages).map(page=>[number(page.page),text(page.text)]));
        const values=(content.selected as number[]).map(page=>byPage.get(page)??local([`[第 ${page} 页无法读取]`,`[Page ${page} unreadable]`]));
        body=new Blob([values.join('\n\n')],{type:'text/plain'});
      }
    } else {
      const {scope:range,...parameters}=options;
      const result=await read({view:kind,...parameters,...(kind==='annotation-data'?{preview:true}:{})},source.signal);
      source.check(result.document);
      const {content}=result;
      suffix=kind==='annotation-data'?'-annotations.xfdf':'.xfdf';
      if(kind==='annotation-data' && !await showPdfAnnotationExport(app,range==='all'?'all':options.annotationIds?'selected':'pages',
        filename+suffix,content.rows as PdfAnnotationImportPreview['rows'],source.signal))return;
      body=new Blob([text(content.xfdf)],{type:'application/xfdf'});
    }
    source.check();
    downloadFile(body, filename + suffix);
  }

  async function cleanCopy() {
    if (!host.signal || !host.document) return;
    const source = capture();
    const {signal} = source;
    const original = await read({ view: 'clean-copy-options' }, signal);
    source.check(original.document);
    const filename = safeFilename(original.document.name.replace(/\.pdf$/iu, ''), 'document') + '-clean.pdf';
    showPdfCleanCopy(app, original.content as unknown as PdfCleanCopyOptions, signal, async (selection,cancel) => {
      source.check();
      const result = await read({ view: 'clean-copy', ...selection }, cancel);
      cancel.throwIfAborted();
      source.check(result.document);
      const bytes = decodeBase64(text(result.content.base64));
      const coverage=obj(result.content.coverage);
      if (coverage.verified!==true) throw new Error(local(['未能核实清理副本','Could not verify the cleaned copy']));
      downloadFile(new Blob([bytes], { type: 'application/pdf' }), filename);
      const counts=[coverage.checked,coverage.handled,coverage.retained,coverage.uncovered].map(list=>Array.isArray(list)?list.length:0);
      app.alert(local([
        `副本已重开核实。已检查 ${counts[0]} 类，处理 ${counts[1]} 类，保留 ${counts[2]} 类，范围外 ${counts[3]} 类。`,
        `Reopened the copy. Checked ${counts[0]} categories, processed ${counts[1]}, retained ${counts[2]}, outside scope ${counts[3]}.`,
      ]));
    },filename);
  }

  function selection(label:string,node:HTMLElement,filename:string,download:()=>void,signal:AbortSignal){
    const dialog=element('dialog','pdf-scan-preview pdf-selection-output');
    const header=element('header');
    header.append(element('strong','',label),button(local(['关闭','Close']),()=>dialog.close(),'x'));
    const footer=element('footer');footer.append(element('span','muted',filename),
      button(local(['下载所选内容','Download selection']),()=>{download();dialog.close()},undefined,'primary-button'));
    dialog.append(header,node,footer);
    const stop=()=>dialog.close();
    signal.addEventListener('abort',stop,{once:true});
    dialog.addEventListener('close',()=>{signal.removeEventListener('abort',stop);dialog.remove()},{once:true});
    document.body.append(dialog);dialog.showModal();
  }

  function extractPicture(page:number, image:Fields) {
    app.act(async () => {
      const owner=host.document,signal=host.signal;
      if(!owner||!signal||!image.resourceId||obj(host.snapshot.pdfAccess).copy===false)return;
      const result=await read({view:'scan-export',mode:'original',resourceId:image.resourceId,pageNumbers:[page],template:'{name}-p{page}-original'},signal);
      signal.throwIfAborted();
      if(owner.revision!==result.document.revision||host.document?.id!==owner.id||host.document.revision!==owner.revision)throw new Error(local(['请重新选择图片。','Select the image again.']));
      const data=result.content as ScanExport;
      if(data.entries.length!==1||!data.mimeType.startsWith('image/'))throw new Error(local(['无法单独导出。','Cannot extract a single image.']));
      const description=local(['选中原图 · 包含裁剪范围外的原始像素，不含页面文字、框线或控制柄。','Original image with uncropped pixels. Excludes page text, outlines and handles.']);
      const node=element('img');node.src='data:'+data.mimeType+';base64,'+data.base64;node.alt=text(image.name);
      selection(description,node,data.name,()=>downloadFile(new Blob(
        [decodeBase64(data.base64)],{type:data.mimeType}),data.name),signal);
    });
  }

  return { images, commit, exportData, cleanCopy, selection, extractPicture };
}
