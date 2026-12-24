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
import { readScanExport, readTextSelection, readSelectedPages, readAnnotationRows } from './pdf-responses.js';
import { button, element } from '@mokrew/workbench/ui/elements';
import { numeric as number, object as obj, records as list, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import type { OutputHost } from '@mokrew/document/ui/document-output';
import { capturePdfSource } from './pdf-output-source.js';
import { downloadFile } from '@mokrew/workbench/ui/download';
import { decodeBase64, officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { showPdfAnnotationExport } from './pdf-annotation-import.js';
import { createPdfCopies } from './pdf-copies.js';
import { createPdfProduction } from './pdf-production.js';
import { pdfTableReview } from './pdf-table-service.js';
import { showPdfVisualErase } from './pdf-visual-erase.js';
import { showPdfTextExport } from './pdf-text-output.js';
import { showPdfPageCapture, showPdfImageOutput } from './pdf-image-output.js';

export type PdfOutputHost = OutputHost & {
  readonly page: number;
  commit(): Promise<unknown> | undefined;
  read(fields: Fields, signal?: AbortSignal): Promise<{document: {id:string;revision:number;name:string};content:Fields}>;
};

type OutputControls = Parameters<typeof createPdfProduction>[0] & Parameters<typeof createPdfCopies>[0]
  & Parameters<typeof pdfTableReview>[0];

export function createPdfOutput(host: OutputControls) {
  const { app } = host;
  const local = (caption: Caption) => officeLabel(app, caption);
  function renderer(template: string) {
    const source = capturePdfSource(host);
    const generate = async (options: Fields, signal: AbortSignal) => {
      return readScanExport(await source.read({ view: 'scan-export', mode: 'page', template, ...options }, signal));
    };
    return { ...source, generate };
  }

  function images(pages: number[], template='{name}-{page}', scan=false) {
    if (!host.signal || !host.document || obj(host.snapshot.pdfAccess).copy === false) return;
    const source = renderer(template);
    showPdfImageOutput(app, pages, number(host.snapshot.pageCount), source.signal, source.generate, downloadFile, scan);
  }

  async function scanCopy() {
    await commit();
    images([host.page], undefined, true);
  }

  async function extractText(pages: number[]) {
    await commit();
    if (!host.signal || !host.document || obj(host.snapshot.pdfAccess).copy === false) return;
    const source = capturePdfSource(host);
    showPdfTextExport(app, host.document.name, pages.length ? pages : [host.page], number(host.snapshot.pageCount),
      source.signal, async (params, signal) => {
        return readTextSelection(await source.read({ view: 'text', textFormat: 'structured', ...params }, signal));
      }, downloadFile);
  }

  async function eraseArea() {
    await commit();
    if (!host.signal || host.document?.mode !== 'edit' || obj(host.snapshot.pdfAccess).modify === false) return;
    const source = renderer('{name}-{page}-area');
    host.reader?.selectPageRegion('erase', (page, crop, turn, box) => {
      if (source.signal.aborted) return;
      showPdfVisualErase(app, page, source.signal,
        live => source.generate({pageNumbers:[page], dpi:96, crop, turn, imageFormat:'png', printComments:false, printForms:false}, live),
        async fillColor => {
          source.check();
          if (host.document?.mode !== 'edit' || obj(host.snapshot.pdfAccess).modify === false) {
            throw new Error(local(['页面已变化，请重新框选。','The page changed. Select the area again.']));
          }
          await host.apply({operation:'addVectorShape', pageNumber:page, shape:'rectangle', ...box, fillColor});
        });
    });
  }

  function capturePage() {
    if (!host.signal || !host.document || obj(host.snapshot.pdfAccess).copy === false) return;
    const source = renderer('{name}-{page}-region');
    host.reader?.selectPageRegion('capture', (page, crop, turn) => {
      if (!source.signal.aborted) showPdfPageCapture(app, page, source.signal, live => source.generate({
        pageNumbers:[page], dpi:144, crop, turn, imageFormat:'png', printComments:true, printForms:true,
      }, live), downloadFile);
    });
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
    const source = capturePdfSource(host);
    const filename = host.document.name.replace(/\.pdf$/iu, '');
    let body: Blob, suffix: string;
    if (kind==='text'||kind==='structured') {
      const content = await source.read({ view: 'text', textFormat: kind === 'text' ? 'plain' : 'structured', ...options });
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
        const values=readSelectedPages(content.selected).map(page=>byPage.get(page)??local([`[第 ${page} 页无法读取]`,`[Page ${page} unreadable]`]));
        body=new Blob([values.join('\n\n')],{type:'text/plain'});
      }
    } else {
      const {scope:range,author,query,...parameters}=options;
      const content = await source.read({ view: kind, ...parameters, ...(kind === 'annotation-data' ? { preview: true } : {}) });
      suffix=kind==='annotation-data'?'-annotations.xfdf':'.xfdf';
      if(kind==='annotation-data' && !await showPdfAnnotationExport(app,
        range==='filtered'?{author:text(author),query:text(query)}:range==='all'?'all':options.annotationIds?'selected':'pages',
        filename+suffix,readAnnotationRows(content.rows),source.signal))return;
      body=new Blob([text(content.xfdf)],{type:'application/xfdf'});
    }
    source.check();
    downloadFile(body, filename + suffix);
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
      if (!host.document || !host.signal || !image.resourceId || obj(host.snapshot.pdfAccess).copy === false) return;
      const source = capturePdfSource(host, ['请重新选择图片。', 'Select the image again.']);
      const data = readScanExport(await source.read({ view: 'scan-export', mode: 'original', resourceId: image.resourceId,
        pageNumbers: [page], template: '{name}-p{page}-original' }));
      if(data.entries.length!==1||!data.mimeType.startsWith('image/'))throw new Error(local(['无法单独导出。','Cannot extract a single image.']));
      const description=data.width+' × '+data.height+' px · '+local(['选中原图 · 包含裁剪范围外的原始像素，不含页面文字、框线或控制柄。','Original image with uncropped pixels. Excludes page text, outlines and handles.']);
      const node=element('img');node.src='data:'+data.mimeType+';base64,'+data.base64;node.alt=text(image.name);
      selection(description, node, data.name, () => {
        source.check();
        downloadFile(new Blob([decodeBase64(data.base64)], { type: data.mimeType }), data.name);
      }, source.signal);
    });
  }

  return {
    images, scanCopy, extractText, eraseArea, capturePage, commit, exportData, selection, extractPicture,
    copies: createPdfCopies(host), production: createPdfProduction(host), tableReview: () => pdfTableReview(host),
  };
}
