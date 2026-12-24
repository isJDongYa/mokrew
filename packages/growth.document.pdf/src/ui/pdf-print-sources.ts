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
import { readDocumentAsset } from '@mokrew/document/ui/document-results';
import { finite, isObject, reader, shape, text as isText } from '@mokrew/contracts/response-checks';
import { isBox } from '@mokrew/contracts/pdf-values';
import { toolOwnerArgs, type Tab } from '@mokrew/workbench/workbench';
import { openPathPicker } from '@mokrew/workbench/ui/path-picker';
import { optionalField, numeric as number, object as obj, records as list, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import { renderPdfPrintPage } from './pdf-reader.js';

const isPrintSource = shape<PrintEntry>({id: isText, name: isText, format: isText, revision: finite});
const readPrintSource = reader(isPrintSource, 'document.open');
const readPrintPreview = reader(shape({document: isPrintSource, content: isObject}), 'document.preview');

type PaperSize = { width:number; height:number };
export type PdfPaper = PaperSize & { label?: string; boxes?:Record<string,PaperSize> };
type Render = (page: number, comments: boolean, signal: AbortSignal, forms:boolean,area:PaperSize & {box:string}) => Promise<Blob>;
export type PdfPrintSource = { key: string; name: string; sizes: PdfPaper[]; render: Render; failure?: string };

type PrintEntry = { id: string; name: string; format: string; revision: number };
export type PrintBatch = { key: string; tab: Tab; selectedPages: number[]; impose?: boolean };

export function pdfPrintPaperSizes(content:Fields):PdfPrintSource['sizes'] {
  const labels=new Map(list(content.pageLabels).map(label=>[number(label.pageNumber),text(label.label)]));
  return list(content.pageSizes).map((size,index)=>{
    const unit=number(size.userUnit)||1;
    const rotated=number(size.rotation)%180!==0;
    const boxes:Record<string,{width:number;height:number}>={};
    for(const key of ['mediaBox','bleedBox','trimBox','artBox']){
      const rect=size[key];
      if(!isBox(rect)) continue;
      const w=(rect[2]-rect[0])*unit,h=(rect[3]-rect[1])*unit;
      if(w>0 && h>0)boxes[key]=rotated?{width:h,height:w}:{width:w,height:h};
    }
    return {width:number(size.width),height:number(size.height),...optionalField('label', labels.get(index+1)),boxes};
  });
}
export function choosePdfPrintFiles(app: Workbench, { tab, key }: PrintBatch, receive: (files: PdfPrintSource[]) => void, signal: AbortSignal): void {
  const scope = { id: key, workspace: tab.workspaceId, ...toolOwnerArgs(tab) };
  const local = (caption: Caption) => officeLabel(app, caption);
  const files: PdfPrintSource[] = [];
  openPathPicker(app, {
    kind: 'file', multiple: true, title: local(['选择要打印的 PDF', 'Choose PDFs to print']), ...optionalField('workspace', scope.workspace), accept: app.tr('confirm'),
    async confirm(paths) {
      const selected: PdfPrintSource[] = [];
      for (const path of paths) {
        signal.throwIfAborted();
        try {
          if (!/\.pdf$/iu.test(path)) throw new Error(local(['请选择 PDF 文档', 'Choose PDF documents']));
          const entry = readPrintSource(await app.api('document.open', { ...scope, path, editor: Boolean(tab.localFile) }, signal));
          if (entry.format !== 'pdf') throw new Error(local(['请选择 PDF 文档', 'Choose PDF documents']));
          const source = { ...scope, id: entry.id };
          const getPage = (page: number, requestSignal: AbortSignal, printComments?: boolean, printForms?:boolean, printBox?:string) =>
            app.api('document.preview', { ...source, page,
              ...(printComments === undefined ? {} : { print: true, printComments, printForms, printBox }) }, requestSignal).then(readPrintPreview);
          const initial = await getPage(1, signal);
          const access = obj(initial.content.pdfAccess);
          if (access.print === false)
            throw new Error(entry.name + ' · ' + local(['当前 PDF 权限不允许打印。', 'The current PDF permissions restrict printing.']));
          const sizes = pdfPrintPaperSizes(initial.content);
          if (!sizes.length || sizes.some(size => size.width <= 0 || size.height <= 0)) throw new Error(app.tr('pdfPageUnavailable'));
          const revision = initial.document.revision;
          selected.push({ key: entry.id, name: entry.name, sizes,
            async render(page, comments, cancellation, forms, area) {
              const projection = await getPage(page, cancellation, comments, forms, area.box);
              if (projection.document.revision !== revision)
                throw new Error(entry.name + ' · ' + local(['文件已更改，请重新添加。', 'The file changed. Add it again.']));
              return renderPdfPrintPage(app, projection.content, area, access.printHigh === true, async resource => {
                const asset = readDocumentAsset(await app.api('document.resource', { ...source, resource, revision }, cancellation));
                return 'data:' + asset.mime + ';base64,' + asset.base64;
              }, cancellation);
            },
          });
        } catch (error) {
          signal.throwIfAborted();
          selected.push({
            key: 'blocked:' + path, name: path.split(/[\\/]/u).pop() || 'PDF', sizes: [],
            failure: error instanceof Error ? error.message : String(error),
            async render() { throw error },
          });
        }
      }
      files.splice(0, files.length, ...selected);
    },
    accepted: () => receive(files),
  });
}
