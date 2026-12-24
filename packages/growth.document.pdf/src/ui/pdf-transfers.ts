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
import { pdfOperation, type PdfEdit } from './pdf-edit.js';
import { readPageImport, readFormImport, readAnnotationImport } from './pdf-responses.js';
import type { OfficeFile } from '@mokrew/document/ui/office-workbench';
import { showPdfPageSources } from './pdf-page-sources.js';
import { optionalField, itemAt, numeric, object, stringValue, type Fields } from '@mokrew/contracts/field-values';
import { captureDocumentRevision } from '@mokrew/document/ui/document-output';
import { downloadFile, safeFilename } from '@mokrew/workbench/ui/download';
import { decodeBase64, officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import type { PdfReviewTools } from './office-pdf-annotations.js';
import { showPdfAnnotationImport } from './pdf-annotation-import.js';
import { showPdfFormImport } from './pdf-form-import-preview.js';
import type { PdfOutputHost } from './pdf-output.js';
import { showPdfPageImportPreview } from './pdf-page-import-preview.js';

type Transfers = Pick<PdfReviewTools, 'sourcePages' | 'previewPageImport' | 'importFormData' | 'importAnnotations' | 'flattenFormCopy'>;
type Version = { id: string; revision: number; astRevision?: number; mode?: 'read' | 'edit' };
type TransferHost = PdfOutputHost & {
  readonly document?: Version | undefined;
  officePages(file: OfficeFile, signal: AbortSignal): Promise<{ input: Fields; details: string }>;
  status(signal: AbortSignal): Promise<Version>;
  pageCaption(page: number): string;
  apply(edit: PdfEdit, page?: number): Promise<void>;
};

export function createPdfTransfers(host: TransferHost) {
  const { app } = host;
  const local = (caption: Caption) => officeLabel(app, caption);

  // The picker, preview and confirmation can span a tab switch or a pending edit.
  // Bind the selected input to the document that opened the preview.
  function editing(message: Caption) {
    if (!host.signal || host.document?.mode !== 'edit') return;
    const changed = local(message);
    const source = captureDocumentRevision(host, changed);
    const check = (result?: Version) => {
      source.check(result);
      if (host.document?.mode !== 'edit' || result?.mode === 'read') throw new Error(changed);
    };
    return { name: host.document.name, signal: source.signal, check };
  }

  function controls(): Transfers {
    const access = object(host.snapshot.pdfAccess);
    return {
      ...(!(access.assemble === false) && { sourcePages: (files, after, preview, batch) => {
        const source = editing(['PDF 已变化，请重新开始。','The PDF has changed. Start again.']);
        if (!source) return;
        showPdfPageSources(app, {
          files, after, preview, ...(batch ? { download: downloadFile } : {}),
          total: numeric(host.snapshot.pageCount), signal: source.signal,
          async prepare(file, signal) {
            const office = /\.(?:docx|xlsx|pptx)$/iu.test(file.name) ? await host.officePages(file, signal) : undefined;
            const kind = /\.txt$/iu.test(file.name) ? 'text' : 'image';
            const input = office?.input ?? { name: file.name, kind, files: [{ base64: file.base64 }] };
            source.check();
            const result = await host.read({ view:'page-source-copy', input }, signal);
            signal.throwIfAborted();
            source.check(result.document);
            return { name: file.name, pages: numeric(result.content.pages),
              dataBase64: stringValue(result.content.dataBase64), ...optionalField('details', office?.details) };
          },
        });
      } }),
      previewPageImport(sources, add) {
        const source = editing(['PDF 已修改，请重新预览插页。', 'The PDF changed. Preview the page insertion again.']);
        if (!source || !sources.length) return;
        showPdfPageImportPreview(app, source.name, source.signal, async (offset, cancel) => {
          const display = sources.map(({ name, path, edit }, index) => {
            const duplicate = sources.some((item, i) => i !== index && item.name === name);
            const parent = path?.split(/[\\/]/u).at(-2);
            return { name: duplicate ? (index + 1) + ' · ' + (parent ? parent + '/' : '') + name : name, edit };
          });
          const result = await host.read({ view: 'page-import-preview', sources: display, offset }, cancel);
          cancel.throwIfAborted();
          source.check(result.document);
          return readPageImport(result.content);
        }, async position => {
          await host.pending;
          source.check();
          source.check(await host.status(source.signal));
          const edits = sources.map(item => pdfOperation(item.edit));
          await host.apply(edits.length === 1 ? itemAt(edits, 0) : { operation: 'batch', edits }, position);
        }, position => {
          if (sources[0]?.edit.replacePage) return local(['只替换原页 ', 'Replace only ']) + host.pageCaption(position);
          const before = position > 1 ? local(['原页 ', 'Page ']) + host.pageCaption(position - 1) + local([' 之后', ' after']) : '';
          const after = position <= numeric(host.snapshot.pageCount)
            ? local(['原页 ', 'Page ']) + host.pageCaption(position) + local([' 之前', ' before']) : '';
          const caption = sources.length > 1 ? local(['合并为连续多页', 'Append separate pages']) : local(['插入点', 'Insertion point']);
          return caption + ' · ' + [before, after].filter(Boolean).join(' / ');
        }, add ? { items: sources, add } : undefined);
      },

      ...(!(access.form === false) && { importFormData: async (file, retry) => {
        const source = editing(['表单已修改，请重新预览导入。', 'The form changed. Preview the import again.']);
        if (!source) return;
        const preview = { view: 'form-data-import-preview', dataBase64: file.base64 };
        const result = await host.read(preview, source.signal);
        source.check(result.document);
        showPdfFormImport(app, file.name, readFormImport(result.content), source.signal, async fieldNames => {
          await host.pending;
          source.check();
          const selected = await host.read({ ...preview, fieldNames }, source.signal);
          source.check(selected.document);
          if (!selected.content.ready) {
            throw new Error(stringValue(selected.content.error) || local(['请重新核对选定的表单字段。', 'Review the selected fields again.']));
          }
          await host.apply({ operation: 'importFormData', dataBase64: file.base64, fieldNames });
        }, retry);
      } }),

      ...(!(access.annotate === false) && { importAnnotations: async file => {
        const source = editing(['PDF 已修改，请重新检查批注导入。', 'The PDF changed. Review the annotation import again.']);
        if (!source) return;
        showPdfAnnotationImport(app, file.name, source.signal, async (pageNumbers, cancel) => {
          const response = await host.read({ view: 'annotation-import-preview', dataBase64: file.base64, pageNumbers }, cancel);
          cancel.throwIfAborted();
          source.check(response.document);
          return readAnnotationImport(response.content);
        }, async pageNumbers => {
          await host.pending;
          source.check();
          await host.apply({ operation: 'importAnnotations', dataBase64: file.base64, pageNumbers });
        });
      } }),

      ...(!(object(host.snapshot.metadata).encrypted === true || access.form === false) && { flattenFormCopy: async (fieldIds, pageNumber, includeLinkBorder) => {
          const doc = host.document;
          if (!host.signal || !doc) return;
          const source = captureDocumentRevision(host,
            local(['表单已修改，请重新选择扁平化范围。', 'The form changed. Choose the flattening scope again.']));
          await host.commit();
          await host.pending;
          source.check();
          const result = await host.read(pageNumber === undefined ? { view: 'form-fields-copy', fieldIds }
            : { view: 'annotation-flatten-copy', pageNumber, annotationIds: fieldIds, includeLinkBorder }, source.signal);
          source.check(result.document);
          const filename = safeFilename(doc.name.replace(/\.pdf$/iu, ''), 'document') + '-flattened.pdf';
          downloadFile(new Blob([decodeBase64(stringValue(result.content.base64))], { type: 'application/pdf' }), filename);
        } }),
    };
  }
  return controls;
}
