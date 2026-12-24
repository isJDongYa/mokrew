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
import { projectedPdfEdit, type PdfEdit } from './pdf-edit.js';
import { hasDocumentEditor } from '@mokrew/workbench/ui/document-modules';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import type { PdfOutputHost } from './pdf-output.js';
import { capturePdfSource } from './pdf-output-source.js';
import type { TableReviewService } from './pdf-table-review.js';
import { showPdfXlsxConversion } from './pdf-xlsx-conversion.js';

type TableHost = PdfOutputHost & {
  readonly document?: { mode: 'edit' | 'read' } | undefined;
  apply(edit: PdfEdit): Promise<void>;
  status(signal: AbortSignal): Promise<{ id: string; revision: number; astRevision?: number }>;
};

export function pdfTableReview(host: TableHost): TableReviewService | undefined {
  if (!host.signal || host.signal.aborted || !host.document || host.lifetime.aborted) return;
  const changed: Caption = ['PDF 已变更，请重新选择表格。', 'The PDF changed. Select the table again.'];
  const source = capturePdfSource(host, changed);
  function check(version: number, edit: boolean) {
    source.check();
    if (source.revision !== version || (edit && host.document?.mode !== 'edit')) throw new Error(officeLabel(host.app, changed));
  }
  return {
    signal: source.signal,
    async read(page, signal) {
      const content = await source.read({ view: 'table-boundary-review', page }, signal);
      return { version: source.revision, content };
    },
    async resize(page, tableId, columnEdges, version, signal) {
      check(version, true);
      const content = await source.read({ view: 'table-boundary-review', page, tableId, columnEdges }, signal);
      check(version, true);
      await host.apply(projectedPdfEdit(content.edit));
    },
    ...((hasDocumentEditor('xlsx')) && { exportTable: async (page, tableId, version, signal) => {
      check(version, false);
      const content = await source.read({ view: 'pdf-xlsx-conversion', pages: [page], pdfLayout: { tableId } }, signal);
      showPdfXlsxConversion(host.app, content, signal);
    } }),
    async commit(edit, version, signal) {
      check(version, true);
      const live = AbortSignal.any([source.signal, signal]);
      live.throwIfAborted();
      const status = await host.status(live);
      live.throwIfAborted();
      source.check(status);
      check(version, true);
      await host.apply(edit);
    },
  };
}
