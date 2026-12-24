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
import { readCleanup, readAppearance, readRedactions } from './pdf-responses.js';
import { isList, object as obj, records as list, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import { safeFilename, downloadFile } from '@mokrew/workbench/ui/download';
import { decodeBase64, officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { showPdfRedactionPreview, showPdfRedactedCopy, rememberPdfRedactedCopy } from './office-pdf-redaction.js';
import { showPdfCleanCopy, isPdfCleanCopyOptions } from './pdf-clean-copy.js';
import { showPdfConformanceCopy } from './pdf-conformance-copy.js';
import { showPdfFastWebCopy } from './pdf-fast-web-copy.js';
import { showPdfResourceCleanup } from './pdf-resource-cleanup.js';
import { capturePdfSource } from './pdf-output-source.js';
import type { PdfOutputHost } from './pdf-output.js';
import type { mountPdfReader } from './pdf-reader.js';

type CopyHost = PdfOutputHost & {
  readonly document?: { mode: 'read' | 'edit' } | undefined;
  readonly reader?: ReturnType<typeof mountPdfReader>;
  showReviewAnnotation(annotation: Fields): void;
};

function copyTarget(host: CopyHost, changed?: Caption) {
  const source = capturePdfSource(host, changed);
  const stem = safeFilename(source.name.replace(/\.pdf$/iu, ''), 'document');
  function download(filename: string, base64: string) {
    source.check();
    downloadFile(new Blob([decodeBase64(base64)], { type: 'application/pdf' }), filename);
  }
  return { ...source, stem, download };
}

export function createPdfCopies(host: CopyHost) {
  const { app } = host;
  const local = (caption: Caption) => officeLabel(app, caption);

  async function cleanCopy() {
    const copy = copyTarget(host);
    const options = await copy.read({ view: 'clean-copy-options' });
    const filename = copy.stem + '-clean.pdf';
    if(!isPdfCleanCopyOptions(options))throw new Error(local(['无法读取清理选项','Could not read cleanup options']));
    showPdfCleanCopy(app, options, copy.signal, async (selection, cancel) => {
      const result = await copy.read({ view: 'clean-copy', ...selection }, cancel);
      const coverage = obj(result.coverage);
      if (coverage.verified !== true) throw new Error(local(['未能核实清理副本', 'Could not verify the cleaned copy']));
      copy.download(filename, text(result.base64));
      const counts = [coverage.checked, coverage.handled, coverage.retained, coverage.uncovered]
        .map(values => isList(values) ? values.length : 0);
      app.alert(local([
        `副本已重开核实。已检查 ${counts[0]} 类，处理 ${counts[1]} 类，保留 ${counts[2]} 类，范围外 ${counts[3]} 类。`,
        `Reopened the copy. Checked ${counts[0]} categories, processed ${counts[1]}, retained ${counts[2]}, outside scope ${counts[3]}.`,
      ]));
    }, filename);
  }

  async function resourceCleanup() {
    const copy = copyTarget(host, ['请重新检查 PDF 的资源清理范围', 'Review the PDF resource cleanup again']);
    const plan = await copy.read({ view: 'resource-cleanup-options' });
    const filename = copy.stem + '-resource-clean.pdf';
    showPdfResourceCleanup(app, readCleanup(plan), copy.signal, async cancel => {
      const result = await copy.read({ view: 'resource-cleanup-copy' }, cancel);
      copy.download(filename, text(result.base64));
    }, filename);
  }

  async function conformanceCopy() {
    const copy = copyTarget(host, ['PDF 已修改，请重新验证。', 'The PDF changed. Validate again.']);
    const options = await copy.read({ view: 'conformance-copy-options' });
    showPdfConformanceCopy(app, options, copy, copy.signal,
      (profile, cancel) => copy.read({ view: 'conformance-copy', profile }, cancel),
      (profile, base64) => copy.download(copy.stem + '-PDF-A-' + profile + '.pdf', base64));
  }

  async function fastWebCopy() {
    const copy = copyTarget(host, ['当前 PDF 已修改，请重新打开快速 Web 查看。', 'The PDF changed. Reopen Fast Web View.']);
    const options = await copy.read({ view: 'fast-web-options' });
    const filename = copy.stem + '-web.pdf';
    showPdfFastWebCopy(app, { name: copy.name, revision: copy.revision, available: options.available === true,
      checkVersion: text(options.checkVersion) }, copy.signal, async cancel => {
      const result = await copy.read({ view: 'fast-web-copy' }, cancel);
      copy.download(filename, text(result.base64));
    });
  }

  function redactionVersion() {
    const doc = host.document;
    return doc?.mode === 'edit' ? doc.id + '/' + doc.revision : undefined;
  }

  async function previewRedaction(page: number, annotationId: string) {
    const source = capturePdfSource(host);
    const content = await source.read({ view: 'redaction-preview', page, annotationId });
    showPdfRedactionPreview(app, readAppearance(content), source.signal);
  }

  async function applyRedaction(page: number, annotationId: string) {
    const changed: Caption = ['请重新选择 PDF 遮盖标记', 'Choose the PDF redaction marks again'];
    const copy = copyTarget(host, changed);
    const options = await copy.read({ view: 'text-redaction-options' });
    const { marks, hasLayers } = readRedactions(options);
    const filename = copy.stem + '-redacted.pdf';
    showPdfRedactedCopy(app, marks, { page, annotationId },
      { name: copy.name, revision: copy.revision, filename, ...(hasLayers !== undefined && { hasLayers }) }, copy.signal, async (markIds, cancel) => {
        const plan = await copy.read({ view: 'redaction-plan', markIds }, cancel);
        if (plan.stage !== 'planned') throw new Error(local(changed));
        return list(plan.coverage);
      }, async (markIds, cancel) => {
        const result = await copy.read({ view: 'content-redacted-copy', markIds }, cancel);
        copy.download(filename, text(result.base64));
        rememberPdfRedactedCopy(app, filename, { digest: text(result.digest), pendingMarks: marks.length - markIds.length,
          pageCount: list(host.snapshot.pageSizes).length, checks: result.checks });
        app.alert(local(['已交给下载，副本待重开核验', 'Download started. Reopen the copy to verify it.']) + ' · ' + filename);
      }, mark => {
        const selected = list(host.snapshot.annotationIndex).find(item => item.id === mark.annotationId && item.pageNumber === mark.page)
          ?? host.reader?.annotations(mark.page)?.find(item => item.id === mark.annotationId);
        if (selected) host.showReviewAnnotation({ ...selected, pageNumber: mark.page });
        else host.reader?.jump(mark.page);
      });
  }

  return { cleanCopy, resourceCleanup, conformanceCopy, fastWebCopy, redactionVersion, previewRedaction, applyRedaction };
}
