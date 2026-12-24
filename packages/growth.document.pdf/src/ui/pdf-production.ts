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
import type { PdfEdit } from './pdf-edit.js';
import { numeric, object, records, type Fields } from '@mokrew/contracts/field-values';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import type { PdfReviewTools } from './office-pdf-annotations.js';
import { showPdfBatchOutput } from './pdf-batch-output.js';
import { showPdfFinalization } from './pdf-finalization.js';
import type { PdfOutputHost } from './pdf-output.js';
import { capturePdfSource } from './pdf-output-source.js';
import { pdfProofableOutputIntent, showPdfOutputProof } from './pdf-output-proof.js';
import { showPdfProcessScreenProof } from './pdf-process-screen-proof.js';
import { showPdfProfileInspection } from './pdf-profile-inspection.js';

type ProductionHost = PdfOutputHost & {
  readonly document?: { format: string; mode: 'edit' | 'read'; path?: string } | undefined;
  readonly draftDirty: boolean;
  readonly localFile: boolean;
  scope: Fields & { workspace?: string };
  selectedPages(): number[];
  apply(edit: PdfEdit, destination?: number): Promise<void>;
};

export function createPdfProduction(host: ProductionHost) {
  const { app } = host;
  const changed: Caption = ['PDF 已修改，请重新打开色版预览。', 'The PDF changed. Open the plate preview again.'];

  function hasProcessScreen() {
    const { snapshot, page } = host;
    return object(snapshot.pdfAccess).print !== false && records(snapshot.pages).some(row =>
      row.pageNumber === page && records(row.renderOps).some(item =>
        item.type === 'setHalftone' && object(item.halftone).halftoneType === 5));
  }

  function processScreenProof() {
    const { page, snapshot } = host;
    const source = capturePdfSource(host, changed);
    const editable = host.document?.mode === 'edit' && snapshot.pdfCertifiedAnnotationsOnly !== true
      && snapshot.pdfLegacyPageReorderOnly !== true;
    showPdfProcessScreenProof(app, page, source.signal, async (colorant, cancel) => {
      const proof = await source.read({ view: 'process-screen-proof', page, colorant }, cancel);
      return { ...proof, revision: source.revision };
    }, editable ? async (resource, colorant, revision) => {
      source.check();
      if (source.revision !== revision || host.document?.mode !== 'edit') throw new Error(officeLabel(app, changed));
      await host.apply({ operation: 'useDefaultProcessScreen', pageNumber: page, resource, colorant }, page);
    } : undefined);
  }

  function inspectProfile() {
    const source = capturePdfSource(host);
    showPdfProfileInspection(app, records(host.snapshot.profileDeclarations), source.signal,
      (profile, cancel) => source.read({ view: 'profile-inspection', profile }, cancel));
  }

  function outputProof() {
    app.act(async () => {
      const source = capturePdfSource(host);
      const options = await source.read({ view: 'output-proof-options' });
      const { snapshot, page } = host;
      showPdfOutputProof(app, records(snapshot.outputIntents), page, numeric(snapshot.pageCount), source.signal,
        options.available === true, (outputIntent, page, overprint, cancel, colorant) =>
          source.read({ view: 'output-proof', outputIntent, page, overprint, colorant }, cancel));
    });
  }

  async function finalize() {
    const { document, signal } = host;
    if (!document || !signal) return;
    await host.pending;
    if (host.document !== document || signal.aborted || host.lifetime.aborted) return;
    await showPdfFinalization(app, host.scope, document, signal, host.draftDirty);
  }

  const batchOutput: NonNullable<PdfReviewTools['batchOutput']> = purpose => {
    const { document, signal } = host;
    if (!document || !signal) return;
    const total = numeric(host.snapshot.pageCount);
    const range = purpose.startsWith('watermark-') && total <= 200 ? '1–' + total :
      host.selectedPages().join(',') || (total <= (purpose === 'office' ? 80 : 200) ? '1–' + total : String(host.page));
    showPdfBatchOutput(app, host.scope, document, range, host.localFile, signal, purpose);
  };

  function tools() {
    const canCopy = object(host.snapshot.pdfAccess).copy !== false;
    return {
      batchOutput, finalize, inspectProfile,
      ...(hasProcessScreen() ? { processScreenProof: processScreenProof } : {}),
      ...(records(host.snapshot.outputIntents).some(pdfProofableOutputIntent) ? { outputProof: outputProof } : {}),
      ...(canCopy && {
        readThumbnail: (page, signal) => capturePdfSource(host).read({ view: 'page-thumbnail', page }, signal),
        readAlternatePresentation: (presentationId, signal) =>
          capturePdfSource(host).read({ view: 'alternate-presentation-preview', presentationId }, signal),
      }),
    } satisfies Partial<PdfReviewTools>;
  }

  return { finalize, tools, hasProcessScreen, processScreenProof };
}
