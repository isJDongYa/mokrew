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
import { DocumentDevice } from '@mokrew/document/native';
import { create } from './format.js';
import { scanComposer } from './scan-compose.js';
import { createBlankPdf, createPdfFromTemplate } from './blank-pdf.js';
import { inspectPdfSigningIdentities } from './engine/pdfRuntime/editing/pdfSigningIdentity.js';
import { pdfSigningTargets, signPdf } from './engine/pdfRuntime/editing/pdfSigning.js';
import { appendPdfDocumentTimestamp } from './engine/pdfRuntime/editing/pdfDocumentTimestamp.js';
import { canvasSand, file, net, processSand } from '@mokrew/contracts/environment-traits';
import { managedPrograms } from '@mokrew/contracts/domain';
import { join } from 'node:path';
import type { Wiring } from '@mokrew/growth';
import type { StorageContext } from '@mokrew/growth/module';
import { pdfFastWebCopy } from './fast-web-copy.js';
import { pdfConformanceCopy } from './pdf-conformance-copy.js';

export function start(wiring: Wiring, { store, version }: StorageContext) {
  const temporary = join(store.paths.tmp, 'pdf');
  const canvas = new DocumentDevice(wiring.optional(canvasSand), 'PDF 页面光栅化',
    request => ['ocr', 'compare-pdf', 'pdf-image-export', 'pdf-display-tile'].includes(String(request.view)));
  const network = wiring.use(net);
  const files=wiring.use({...file,operations:['existsSync','readFileSync','mkdirSync','atomicWrite','rmSync']});
  const processes=wiring.use({...processSand,operations:['spawn','openPipe']});
  const programs=wiring.use(managedPrograms);
  const fastWeb=pdfFastWebCopy(files,processes.spawn,programs,join(temporary,'fast-web'));
  const conformance=pdfConformanceCopy(files,processes.openPipe,programs,join(temporary,'pdfa'));
  return Object.assign(create(canvas,files,processes,fastWeb,conformance),scanComposer(canvas), { createBlankPdf, createPdfFromTemplate, inspectPdfSigningIdentities, pdfSigningTargets,
      signPdf: (...args: Parameters<import('@mokrew/contracts/document-engine').PdfSigningEngine['signPdf']>) =>
        signPdf(args[0], args[1], args[2], args[3], args[4], network.request),
      appendPdfDocumentTimestamp: (source: Uint8Array, authority: string, signal?: AbortSignal) =>
        appendPdfDocumentTimestamp(source, authority, network.request, version, signal),
    });
}
export function release(owner: ReturnType<typeof create>) { return owner.release() }
