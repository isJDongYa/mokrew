import { protectPdfPassword } from './engine/pdfRuntime/document/pdfPasswordProtection.js';
import { protectPdfCertificates } from './engine/pdfRuntime/document/pdfPublicKeyProtection.js';
import type { PdfProtectionSettings } from '@mokrew/contracts/document-engine';
import { create } from './format.js';
import { scanComposer } from './scan-compose.js';
import { createBlankPdf } from './blank-pdf.js';
import { labelPrintedPdf } from './print-page-labels.js';
import { inspectPdfSigningIdentities } from './engine/pdfRuntime/editing/pdfSigningIdentity.js';
import { pdfSigningTargets, signPdf } from './engine/pdfRuntime/editing/pdfSigning.js';
import { appendPdfDocumentTimestamp } from './engine/pdfRuntime/editing/pdfDocumentTimestamp.js';
import { canvasSand, file, net, processSand } from '@mokrew/contracts/environment-traits';
import { managedPrograms } from '@mokrew/contracts/domain';
import { join } from 'node:path';
import type { Wiring } from '@mokrew/growth';
import type { GrowthContext } from '@mokrew/growth/module';
import { pdfFastWebCopy } from './fast-web-copy.js';
import { pdfOverprintProof } from './overprint-proof.js';
import { pdfConformanceCopy } from './pdf-conformance-copy.js';

export function start(wiring: Wiring, { store }: GrowthContext) {
  const temporary = join(store.paths.tmp, 'pdf');
  const canvas = wiring.use(canvasSand);
  const network = wiring.use(net);
  const files=wiring.use({...file,operations:['existsSync','readFileSync','mkdirSync','atomicWrite','rmSync']});
  const processes=wiring.use({...processSand,operations:['spawn','openPipe']});
  const programs=wiring.use(managedPrograms);
  const fastWeb=pdfFastWebCopy(files,processes.spawn,programs,join(temporary,'fast-web'));
  const overprint=pdfOverprintProof(files,processes.spawn,programs,join(temporary,'overprint'));
  const conformance=pdfConformanceCopy(files,processes.openPipe,programs,join(temporary,'pdfa'));
  return Object.assign(create(canvas,files,processes,fastWeb,overprint,conformance),scanComposer(canvas), { createBlankPdf, labelPrintedPdf, inspectPdfSigningIdentities, pdfSigningTargets,
      protectPdf: (input: Uint8Array, plan: PdfProtectionSettings) => plan.method === 'certificate' ? protectPdfCertificates(input, plan) : protectPdfPassword(input, plan),
      signPdf: (...args: Parameters<import('@mokrew/contracts/document-engine').PdfSigningEngine['signPdf']>) =>
        signPdf(args[0], args[1], args[2], args[3], args[4], network.request),
      appendPdfDocumentTimestamp: (source: Uint8Array, authority: string, signal?: AbortSignal) =>
        appendPdfDocumentTimestamp(source, authority, network.request, signal),
    });
}
export function release(owner: ReturnType<typeof create>) { return owner.release() }
