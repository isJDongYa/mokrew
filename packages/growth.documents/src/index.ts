import { Documents, documentOperations } from './documents.js';
import { operationsFor } from '@mokrew/contracts/operations';
import { resources, toolkit, context } from '@mokrew/contracts/domain';
import { managedCredential, file } from '@mokrew/contracts/environment-traits';
import { createDocxEngine, createPdfEngine, createPptxEngine, createXlsxEngine, documentEngine, pdfProtectionEngine, pdfSigningEngine, printPdfEngine, scanPdfEngine } from '@mokrew/contracts/document-engine';
import type { DocumentEngine } from '@mokrew/contracts/document-engine';
import type { Trait } from '@mokrew/trait';
import type { Wiring } from '@mokrew/growth';
import type { GrowthContext } from '@mokrew/growth/module';
export function start(wiring: Wiring, { store }: GrowthContext) {
  const owner = new Documents(store, wiring.use(resources), wiring.use(toolkit), wiring.use({ ...file, operations: [...file.operations, 'atomicWriteNew', 'lstatSync'] }), wiring.use(managedCredential),
    format => wiring.optional(documentEngine(format)), wiring.use(context).context, () => wiring.optional(scanPdfEngine), () => wiring.optional(printPdfEngine),
    () => wiring.optional(pdfSigningEngine), () => wiring.optional(pdfProtectionEngine), () => wiring.optional(createDocxEngine), () => wiring.optional(createXlsxEngine),
    () => wiring.optional(createPptxEngine), () => wiring.optional(createPdfEngine));
  const operations = operationsFor(owner, documentOperations);
  // Keep a mounted presentation alive until its last read, edit, export or
  // print job settles, even if the UI removes the tab in the meantime.
  for (const key of ['document.status','document.preview','document.resource','document.mode',
    'document.command','document.save','document.download'] as const) {
    const operation = operations[key];
    operations[key] = (args, signal) => owner.presentationEditors.hold(args, () => operation(args, signal));
  }
  return Object.assign(owner, operations);
}
export function release(owner: Documents) { return owner.close() }
export function validateProvider(owner: Documents, contract: Trait, candidate: object) {
  return owner.validateProvider(contract, candidate as DocumentEngine);
}
