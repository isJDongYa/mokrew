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
import { isObject } from '@mokrew/contracts/field-values';
import type { DocumentReviews } from './compatibility/index.js';
import { Documents, documentOperations } from './documents.js';
import { operationsFor } from '@mokrew/contracts/operations';
import { resources, toolkit, context } from '@mokrew/contracts/domain';
import { managedCredential } from '@mokrew/contracts/environment-traits';
import { createDocxEngine, createPdfEngine, createPptxEngine, createXlsxEngine, documentEngine, pdfProtectionEngine, pdfSigningEngine, printRasterizer, scanPdfEngine } from '@mokrew/contracts/document-engine';
import type { DocumentEngine } from '@mokrew/contracts/document-engine';
import { trait } from '@mokrew/growth';
import type { DocumentStorage, DocumentFiles } from './storage/index.js';
import type { DocumentCatalogue } from '@mokrew/contracts/document-tools';
import type { Trait } from '@mokrew/trait';
import type { Wiring } from '@mokrew/growth';
import type { StorageContext } from '@mokrew/growth/module';
export function start(wiring: Wiring, { store }: StorageContext) {
  const scope = { ...toolkit, operations: ['scope', 'path', 'plan'] };
  const fileAccess = trait<Omit<DocumentFiles, keyof DocumentStorage>>('sand.file', 'call', 'mkdirSync', 'readdirSync',
    'existsSync', 'statSync', 'lstatSync', 'realpathSync', 'readFileSync', 'unlinkSync', 'rmdirSync');
  const reviews = trait<DocumentReviews>('mokrew.documents.reviews', 'call', 'inspect');
  const publication = trait<DocumentStorage>('mokrew.documents.storage', 'call', 'readVersion', 'initializeBackups',
    'cleanBackups', 'stageBackup', 'settleBackup', 'readBackup', 'atomicWrite', 'atomicWriteNew', 'verifyStaging', 'reconcile');
  const files = { ...wiring.use(fileAccess), ...wiring.use(publication, './storage') };
  const owner = new Documents(store, wiring.use(resources), wiring.use(scope), files, wiring.use(managedCredential),
    format => wiring.optional(documentEngine(format)), wiring.use(context).context, () => wiring.optional(scanPdfEngine), () => wiring.optional(printRasterizer),
    () => wiring.optional(pdfSigningEngine), () => wiring.optional(pdfProtectionEngine), () => wiring.optional(createDocxEngine), () => wiring.optional(createXlsxEngine),
    () => wiring.optional(createPptxEngine), () => wiring.optional(createPdfEngine),
    () => wiring.use(reviews, './compatibility'));
  const engines = wiring.declaration.needs.filter(need => need.trait.id.startsWith('mokrew.document.engine.') && wiring.available(need.trait));
  if (engines.length) {
    const catalogue = trait<DocumentCatalogue>('mokrew.documents.catalogue', 'call', 'install');
    wiring.use(catalogue, './tools').install(owner.toolHandlers(), engines.map(need => need.trait.id.slice('mokrew.document.engine.'.length)));
  }
  const operations = operationsFor(owner, documentOperations);
  // Keep a mounted presentation alive until its last read, edit, export or
  // print job settles, even if the UI removes the tab in the meantime.
  for (const key of ['document.status','document.preview','document.resource','document.mode',
    'document.command','document.save','document.download'] as const) {
    const operation = operations[key];
    operations[key] = (args, signal) => wiring.hold(async () =>
      owner.presentationEditors.hold(args, () => operation(args, signal)));
  }
  return Object.assign(owner, operations);
}
export function release(owner: Documents) { return owner.close() }
const engineContracts = new Map((['docx', 'xlsx', 'pptx', 'pdf'] as const).map(format => {
  const contract = documentEngine(format);
  return [contract.id, contract.operations] as const;
}));
function isEngine(value: object, methods: readonly string[]): value is DocumentEngine {
  return isObject(value) && methods.every(name => typeof value[name] === 'function');
}
export function validateProvider(owner: Documents, contract: Trait, candidate: object) {
  const methods = engineContracts.get(contract.id);
  if (!methods) return Promise.resolve(() => {});
  if (!isEngine(candidate, methods)) throw new TypeError('候选文档引擎的接口不完整');
  return owner.validateProvider(contract, candidate);
}
export function providerReplaced(owner: Documents, contract: Trait, previous: object, current: object) {
  const methods = engineContracts.get(contract.id);
  if (!methods) return;
  if (!isEngine(previous, methods) || !isEngine(current, methods)) throw new TypeError('文档引擎的接口不完整');
  owner.providerReplaced(contract, previous, current);
}
