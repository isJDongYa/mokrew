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
import { readOoxmlArchive, writeOoxmlArchive, writeOoxmlArchiveReusingParts } from '@mokrew/document/opc/opc/package';
import { inspectOoxmlDigitalSignatures } from '@mokrew/document/opc/ooxml/digitalSignatures';
import { discoverOoxmlDigitalSignatureParts, parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
import type { PptxPresentationSnapshot } from '../ast/model.js';
import { validatePptxPackageForSave } from '../presentation/validation.js';
import { writeDeliveryCopy } from './deliveryCopy.js';
import { restorePptxOpaqueMarkup, type ModelSlide } from './opaqueMarkup.js';
import { materializePptxPresentationAst } from './presentationMaterializer.js';

type Parts = ReadonlyMap<string, Uint8Array>;
type Snapshot = PptxPresentationSnapshot<{ readonly conformance: 'strict' | 'transitional'; readonly slides?: readonly ModelSlide[] }>
  & { source?: Parameters<typeof validatePptxPackageForSave>[2] };

function changedParts(original: Parts, compiled: Parts): readonly string[] {
  return Object.freeze([...new Set([...original.keys(), ...compiled.keys()])]
    .filter(part => {
      const before = original.get(part);
      const after = compiled.get(part);
      return before !== after && (!before || !after || Buffer.compare(before, after) !== 0);
    }).sort());
}

function assessSignatures(original: Parts, source: Parts, compiled: Parts, ast: Snapshot, changes: readonly string[]) {
  const previous = discoverOoxmlDigitalSignatureParts(original, {packIri:true}) as readonly string[];
  if (!previous.length) return 'unsigned';
  if (!changes.length) return 'unchanged';
  const remaining = discoverOoxmlDigitalSignatureParts(compiled, {packIri:true}) as readonly string[];
  if (!remaining.length && (ast.signatureRemoval || (source !== original && !discoverOoxmlDigitalSignatureParts(source, {packIri:true}).length))) {
    return 'removed';
  }
  if (remaining.length !== previous.length || previous.some(part => !remaining.includes(part) || changes.includes(part))) {
    throw new Error('PPTX compilation would change the original package signatures');
  }
  const { signatures } = inspectOoxmlDigitalSignatures(compiled, parseOoxmlPackageModel(compiled, {packIri:true}));
  if (signatures.length !== previous.length || signatures.some(({ status }) => status !== 'integrity-valid')) {
    throw new Error('PPTX compilation cannot preserve integrity across the original signature coverage');
  }
  return 'preserved';
}

// Validate the actual writer output against the exact parts whose declarations,
// references and signatures were checked above. Never publish a reparsed AST.
function verifyPptxArchive(bytes: Uint8Array, expected: Parts) {
  let written: Parts;
  try {
    written = readOoxmlArchive(bytes, { packIri: true });
  } catch (cause) {
    throw new Error('PPTX 输出归档校验失败。', { cause });
  }
  if (written.size !== expected.size) throw new Error('PPTX 输出归档部件数量与编译结果不符。');
  for (const [path, payload] of expected) {
    const actual = written.get(path);
    if (!actual || Buffer.compare(actual, payload) !== 0) {
      throw new Error('PPTX 输出归档与已校验部件不符 ' + path);
    }
  }
}

export function compilePptxArchive(ast: Snapshot, sourceEntries: Parts, originalEntries: Parts = sourceEntries,
  options: { readonly incrementalFrom?: Uint8Array } = {}) {
  const slideBindings = new Map<string, { partPath: string; relationshipId: string }>();
  const entries = materializePptxPresentationAst(ast as typeof ast & Parameters<typeof materializePptxPresentationAst>[0], sourceEntries, slideBindings);
  const rewritten = restorePptxOpaqueMarkup(entries, sourceEntries, ast.source?.opaqueMarkup, ast.presentation.slides);
  if (ast.deliveryCopy) writeDeliveryCopy(entries, ast.deliveryCopy);
  const validated = validatePptxPackageForSave(entries, slideBindings, ast.source, rewritten);
  if (validated.conformance !== ast.presentation.conformance) {
    throw new Error('Compiled PPTX conformance differs from the presentation AST');
  }
  const changes = changedParts(originalEntries, entries);
  const signatureState = assessSignatures(originalEntries, sourceEntries, entries, ast, changes);
  const archive = options.incrementalFrom ? writeOoxmlArchiveReusingParts(entries, options.incrementalFrom, { packIri: true })
    : { bytes: writeOoxmlArchive(entries), reusedParts: [] };
  verifyPptxArchive(archive.bytes, entries);
  return Object.freeze({
    bytes: archive.bytes,
    archiveMode: archive.reusedParts.length ? 'incremental' : 'full',
    reusedParts: Object.freeze(archive.reusedParts),
    regeneratedCount: entries.size - archive.reusedParts.length,
    conformance: validated.conformance as Snapshot['presentation']['conformance'],
    changedParts: changes,
    signatureState,
  });
}
