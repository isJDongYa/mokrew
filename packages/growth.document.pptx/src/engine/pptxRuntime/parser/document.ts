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
import { hasOoxmlZipSignature, readOoxmlArchive, readOoxmlArchiveSteps, withOoxmlReadBudget, withOoxmlReadBudgetAsync, type OoxmlReadLimits } from '@mokrew/document/opc/opc/package';
import type { PhysicalEntry } from '../presentation/packageInspection.js';
import { inspectPptxPackageSteps } from '../presentation/package.js';
import { validatePptxPackageForOpen } from '../presentation/validation.js';
import { PptxParseError, pptxParseFailure } from './diagnostics.js';
import { finishSteps, runCancellableSteps } from '../workSteps.js';
import { parsePptxPresentationAstSteps } from './presentation.js';

export function parsePptxDocument(input: Uint8Array, options: {limits?:OoxmlReadLimits; signal?:AbortSignal} = {}) {
  try {
    return withOoxmlReadBudget(options,budget=>{
      const document = finishSteps(parseParts(input, false));
      budget.graph(document.ast.source.relationshipSets);
      return document;
    });
  } catch (cause) {
    options.signal?.throwIfAborted();
    throw pptxParseFailure('invalid-presentation',cause,{});
  }
}

export async function openPptxDocument(input: Uint8Array, options: { limits?: OoxmlReadLimits; signal: AbortSignal }) {
  try {
    return await withOoxmlReadBudgetAsync(options, async budget => {
      const document = await runCancellableSteps(parseParts(input, true), options.signal);
      budget.graph(document.ast.source.relationshipSets);
      return document;
    });
  } catch (cause) {
    options.signal.throwIfAborted();
    throw pptxParseFailure('invalid-presentation', cause, {});
  }
}

function* parseParts(input: Uint8Array, cooperative: boolean) {
  if (!hasOoxmlZipSignature(input)) {
    throw new PptxParseError({
      code: 'invalid-signature',
      message: '未找到 OOXML ZIP 文件签名，无法打开演示文稿。',
      location: { byteStart: 0, byteEnd: Math.min(4, input.byteLength) },
    });
  }
  const physicalEntries: Readonly<PhysicalEntry>[] = [];
  let entries: Map<string, Uint8Array>;
  try {
    const capture = (entry: PhysicalEntry) => physicalEntries.push(Object.freeze(entry));
    entries = cooperative
      ? yield* readOoxmlArchiveSteps(input, { packIri: true }, capture)
      : readOoxmlArchive(input, { packIri: true }, capture);
    yield;
  } catch (cause) {
    // The end-of-central-directory record may be preceded by the maximum permitted ZIP comment.
    // Keep the readable byte interval when a malformed archive has no usable central directory.
    throw pptxParseFailure('invalid-archive', cause, {
      byteStart: Math.max(0, input.byteLength - 65_557),
      byteEnd: input.byteLength,
    });
  }
  try {
    const inspection = yield* inspectPptxPackageSteps(entries);
    yield;
    const validation = validatePptxPackageForOpen(entries, inspection);
    yield;
    const ast = yield* parsePptxPresentationAstSteps(entries, inspection, undefined, undefined, validation.inspectSlide);
    yield;
    const conflicts = validation.finish();
    return Object.freeze({
      ast: conflicts.length ? Object.freeze({ ...ast, identityConflicts: conflicts }) : ast,
      entries,
      physicalEntries: Object.freeze(physicalEntries),
    });
  } catch (cause) {
    throw pptxParseFailure('invalid-presentation', cause, {});
  }
}
