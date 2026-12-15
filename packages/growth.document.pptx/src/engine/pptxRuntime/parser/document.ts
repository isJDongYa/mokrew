import { hasOoxmlZipSignature, readOoxmlArchive, withOoxmlReadBudget, type OoxmlReadLimits } from '@mokrew/document/opc/opc/package';
import type { PhysicalEntry } from '../presentation/packageInspection.js';
import { inspectPptxPackage } from '../presentation/package.js';
import { validatePptxPackageForOpen } from '../presentation/validation.js';
import { PptxParseError, pptxParseFailure } from './diagnostics.js';
import { parsePptxPresentationAst } from './presentation.js';

export function parsePptxDocument(input: Uint8Array, options: {limits?:OoxmlReadLimits; signal?:AbortSignal} = {}) {
  try {
    return withOoxmlReadBudget(options,budget=>{
      const document = parseParts(input);
      budget.graph(document.ast.source.relationshipSets);
      return document;
    });
  } catch (cause) {
    options.signal?.throwIfAborted();
    throw pptxParseFailure('invalid-presentation',cause,{});
  }
}

function parseParts(input:Uint8Array) {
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
    entries = readOoxmlArchive(input, { packIri: true }, (entry: PhysicalEntry) => physicalEntries.push(Object.freeze(entry)));
  } catch (cause) {
    // The end-of-central-directory record may be preceded by the maximum permitted ZIP comment.
    // Keep the readable byte interval when a malformed archive has no usable central directory.
    throw pptxParseFailure('invalid-archive', cause, {
      byteStart: Math.max(0, input.byteLength - 65_557),
      byteEnd: input.byteLength,
    });
  }
  try {
    const inspection = inspectPptxPackage(entries);
    const conflicts = validatePptxPackageForOpen(entries, inspection);
    const ast = parsePptxPresentationAst(entries, inspection);
    return Object.freeze({
      ast: conflicts.length ? Object.freeze({ ...ast, identityConflicts: conflicts }) : ast,
      entries,
      physicalEntries: Object.freeze(physicalEntries),
    });
  } catch (cause) {
    throw pptxParseFailure('invalid-presentation', cause, {});
  }
}
