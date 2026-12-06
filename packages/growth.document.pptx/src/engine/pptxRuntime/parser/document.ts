import { hasOoxmlZipSignature, readOoxmlArchive } from '@mokrew/document/opc/opc/package';
import type { PhysicalEntry } from '../presentation/packageInspection.js';
import { inspectPptxPackage } from '../presentation/package.js';
import { validatePptxPackageForSave } from '../presentation/validation.js';
import { PptxParseError, pptxParseFailure } from './diagnostics.js';
import { parsePptxPresentationAst } from './presentation.js';

export function parsePptxDocument(input: Uint8Array) {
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
    entries = readOoxmlArchive(input, {}, (entry: PhysicalEntry) => physicalEntries.push(Object.freeze(entry)));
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
    validatePptxPackageForSave(entries, inspection);
    return Object.freeze({
      ast: parsePptxPresentationAst(entries, inspection),
      entries,
      physicalEntries: Object.freeze(physicalEntries),
    });
  } catch (cause) {
    throw pptxParseFailure('invalid-presentation', cause, {});
  }
}
