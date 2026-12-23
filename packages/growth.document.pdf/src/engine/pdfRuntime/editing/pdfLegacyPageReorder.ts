import type { PdfRefValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { randomBytes } from 'node:crypto';
import { isDeepStrictEqual } from 'node:util';
import { effectivePdfVersion } from '@mokrew/document/pdf/document/pdfVersion';
import { inspectPdfLinearization } from '../document/pdfLinearization.js';
import { isPdfDict, isPdfName, isPdfRef, objectKey } from '@mokrew/document/pdf/syntax/pdfValues';
import { editablePageTreeContext, effectiveVirtualPages } from './pdfPageSequence.js';

const referenceKey = (ref: PdfRefValue) => objectKey(ref.objectNumber, ref.generationNumber);
const supportedVersions = new Set(['1.4', '1.5', '1.6', '1.7']);

function isStructuralValue(value: PdfValue): boolean {
  if (value === null || typeof value === 'boolean' || Number.isFinite(value)) return true;
  if (isPdfName(value)) return true;
  if (isPdfRef(value)) return Number.isSafeInteger((value as Record<string, any>).objectNumber) && Number.isSafeInteger((value as Record<string, any>).generationNumber);
  if (Array.isArray(value)) return value.every(isStructuralValue);
  return isPdfDict(value) && Object.values(value.entries).every(isStructuralValue);
}

/** An RC4 increment may reorder a flat page tree without encrypting any new bytes. */
export function openPdfLegacyPageReorder(locked: Record<string, any>, authenticated: Record<string, any>) {
  const { security, catalog } = authenticated;
  const { Encrypt, ID, AuthCode } = locked.trailer.entries;
  const encryption = locked.resolve(Encrypt);
  const bits = encryption?.entries?.Length ?? 40;
  const { method, keyLengthBits, authenticatedAs } = security.decryption;
  const passwordProtected = security.filter === 'Standard' && security.revision === 3;
  const certificateProtected = security.filter === 'Adobe.PubSec' && security.subFilter === 'adbe.pkcs7.s4';
  if (!(passwordProtected || certificateProtected) || security.version !== 2
    || method !== 'RC4' || authenticatedAs !== 'owner' || bits !== keyLengthBits
    || !Number.isInteger(bits) || bits < 40 || bits > 128 || bits % 8 !== 0
    || !supportedVersions.has(effectivePdfVersion(authenticated as Parameters<typeof effectivePdfVersion>[0])!)
    || !isPdfRef(Encrypt) || !isPdfDict(encryption) || !Array.isArray(ID) || ID.length !== 2
    || typeof ID[0] !== 'string' || !ID[0].length || typeof ID[1] !== 'string'
    || encryption.entries.CF !== undefined || encryption.entries.StmF !== undefined
    || encryption.entries.StrF !== undefined || encryption.entries.EFF !== undefined
    || encryption.entries.EncryptMetadata !== undefined
    || security.integrity || AuthCode !== undefined
    || catalog.entries.PageLabels !== undefined || catalog.entries.StructTreeRoot !== undefined
    || catalog.entries.Perms !== undefined || catalog.entries.Collection !== undefined
    || authenticated.getPageTree().repairs.length || inspectPdfLinearization(authenticated as PdfDocumentModel)) return;
  if (locked.originalBytes !== authenticated.originalBytes && !locked.originalBytes.equals(authenticated.originalBytes)) return;

  const pages = authenticated.getPages();
  if (pages.length < 2) return;
  let tree;
  try {
    tree = editablePageTreeContext(authenticated as PdfDocumentModel, pages);
  } catch {
    return;
  }
  if (tree.nodes.size !== 1 || !isStructuralValue(tree.root)) return;
  const rootKey = referenceKey(tree.rootRef);
  const { Kids, ...originalEntries } = tree.root.entries;
  const originalOrder = Kids.map(referenceKey).sort();

  let open = true;
  return {
    buildMutation(model: PdfDocumentModel, commands: any[]) {
      const current = model.getPages();
      if (commands.some(command => command.kind !== 'pdf.movePage'
        && (command.kind !== 'pdf.keepPages' || command.pageNumbers.length !== current.length))) {
        throw new Error('此旧版加密 PDF 只允许移动页面。');
      }
      const reordered = effectiveVirtualPages(current, commands).map(({ pageRef }) => pageRef);
      return { objects: [{ ref: tree.rootRef, value: { kind: 'dict', entries: { ...tree.root.entries, Kids: reordered } } }] };
    },
    matches(model: PdfDocumentModel) { return open && model === authenticated; },
    protectObject(_model: unknown, ref: PdfRefValue, value: PdfValue) {
      if (!open || referenceKey(ref) !== rootKey || !isPdfDict(value) || !isStructuralValue(value)) {
        throw new Error('Legacy PDF encryption only permits a structural page-tree update');
      }
      const { Kids: reordered, ...unchanged } = value.entries;
      if (!Array.isArray(reordered) || reordered.length !== Kids.length || !reordered.every(isPdfRef)
        || !isDeepStrictEqual(reordered.map(referenceKey).sort(), originalOrder)
        || !isDeepStrictEqual(unchanged, originalEntries)) {
        throw new Error('Legacy PDF encryption only permits rearranging the original page references');
      }
      return value;
    },
    trailer() {
      return {
        Encrypt,
        ID: [{ kind: 'hex-bytes', data: Buffer.from(ID[0], 'latin1') }, { kind: 'hex-bytes', data: randomBytes(16) }],
      };
    },
    close() { open = false; },
  };
}
