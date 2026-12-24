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
import { type PdfOutputValue } from '@mokrew/document/pdf/document/pdfIncrementalUpdate';
import { isList } from '@mokrew/contracts/field-values';
import type { Pdf2DocumentEditCommand } from '../pdfTypes.js';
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
  if (isPdfRef(value)) return Number.isSafeInteger(value.objectNumber) && Number.isSafeInteger(value.generationNumber);
  if (isList(value)) return value.every(isStructuralValue);
  return isPdfDict(value) && Object.values(value.entries).every(isStructuralValue);
}

/** An RC4 increment may reorder a flat page tree without encrypting any new bytes. */
export function openPdfLegacyPageReorder(locked: PdfDocumentModel, authenticated: PdfDocumentModel) {
  const { security, catalog } = authenticated;
  const { Encrypt, ID, AuthCode } = locked.trailer.entries;
  const encryption = locked.resolve(Encrypt);
  if (security.decryption.status !== 'authenticated' || !isPdfDict(encryption)) return;
  const bits = encryption.entries.Length ?? 40;
  const { method, keyLengthBits, authenticatedAs } = security.decryption;
  const passwordProtected = security.filter === 'Standard' && security.revision === 3;
  const certificateProtected = security.filter === 'Adobe.PubSec' && security.subFilter === 'adbe.pkcs7.s4';
  if (!(passwordProtected || certificateProtected) || security.version !== 2
    || method !== 'RC4' || authenticatedAs !== 'owner' || bits !== keyLengthBits
    || !Number.isInteger(bits) || bits < 40 || bits > 128 || bits % 8 !== 0
    || !supportedVersions.has(effectivePdfVersion(authenticated) ?? '')
    || !isPdfRef(Encrypt) || !isList(ID) || ID.length !== 2
    || typeof ID[0] !== 'string' || !ID[0].length || typeof ID[1] !== 'string'
    || encryption.entries.CF !== undefined || encryption.entries.StmF !== undefined
    || encryption.entries.StrF !== undefined || encryption.entries.EFF !== undefined
    || encryption.entries.EncryptMetadata !== undefined
    || security.integrity || AuthCode !== undefined
    || catalog.entries.PageLabels !== undefined || catalog.entries.StructTreeRoot !== undefined
    || catalog.entries.Perms !== undefined || catalog.entries.Collection !== undefined
    || authenticated.getPageTree().repairs.length || inspectPdfLinearization(authenticated)) return;
  if (locked.originalBytes !== authenticated.originalBytes && !locked.originalBytes.equals(authenticated.originalBytes)) return;

  const permanentId=ID[0];
  const pages = authenticated.getPages();
  if (pages.length < 2) return;
  let tree: ReturnType<typeof editablePageTreeContext>;
  try {
    tree = editablePageTreeContext(authenticated, pages);
  } catch {
    return;
  }
  if (tree.nodes.size !== 1 || !isStructuralValue(tree.root)) return;
  const rootKey = referenceKey(tree.rootRef);
  const { Kids, ...originalEntries } = tree.root.entries;
  if (!isList(Kids) || !Kids.every(isPdfRef)) return;
  const originalOrder = Kids.map(referenceKey).sort();

  let open = true;
  return {
    buildMutation(model: PdfDocumentModel, commands: readonly Pdf2DocumentEditCommand[]) {
      const current = model.getPages();
      if (commands.some(command => command.kind !== 'pdf.movePage'
        && (command.kind !== 'pdf.keepPages' || command.pageNumbers.length !== current.length))) {
        throw new Error('此旧版加密 PDF 只允许移动页面。');
      }
      const reordered = effectiveVirtualPages(current, commands).map(({ pageRef }) => {
        if (!pageRef) throw new Error('Legacy PDF page has no indirect reference');
        return pageRef;
      });
      return { objects: [{ ref: tree.rootRef, value: { kind: 'dict' as const, entries: { ...tree.root.entries, Kids: reordered } } }] };
    },
    matches(model: PdfDocumentModel) { return open && model === authenticated; },
    protectObject(_model: unknown, ref: PdfRefValue, value: PdfValue) {
      if (!open || referenceKey(ref) !== rootKey || !isPdfDict(value) || !isStructuralValue(value)) {
        throw new Error('Legacy PDF encryption only permits a structural page-tree update');
      }
      const { Kids: reordered, ...unchanged } = value.entries;
      if (!isList(reordered) || reordered.length !== Kids.length || !reordered.every(isPdfRef)
        || !isDeepStrictEqual(reordered.map(referenceKey).sort(), originalOrder)
        || !isDeepStrictEqual(unchanged, originalEntries)) {
        throw new Error('Legacy PDF encryption only permits rearranging the original page references');
      }
      return value;
    },
    trailer(): Record<string, PdfOutputValue> {
      return {
        Encrypt,
        ID: [{ kind: 'hex-bytes', data: Buffer.from(permanentId, 'latin1') }, { kind: 'hex-bytes', data: randomBytes(16) }],
      };
    },
    close() { open = false; },
  };
}
