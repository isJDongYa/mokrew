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
import { extractPdfAcroFormFields } from '../document/pdfAcroformStructure.js';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { isPdfDict, objectKey } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfAuthoredContentDraft } from './pdfAuthoredContentDraft.js';
import { addPdfImageObjects, pdfImportedImage } from './pdfImageReplacement.js';
import { parseRefSnapshot } from './pdfEditingValidation.js';
import { resolvedPdfDict } from './pdfSessionMutationValues.js';
import { pdfDict, pdfName } from '@mokrew/document/pdf/syntax/pdfObjectValues';

type Command = { fieldId: string; widgetId: string; mimeType: string; dataBase64: string };
type Ref = { kind: 'ref'; objectNumber: number; generationNumber: number };

export function pdfSignatureAppearancePlan(document: PdfDocumentModel, command: Command) {
  const field = extractPdfAcroFormFields(document).find(item =>
    item.id === command.fieldId && item.type === 'Sig' && item.terminal && typeof item.ref === 'string');
  if (!field || ((field.flags ?? 0) & 1) !== 0) throw new Error('Choose a writable PDF signature field');
  const fieldRef = parseRefSnapshot(field.ref);
  const fieldObject = fieldRef && document.objects.get(objectKey(fieldRef.objectNumber, fieldRef.generationNumber))?.value;
  if (!isPdfDict(fieldObject) || fieldObject.entries.V != null)
    throw new Error('A signed PDF field appearance cannot be changed');
  const widget = field.widgets?.find((item: { id: string; ref?: string; rect?: [number, number, number, number] }) => item.id === command.widgetId);
  const ref = widget?.ref && parseRefSnapshot(widget.ref);
  const annotation = ref && document.objects.get(objectKey(ref.objectNumber, ref.generationNumber))?.value;
  if (!ref || !widget?.rect || !isPdfDict(annotation)) throw new Error('Choose a widget within the selected signature field');
  const [left, bottom, right, top] = widget.rect;
  const width = Math.abs(right - left);
  const height = Math.abs(top - bottom);
  if (![width, height].every(size => Number.isFinite(size) && size > 0 && size <= 10_000_000)) throw new Error('PDF signature widget has invalid bounds');
  return { ref, annotation, width, height, image: pdfImportedImage(command) };
}

export function writePdfSignatureAppearance(
  document: PdfDocumentModel, command: Command, nextRef: () => Ref, addObject: (ref: Ref, value: import('@mokrew/document/pdf/syntax/pdfValues').PdfValue) => void,
) {
  const { ref, annotation, width, height, image } = pdfSignatureAppearancePlan(document, command);
  const resource = addPdfImageObjects(image, nextRef, addObject);
  const scale = Math.min(width / image.width, height / image.height);
  const scaledWidth = image.width * scale;
  const scaledHeight = image.height * scale;
  const matrix = [scaledWidth, 0, 0, scaledHeight, (width - scaledWidth) / 2, (height - scaledHeight) / 2];
  const appearance = nextRef();
  addObject(appearance, pdfAuthoredContentDraft([
    { operator: 'q', operands: [] },
    { operator: 'cm', operands: matrix.map(value => Number(value.toFixed(8))) },
    { operator: 'Do', operands: [pdfName('MokrewSignature')] },
    { operator: 'Q', operands: [] },
  ], {
    Type: pdfName('XObject'), Subtype: pdfName('Form'), FormType: 1, BBox: [0, 0, width, height],
    Resources: pdfDict({ XObject: pdfDict({ MokrewSignature: resource }) }),
  }));
  const original = resolvedPdfDict(document, annotation.entries.AP)?.entries;
  addObject(ref, pdfDict({ ...annotation.entries, AP: pdfDict({ ...original, N: appearance }) }));
}
