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
import { either, finite, optional, reader, shape, text } from '@mokrew/contracts/response-checks';
import { isList, isObject, type Fields } from '@mokrew/contracts/field-values';
import { isPdfCommandKind, pdfCommandChecks } from '@mokrew/document/pdf/document/pdfCommandInputs';
import type { Pdf2DocumentEditCommand } from '../engine/pdfRuntime/pdfTypes.js';

type UiOperation<T> = T extends { kind: `pdf.${infer Name}` }
  ? { operation: Name } & Omit<T, 'kind'>
  : never;

export type PdfOperation = UiOperation<Pdf2DocumentEditCommand>;
export type PdfTableCellEdit = {
  operation: 'replaceTableCellText';
  documentId: string;
  revision: number;
  pageNumber: number;
  tableId: string;
  cellId: string;
  tableRow: number;
  tableColumn: number;
  columnEdges: number[];
  confirmInferred: true;
  confirmBoundaries: true;
  text: string;
};
// A UI selection points at an AST node. The engine resolves its stream and
// operator offsets against the live revision before decoding the command.
export const readPdfTarget = reader(either(
  shape({ nodeId: text, documentId: optional(text), revision: optional(finite) }),
  shape({ streamObjectNumber: finite, streamGenerationNumber: finite, operatorIndex: finite }),
), 'PDF edit target');
type Targeted = { target: ReturnType<typeof readPdfTarget>; pageNumber: number };
export type PdfImageCrop = { left: number; bottom: number; right: number; top: number };
type ImageAdjustment = Targeted & { imageName: string } & (
  | ({ operation: 'setImageCrop' } & PdfImageCrop)
  | ({ operation: 'setImagePlacement' } & PdfPlacement)
);
type TextReplacement = Targeted & (
  | { operation: 'replaceText'; replacements: { start: number; end: number; text: string }[] }
  | { operation: 'setTextBlockGeometry'; text: string }
);
export type PdfOperationInput = PdfOperation | ImageAdjustment | TextReplacement;
type TransformObjects = {
  operation: 'transformPageObjects'; pageNumber: number; aroundCenter: boolean;
  members: { type: 'path' | 'form'; target: ReturnType<typeof readPdfTarget> }[];
  pageTransform: number[];
};
export type PdfEdit = PdfOperationInput | PdfTableCellEdit | TransformObjects | { operation: 'batch'; edits: PdfOperationInput[] };

export type PdfPlacement = { x: number; y: number; width: number; height: number; rotation?: number };

export function pdfId(value: unknown): string {
  if (typeof value !== 'string' || !value) throw new TypeError('Missing PDF object identifier');
  return value;
}

// A saved draft or a command returned by a query may have crossed the RPC
// boundary. Check its structure without changing the revision or the target.
function isOperation(edit: Fields): edit is PdfOperation {
  if (typeof edit.operation !== 'string' || Object.hasOwn(edit, 'kind')) return false;
  const kind = 'pdf.' + edit.operation;
  return isPdfCommandKind(kind) && pdfCommandChecks[kind](edit);
}

export function pdfOperation(input: unknown): PdfOperation {
  if (!isObject(input) || !isOperation(input)) throw new TypeError('Invalid PDF editor operation');
  return input;
}

export function projectedPdfEdit(edit: unknown): PdfOperation | { operation: 'batch'; edits: PdfOperation[] } {
  if (!isObject(edit)) throw new TypeError('Invalid PDF edit');
  if (edit.operation !== 'batch') return pdfOperation(edit);
  if (Object.hasOwn(edit, 'kind') || !isList(edit.edits) || !edit.edits.length || edit.edits.length > 1000) {
    throw new TypeError('Invalid PDF edit batch');
  }
  return { ...edit, operation: 'batch', edits: edit.edits.map(pdfOperation) };
}
