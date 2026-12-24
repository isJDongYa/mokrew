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
import type { PdfAnnotationInputs } from './pdfAnnotationCommands.js';

type ReviewUpdate = PdfAnnotationInputs['pdf.updateAnnotationReviewMetadata'];
import type { PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { checkedPdfTimestamp } from '../syntax/pdfDate.js';
import { isPdfName } from '@mokrew/document/pdf/syntax/pdfValues';
import { validatePdfTextString } from './pdfEditingValidation.js';
import { pdfAnnotationCanHavePopup } from '../document/pdfAnnotationTypes.js';

const PDF_MARKUP_ANNOTATION_ADDITIONS = new Set([
    'pdf.addTextAnnotation', 'pdf.addReplyAnnotation', 'pdf.addStampAnnotation',
    'pdf.addCaretAnnotation', 'pdf.addFileAttachmentAnnotation', 'pdf.addTextMarkupAnnotation', 'pdf.addFreeTextAnnotation',
    'pdf.addInkAnnotation', 'pdf.addShapeAnnotation',
]);

const PDF_MARKUP_ANNOTATION_UPDATES = new Set([
    'pdf.updateTextAnnotation', 'pdf.updateStampAnnotation', 'pdf.updateCaretAnnotation', 'pdf.updateFileAttachmentAnnotation',
    'pdf.updateTextMarkupAnnotation', 'pdf.updateFreeTextAnnotation',
    'pdf.updateInkAnnotation', 'pdf.updateShapeAnnotation',
    'pdf.setAnnotationState', 'pdf.updateAnnotationReviewMetadata',
]);

export function validatePdfAnnotationReviewMetadataCommand(command: ReviewUpdate, entries: Record<string, PdfValue>) {
    const subtype = isPdfName(entries.Subtype) ? entries.Subtype.value : undefined;
    if (!subtype || !pdfAnnotationCanHavePopup(subtype)) {
        throw new Error(`PDF review metadata requires a markup annotation, received ${subtype ?? 'unknown'}`);
    }
    if (command.authorName === undefined && command.subject === undefined) {
        throw new TypeError('PDF review metadata update must change authorName or subject');
    }
    validateOptionalReviewText(command.authorName, 'authorName');
    validateOptionalReviewText(command.subject, 'subject');
}

export function updatePdfAnnotationReviewMetadataEntries(entries: Record<string, PdfValue>, command: ReviewUpdate) {
    const next = { ...entries };
    updateOptionalEntry(next, 'T', command.authorName);
    updateOptionalEntry(next, 'Subj', command.subject);
    if (command.modifiedAt) next.M = command.modifiedAt;
    return next;
}

export function withPdfAnnotationTimestamps<T extends {kind?: string; createdAt?: string; modifiedAt?: string}>(command: T, clock: { now(): Date } | undefined) {
    if (!command.kind) return command;
    if (!PDF_MARKUP_ANNOTATION_ADDITIONS.has(command.kind)
        && !PDF_MARKUP_ANNOTATION_UPDATES.has(command.kind)) return command;
    const adding = PDF_MARKUP_ANNOTATION_ADDITIONS.has(command.kind);
    const created = adding && command.createdAt !== undefined ? checkedPdfTimestamp(command.createdAt) : undefined;
    const modified = command.modifiedAt !== undefined ? checkedPdfTimestamp(command.modifiedAt) : undefined;
    const source = modified ?? created ?? pdfDateString(clock?.now?.());
    if (!source) return command;
    // Numeric UTC keeps the instant while allowing readers that require the
    // offset fields to parse it. Imported dates and replay bypass this step.
    const numericZone = (value: string) => value.replace(/Z$/u, "+00'00'");
    const timestamp = numericZone(checkedPdfTimestamp(source));
    return adding ? { ...command, createdAt:numericZone(created ?? source), modifiedAt:timestamp }
        : { ...command, modifiedAt:timestamp };
}

export function pdfAnnotationTimestampEntries(command: {createdAt?:string; modifiedAt?:string}) {
    return {
        ...(command.createdAt ? { CreationDate: command.createdAt } : {}),
        ...(command.modifiedAt ? { M: command.modifiedAt } : {}),
    };
}

function validateOptionalReviewText(value: string | null | undefined, field: string) {
    if (value === undefined || value === null) return;
    if (typeof value !== 'string' || !value.trim()) {
        throw new TypeError(`PDF review ${field} must be a non-empty string or null`);
    }
    validatePdfTextString(value);
}

function updateOptionalEntry(entries: Record<string, PdfValue>, key: string, value: string | null | undefined) {
    if (value === undefined) return;
    if (value === null) delete entries[key];
    else entries[key] = value.trim();
}

export function pdfDateString(value: Date | string | number | null | undefined) {
    if (value === undefined || value === null) return undefined;
    const date = value instanceof Date ? value : new Date(value);
    if (!Number.isFinite(date.getTime())) throw new TypeError('PDF editing clock returned an invalid date');
    const part = (number: number) => String(number).padStart(2, '0');
    return `D:${date.getUTCFullYear()}${part(date.getUTCMonth() + 1)}${part(date.getUTCDate())}${part(date.getUTCHours())}${part(date.getUTCMinutes())}${part(date.getUTCSeconds())}Z`;
}
