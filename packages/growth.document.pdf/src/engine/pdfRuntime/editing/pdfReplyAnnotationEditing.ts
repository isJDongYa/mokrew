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
import type { PdfAnnotationInputs, Reply } from './pdfAnnotationCommands.js';
import type { PdfRefValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { encodeFormValue as encodeTextValue } from './pdfTextAppearanceEditing.js';
import { isPdfName, isPdfRef } from '@mokrew/document/pdf/syntax/pdfValues';
import { parseRefSnapshot, validatePdfTextString, validateRgb } from './pdfEditingValidation.js';

export const PDF_ANNOTATION_STATES = Object.freeze({
    Marked: Object.freeze(['Marked', 'Unmarked']),
    Review: Object.freeze(['None', 'Accepted', 'Rejected', 'Cancelled', 'Completed']),
});

function reviewStates(key: string | undefined) {
    return key === 'Marked' || key === 'Review' ? PDF_ANNOTATION_STATES[key] : undefined;
}

export function validatePdfReplyAnnotationCommand(command: Reply) {
    const geometry = ['x', 'y', 'width', 'height'] as const;
    if (geometry.some((key) => !Number.isFinite(command[key]))) {
        throw new TypeError('PDF reply annotation geometry requires finite x, y, width, and height');
    }
    if (command.width <= 0 || command.height <= 0) throw new RangeError('PDF reply annotation size must be positive');
    if (typeof command.parentAnnotationId !== 'string' || !command.parentAnnotationId) {
        throw new TypeError('PDF reply annotation requires a parent annotation identity');
    }
    const settingState = command.stateModel !== undefined || command.state !== undefined;
    if (settingState && (!command.state || !reviewStates(command.stateModel)?.includes(command.state))) throw new RangeError('PDF reply has an unsupported review state');
    if (typeof command.text !== 'string' || !command.text && !settingState) throw new TypeError('PDF reply annotation text must not be empty');
    validatePdfTextString(command.text);
    if (typeof command.authorName !== 'string' || !command.authorName.trim()) {
        throw new TypeError('PDF reply annotation authorName must not be empty');
    }
    validatePdfTextString(command.authorName);
    if (!['R', 'Group'].includes(command.replyType)) throw new RangeError('PDF reply annotation replyType must be R or Group');
    if (command.color !== undefined) validateRgb(command.color);
}

export function validatePdfReplyParent(entries: Record<string, PdfValue>) {
    const subtype = isPdfName(entries.Subtype) ? entries.Subtype.value : undefined;
    if (!subtype) {
        throw new Error('PDF reply parent must be an annotation dictionary with a Subtype');
    }
}

export function validatePdfAnnotationStateCommand(command: PdfAnnotationInputs['pdf.setAnnotationState'], entries: Record<string, PdfValue>) {
    const subtype = isPdfName(entries.Subtype) ? entries.Subtype.value : undefined;
    if (subtype !== 'Text' || !isPdfRef(entries.IRT)) {
        throw new Error('PDF annotation state requires a Text annotation reply with an IRT parent');
    }
    const states = reviewStates(command.stateModel);
    if (!states) {
        throw new RangeError(`PDF annotation stateModel must be one of ${Object.keys(PDF_ANNOTATION_STATES).join(', ')}`);
    }
    if (!states.includes(command.state)) {
        throw new RangeError(`PDF ${command.stateModel} state must be one of ${states.join(', ')}`);
    }
}

export function createPdfReplyAnnotationEntries(command: Reply, parentRef: PdfRefValue, pageRef: PdfRefValue) {
    return {
        Type: name('Annot'), Subtype: name('Text'),
        Rect: [command.x, command.y, command.x + command.width, command.y + command.height],
        Contents: encodeTextValue(command.text), T: encodeTextValue(command.authorName.trim()), IRT: parentRef, RT: name(command.replyType),
        Name: name('Comment'), F: command.stateModel ? 2 : 4, C: command.color ?? [1, 0.82, 0], P: pageRef,
        ...(command.stateModel ? { StateModel: command.stateModel, State: command.state } : {}),
        ...(command.createdAt ? { CreationDate: command.createdAt } : {}),
        ...(command.modifiedAt ? { M: command.modifiedAt } : {}),
    };
}

export function requiredPdfAnnotationRef(annotationId: string) {
    const value = typeof annotationId === 'string' ? annotationId.replace(/^annot:/u, '') : '';
    const annotationRef = parseRefSnapshot(value);
    if (!annotationRef) throw new TypeError(`PDF annotation id must identify an indirect object: ${annotationId}`);
    return annotationRef;
}

function name(value: string) { return { kind: 'name' as const, value }; }
