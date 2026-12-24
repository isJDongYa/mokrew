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
import { isObject, isList } from '@mokrew/contracts/field-values';
import type { Pdf2DocumentEditCommand } from '../pdfTypes.js';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { withPdfAnnotationTimestamps } from './pdfAnnotationReviewEditing.js';
import { withPdfAttachmentTimestamp } from './pdfAttachmentEditing.js';

type Clock = { now(): Date };
type TimedOperation = { kind?: string; createdAt?: string; modifiedAt?: string; dataBase64?: string | null };
export type PdfReplayCommand = Pdf2DocumentEditCommand | {
    readonly kind: 'document.batch';
    readonly commands: readonly Pdf2DocumentEditCommand[];
};

interface PreparationContext {
    clock?: Clock;
    model: PdfDocumentModel;
    validate(model: PdfDocumentModel, command: Pdf2DocumentEditCommand): void;
    advanceModel(model: PdfDocumentModel, command: Pdf2DocumentEditCommand): PdfDocumentModel;
}

export function preparePdfDocumentOperation<T extends TimedOperation>(command: T, clock: Clock | undefined) {
    return withPdfAttachmentTimestamp(withPdfAnnotationTimestamps(command, clock), clock);
}

function isBatch(command: { kind?: string }) {
    return command?.kind === 'document.batch';
}

export function preparePdfDocumentCommand(command: PdfReplayCommand, { clock, model, validate, advanceModel }: PreparationContext): PdfReplayCommand {
    const complete = (command: Pdf2DocumentEditCommand) => preparePdfDocumentOperation(command, clock);
    if (command?.kind !== 'document.batch') {
        const normalized = complete(command);
        validate(model, normalized);
        return normalized;
    }
    if (!isList(command.commands) || command.commands.length === 0) {
        throw new RangeError('PDF document batch commands must not be empty');
    }
    if (command.commands.length > 1_000) {
        throw new RangeError('PDF document batch cannot contain more than 1,000 commands');
    }
    let stagedModel = model;
    const commands = command.commands.map((nested) => {
        if (isBatch(nested)) {
            throw new TypeError('Nested PDF document batches are not supported');
        }
        const normalized = complete(nested);
        validate(stagedModel, normalized);
        stagedModel = advanceModel(stagedModel, normalized);
        return normalized;
    });
    return { kind: 'document.batch', commands };
}

// Commands are data. Copy once so a later edit cannot mutate a history entry
// through a nested target, OCR glyph, annotation, or the caller's arrays.
export function freezePdfDocumentCommand<T extends PdfReplayCommand>(command: T): Readonly<T> {
    const copy = structuredClone(command);
    const pending: object[] = [copy];
    const seen = new WeakSet<object>();
    for (const value of pending) {
        if (seen.has(value) || ArrayBuffer.isView(value)) continue;
        seen.add(value);
        Object.freeze(value);
        const children = isList(value) ? value : isObject(value) ? Object.values(value) : [];
        for (const child of children) {
            if (child !== null && typeof child === 'object') pending.push(child);
        }
    }
    return Object.freeze(copy);
}
