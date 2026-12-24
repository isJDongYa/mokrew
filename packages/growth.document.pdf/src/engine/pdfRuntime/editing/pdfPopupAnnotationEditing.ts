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
import { type Popup, readRectangle } from './pdfAnnotationCommands.js';
import type { PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { isPdfName } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfAnnotationCanHavePopup } from '../document/pdfAnnotationTypes.js';

export function validatePdfPopupAnnotationCommand(command: Popup, { update = false } = {}) {
    const geometry = ['x', 'y', 'width', 'height'] as const;
    const hasGeometry = geometry.some((key) => command[key] !== undefined);
    if (!update || hasGeometry) {
        if (geometry.some((key) => !Number.isFinite(command[key]))) {
            throw new TypeError('PDF Popup annotation geometry requires finite x, y, width, and height');
        }
        if ((command.width ?? 0) <= 0 || (command.height ?? 0) <= 0) throw new RangeError('PDF Popup annotation size must be positive');
    }
    if (!update && (typeof command.parentAnnotationId !== 'string' || !command.parentAnnotationId)) {
        throw new TypeError('PDF Popup annotation requires a parent annotation identity');
    }
    if (command.open !== undefined && typeof command.open !== 'boolean') throw new TypeError('PDF Popup annotation open must be boolean');
    if (update && !hasGeometry && command.open === undefined) {
        throw new TypeError('PDF Popup update must change geometry or open state');
    }
}

export function validatePdfPopupParent(entries: Record<string, PdfValue>) {
    const subtype = isPdfName(entries.Subtype) ? entries.Subtype.value : undefined;
    if (!subtype || !pdfAnnotationCanHavePopup(subtype)) {
        throw new Error(`PDF Popup parent must be a supported markup annotation, received ${subtype ?? 'unknown'}`);
    }
    if (entries.Popup !== undefined) throw new Error('PDF annotation already has a Popup');
}

export function pdfPopupRect(command: Popup, fallback?: PdfValue) {
    if (command.x !== undefined) return [command.x, command.y, command.x + command.width, command.y + command.height];
    const rect = readRectangle(fallback);
    if (!rect) throw new Error('PDF Popup annotation has no editable Rect');
    return rect;
}

export function updatePdfPopupAnnotationEntries(entries: Record<string, PdfValue>, command: Popup) {
    const updated = { ...entries };
    if (command.x !== undefined) updated.Rect = pdfPopupRect(command);
    if (command.open !== undefined) updated.Open = command.open;
    // A Popup displays its parent's note in the viewer and shall not have an appearance stream.
    delete updated.AP;
    delete updated.AS;
    return updated;
}
