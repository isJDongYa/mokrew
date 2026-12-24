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
import { type TextNote } from './pdfAnnotationCommands.js';
import { pdfAuthoredContentDraft } from './pdfAuthoredContentDraft.js';
import { validatePdfTextString, validateRgb } from './pdfEditingValidation.js';
import { pdfDict as dict, pdfName as name } from '@mokrew/document/pdf/syntax/pdfObjectValues';

export function validatePdfTextAnnotationCommand(command: TextNote, { update = false } = {}) {
    const geometry = ['x', 'y', 'width', 'height'] as const;
    const hasGeometry = geometry.some((key) => command[key] !== undefined);
    if (!update || hasGeometry) {
        if (geometry.some((key) => !Number.isFinite(command[key]))) {
            throw new TypeError('PDF text annotation geometry requires finite x, y, width, and height');
        }
        if ((command.width ?? 0) <= 0 || (command.height ?? 0) <= 0) {
            throw new RangeError('PDF text annotation size must be positive');
        }
    }
    if (!update || command.text !== undefined) {
        if (typeof command.text !== 'string' || command.text.length === 0) {
            throw new TypeError('PDF text annotation text must not be empty');
        }
        validatePdfTextString(command.text);
    }
    if (command.color !== undefined) validateRgb(command.color);
    if (command.opacity !== undefined && (!Number.isFinite(command.opacity) || command.opacity < 0 || command.opacity > 1)) {
        throw new RangeError('PDF note opacity must be from 0 through 1');
    }
    if (command.authorName !== undefined) validatePdfTextString(command.authorName);
    if (command.open !== undefined && typeof command.open !== 'boolean') {
        throw new TypeError('PDF text annotation open must be boolean');
    }
    if (update && !hasGeometry && command.text === undefined && command.color === undefined && command.open === undefined
        && command.authorName === undefined && command.opacity === undefined) {
        throw new TypeError('PDF text annotation update must change text, geometry, color, or open state');
    }
}

export function createPdfNoteAppearance(rect: number[], color: number[], opacity = 1, reply = false) {
    const [left,bottom,right,top]=rect;
    if (left===undefined || bottom===undefined || right===undefined || top===undefined)
        throw new RangeError('PDF note requires a rectangle');
    const width = Math.abs(right - left);
    const height = Math.abs(top - bottom);
    const format = (value: number) => Number(value.toFixed(6));
    const path = reply
        ? '12 27 m 12 87 l 88 87 l 88 36 l 44 36 l 24 19 l 24 36 l 12 36 l h B'
        : '13 12 m 13 88 l 65 88 l 87 67 l 87 12 l h B 65 88 m 65 67 l 87 67 l S';
    const body = ['q', '/GS0 gs', `${format(width / 100)} 0 0 ${format(height / 100)} 0 0 cm`,
        `${color.map(format).join(' ')} rg`, '0.34 0.29 0.18 RG 4 w 1 j', path,
        reply ? '30 66 m 69 66 l S 30 53 m 59 53 l S' : '26 53 m 73 53 l S 26 36 m 65 36 l S', 'Q'].join('\n');
    return pdfAuthoredContentDraft(body, { Type: name('XObject'), Subtype: name('Form'), BBox: [0, 0, width, height],
        Resources: dict({ ExtGState: dict({ GS0: dict({ Type: name('ExtGState'), CA: opacity, ca: opacity }) }) }) });
}
