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
import type { PdfAnnotationSnapshot, PdfFormFieldSnapshot } from '../pdfTypes.js';
const PDF_FIELD_FLAG_RADIO = 1 << 15;
const PDF_FIELD_FLAG_PUSHBUTTON = 1 << 16;

export function validatePdfButtonFieldValue(field: PdfFormFieldSnapshot, value: PdfFormFieldSnapshot['value'] | null): asserts value is string {
    if (typeof value !== 'string' || value.length === 0) {
        throw new TypeError(`PDF button field value must be an appearance-state name: ${field.name}`);
    }
    if (((field.flags ?? 0) & PDF_FIELD_FLAG_PUSHBUTTON) !== 0) {
        throw new Error(`PDF pushbutton field does not accept a persistent value: ${field.name}`);
    }
    const states = pdfButtonFieldOnStates(field);
    if (value !== 'Off' && !states.includes(value)) {
        throw new RangeError(`PDF button field appearance state is not declared by a widget: ${field.name}:${value}`);
    }
}

export function pdfButtonWidgetAppearanceState(field: PdfFormFieldSnapshot | undefined, widget: PdfAnnotationSnapshot, value: string) {
    if (value === 'Off') return 'Off';
    return pdfButtonWidgetOnStates(field, widget).includes(value) ? value : 'Off';
}

export function isPdfRadioField(field: PdfFormFieldSnapshot) {
    return ((field.flags ?? 0) & PDF_FIELD_FLAG_RADIO) !== 0;
}

export function isPdfPushbuttonField(field: PdfFormFieldSnapshot) {
    return ((field.flags ?? 0) & PDF_FIELD_FLAG_PUSHBUTTON) !== 0;
}

function pdfButtonFieldOnStates(field: PdfFormFieldSnapshot) {
    return [...new Set((field.widgets ?? []).flatMap((widget) => pdfButtonWidgetOnStates(field, widget)))];
}

function pdfButtonWidgetOnStates(field: PdfFormFieldSnapshot | undefined, widget: PdfAnnotationSnapshot) {
    const declared = (widget?.appearance?.normal ?? [])
        .map(({ state }) => state)
        .filter((state) => typeof state === 'string' && state.length > 0 && state !== 'Off');
    if (declared.length > 0) return [...new Set(declared)];
    if (typeof widget?.appearanceState === 'string' && widget.appearanceState !== 'Off') {
        return [widget.appearanceState];
    }
    if (field && (field.widgets?.length ?? 0) <= 1 && typeof field.value === 'string' && field.value !== 'Off') {
        return [field.value];
    }
    if (!field || !isPdfRadioField(field)) return ['Yes'];
    return [];
}
