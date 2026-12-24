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
import { itemAt, isList } from '@mokrew/contracts/field-values';
import type { PdfFormValue, PdfFormFieldSnapshot } from '../pdfTypes.js';
const PDF_CHOICE_EDIT = 1 << 18;
const PDF_CHOICE_MULTI_SELECT = 1 << 21;

export function validatePdfChoiceFieldValue(field: PdfFormFieldSnapshot, value: PdfFormValue | null, selectedIndexes?: number[]) {
    if (selectedIndexes !== undefined) {
        const values = isList(value) ? value : [value];
        if (!isList(selectedIndexes) || value === null || selectedIndexes.length !== values.length
            || !selectedIndexes.every((index, i) => Number.isSafeInteger(index) && index >= 0 &&
                (i === 0 || index > itemAt(selectedIndexes, i - 1)) && field.options?.[index]?.exportValue === values[i])) {
            throw new RangeError('PDF choice indexes must be ordered and match the selected export values');
        }
    }
    if (value === null) {
        if (field.inheritedValue === undefined) return;
        throw new Error(`PDF choice field has an inherited value: ${field.name}`);
    }
    const values = isList(value) ? value : [value];
    const multiSelect = isPdfMultiSelectChoiceField(field);
    if (isList(value) && !multiSelect) {
        throw new TypeError(`PDF single-select choice field value must be a string: ${field.name}`);
    }
    if (!values.every((item) => typeof item === 'string')) {
        throw new TypeError(`PDF choice field value must be a string${multiSelect ? ' or string array' : ''}: ${field.name}`);
    }
    if (selectedIndexes === undefined && new Set(values).size !== values.length) {
        throw new RangeError(`PDF multi-select choice field values must be unique: ${field.name}`);
    }
    const allowed = new Set((field.options ?? []).map(({ exportValue }) => exportValue));
    const editable = ((field.flags ?? 0) & PDF_CHOICE_EDIT) !== 0;
    if (!editable && allowed.size > 0 && values.some((item) => !allowed.has(item))) {
        throw new RangeError(`PDF choice field value is not present in Opt: ${field.name}`);
    }
}

export function pdfChoiceFieldSelection(field: PdfFormFieldSnapshot, value: string | string[], selectedIndexes?: number[]) {
    const options = field.options ?? [];
    const multi = isPdfMultiSelectChoiceField(field);
    if (selectedIndexes !== undefined) {
        validatePdfChoiceFieldValue(field, value, selectedIndexes);
        return { value: multi && !isList(value) ? [value] : value, selectedIndexes };
    }
    const requested = new Set(isList(value) ? value : [value]);
    // Preserve the current label on a value-only round trip. For a new
    // ambiguous value choose one item, never every item with the same export.
    const current = new Map((field.selectedIndexes ?? []).map((i: number) => [options[i]?.exportValue, i]));
    const ordered: { exportValue: string; index: number; }[] = [];
    for (const [index, {exportValue}] of options.entries()) {
        if (!requested.has(exportValue) || (current.get(exportValue) ?? index) !== index) continue;
        ordered.push({exportValue, index});
        requested.delete(exportValue);
    }
    if (!multi) {
        const duplicate = ordered.length && options.filter(o => o.exportValue === value).length > 1;
        return duplicate ? { value, selectedIndexes: [itemAt(ordered, 0).index] } : { value };
    }
    return {
        value: ordered.map(({ exportValue }) => exportValue),
        selectedIndexes: ordered.map(({ index }) => index),
    };
}

export function isPdfMultiSelectChoiceField(field: PdfFormFieldSnapshot | undefined) {
    return field?.type === 'Ch' && ((field.flags ?? 0) & PDF_CHOICE_MULTI_SELECT) !== 0;
}
