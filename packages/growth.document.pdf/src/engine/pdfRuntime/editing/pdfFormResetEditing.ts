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
import { optionalField } from '@mokrew/contracts/field-values';
import type { ExecuteAction, ResetFields } from './pdfFormEditingValues.js';
import type { PdfFormFieldSnapshot } from '../pdfTypes.js';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { extractPdfAcroFormFields } from '../document/pdfAcroformStructure.js';
import { formTextAppearancePlan } from './pdfTextAppearanceEditing.js';
import { validatePdfButtonFieldValue, isPdfPushbuttonField } from './pdfButtonFieldEditing.js';
import { validatePdfChoiceFieldValue } from './pdfChoiceFieldEditing.js';

export function pdfResetFormFields(model: PdfDocumentModel, command: ResetFields) {
    if (command.fieldNames !== undefined && (!Array.isArray(command.fieldNames)
        || command.fieldNames.some((value) => typeof value !== 'string' || value.length === 0))) {
        throw new TypeError('PDF reset form fieldNames must be an array of non-empty strings');
    }
    if (command.exclude !== undefined && typeof command.exclude !== 'boolean') {
        throw new TypeError('PDF reset form exclude must be a boolean');
    }
    const requested = command.fieldNames ?? [];
    if (new Set(requested).size !== requested.length) {
        throw new RangeError('PDF reset form fieldNames must be unique');
    }
    const fields = extractPdfAcroFormFields(model);
    const byName = new Map(fields.flatMap((field) => field.name ? [[field.name, field]] : []));
    for (const fieldName of requested) {
        if (!byName.has(fieldName)) throw new RangeError(`PDF reset form field was not found: ${fieldName}`);
    }
    const selected = new Set(requested);
    const selectedField = (name: string) => [...selected].some(parent => name === parent || name.startsWith(parent + '.'));
    const targets = fields.filter((field) => field.terminal && field.name
        && (requested.length === 0 || (command.exclude ? !selectedField(field.name) : selectedField(field.name))));
    for (const field of targets) validateResettableField(model, field, requested.length > 0 && !command.exclude);
    return targets.filter(isResettableField);
}

export function pdfResetFormActionFields(model: PdfDocumentModel, command: ExecuteAction) {
    const fields = extractPdfAcroFormFields(model);
    const trigger = fields.find(({ name }) => name === command.fieldName);
    if (!trigger) throw new RangeError(`PDF form action field was not found: ${command.fieldName}`);
    if (!isPdfPushbuttonField(trigger)) throw new Error(`PDF form action field is not a pushbutton: ${command.fieldName}`);
    const widget = (trigger.widgets ?? []).find(({ id }) => id === command.widgetId);
    if (!widget) throw new RangeError(`PDF form action widget was not found: ${command.widgetId}`);
    const action = widget.action;
    if (action?.type !== 'ResetForm') {
        throw new Error(`PDF form action is unsupported: ${action?.type ?? 'missing'}`);
    }
    if (!action.fieldsSpecified) return pdfResetFormFields(model, {});
    const selectedNames = [...(action.fieldNames ?? [])];
    for (const fieldRef of action.fieldRefs ?? []) {
        const selected = fields.find(({ ref }) => ref === fieldRef);
        if (!selected?.name) throw new Error(`PDF ResetForm action references an unresolved field: ${fieldRef}`);
        selectedNames.push(selected.name);
    }
    const uniqueNames = [...new Set(selectedNames)];
    if (uniqueNames.length !== selectedNames.length) {
        throw new Error('PDF ResetForm action contains duplicate field references');
    }
    if (uniqueNames.length === 0) return action.exclude ? pdfResetFormFields(model, {}) : [];
    return pdfResetFormFields(model, { fieldNames: uniqueNames, ...optionalField('exclude', action.exclude) });
}

function validateResettableField(model: PdfDocumentModel, field: PdfFormFieldSnapshot, explicitlyIncluded: boolean) {
    if (!isResettableField(field)) {
        if (explicitlyIncluded) throw new Error(`PDF form field cannot be reset: ${field.name}`);
        return;
    }
    const value = field.defaultValue;
    if (field.type === 'Tx') {
        if (value !== undefined && typeof value !== 'string') {
            throw new TypeError(`PDF text field default value must be a string: ${field.name}`);
        }
        if (typeof value === 'string' && field.maxLength !== undefined && [...value].length > field.maxLength) {
            throw new RangeError(`PDF text field default value exceeds MaxLen: ${field.name}`);
        }
    }
    if (field.type === 'Ch' && value !== undefined) validatePdfChoiceFieldValue(field, value);
    if (field.type === 'Btn') validatePdfButtonFieldValue(field, value ?? 'Off');
    if (['Tx', 'Ch'].includes(field.type ?? '') && (field.widgets?.length ?? 0) > 0) {
        formTextAppearancePlan(model, field, value ?? (field.type === 'Ch' ? [] : ''));
    }
}

function isResettableField(field: PdfFormFieldSnapshot): field is PdfFormFieldSnapshot & { name: string; ref: string } {
    return Boolean(field.name && field.ref && ((field.flags ?? 0) & 1) === 0
        && ['Tx', 'Ch', 'Btn'].includes(field.type ?? '')
        && !(field.type === 'Btn' && isPdfPushbuttonField(field)));
}
