// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/editing/pdfFormEditing.mjs
import { extractPdfAcroFormFields } from '../document/pdfAcroformStructure.js';
import { validatePdfButtonFieldValue } from './pdfButtonFieldEditing.js';
import { validatePdfChoiceFieldValue } from './pdfChoiceFieldEditing.js';
import { PDF_FORM_VALUE_RESET } from './pdfFormEditingValues.js';
import { pdfResetFormActionFields, pdfResetFormFields } from './pdfFormResetEditing.js';
import { formTextAppearancePlan } from './pdfTextAppearanceEditing.js';

export function validatePdfFormCommand(model, command) {
    if (command.kind === 'pdf.executeFormAction') {
        pdfResetFormActionFields(model, command);
        return;
    }
    if (command.kind === 'pdf.resetForm') {
        pdfResetFormFields(model, command);
        return;
    }
    const field = extractPdfAcroFormFields(model).find(({ name, terminal }) => terminal && name === command.fieldName);
    if (!field) throw new RangeError(`PDF form field was not found: ${command.fieldName}`);
    if (!field.ref) throw new Error(`PDF form field does not have an editable indirect object: ${command.fieldName}`);
    if ((field.flags ?? 0) & 1) throw new Error(`PDF form field is read-only: ${command.fieldName}`);
    if (!['Tx', 'Ch', 'Btn'].includes(field.type)) throw new Error(`PDF form field type does not accept a new value: ${field.type}`);
    if (field.type === 'Tx' && typeof command.value !== 'string') {
        throw new TypeError(`PDF text field value must be a string: ${command.fieldName}`);
    }
    if (field.type === 'Tx' && field.maxLength !== undefined && [...command.value].length > field.maxLength) {
        throw new RangeError(`PDF text field exceeds MaxLen: ${command.fieldName}`);
    }
    if (field.type === 'Ch') validatePdfChoiceFieldValue(field, command.value);
    if (field.type === 'Btn') {
        if (command.value === 'Off' && field.value !== 'Off' && (field.flags & (1 << 15)) && (field.flags & (1 << 14))) {
            throw new Error(`PDF radio field does not allow clearing its selected value: ${command.fieldName}`);
        }
        validatePdfButtonFieldValue(field, command.value);
    }
    if (['Tx', 'Ch'].includes(field.type) && (field.widgets?.length ?? 0) > 0) {
        formTextAppearancePlan(model, field, command.value ?? []);
    }
}

export function applyPdfFormCommandValues(model, command, formValues) {
    if (command.kind === 'pdf.setFormFieldValue') {
        formValues.set(command.fieldName, command.value);
        return;
    }
    const resetFields = command.kind === 'pdf.executeFormAction'
        ? pdfResetFormActionFields(model, command) : pdfResetFormFields(model, command);
    for (const field of resetFields) {
        formValues.set(field.name, PDF_FORM_VALUE_RESET);
    }
}
