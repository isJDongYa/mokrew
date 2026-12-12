// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/editing/pdfFormEditing.mjs
import { extractPdfAcroFormFields } from '../document/pdfAcroformStructure.js';
import { extractPdfAcroForm } from '../document/pdfAcroformSummary.js';
import { pdfStandardCalculation, validPdfStandardDate } from '../document/pdfStandardFormRules.js';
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
    if (field.dateFormat && command.value && !validPdfStandardDate(command.value,field.dateFormat)) {
        throw new RangeError(`PDF date must be a valid ${field.dateFormat} value: ${field.name}`);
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

export function applyPdfStandardCalculations(model, formValues) {
    const fields = extractPdfAcroFormFields(model).filter(field=>field.terminal && field.ref && field.name);
    const order = extractPdfAcroForm(model,fields)?.calculationOrder ?? [];
    if (!order.length) return;
    const named = new Map();
    for (const field of fields) named.set(field.name,named.has(field.name) ? null : field);
    const byId = new Map(fields.map(field=>[field.id,field]));
    const calculated = new Set();
    for (const id of order) {
        const target = byId.get(id);
        if (!target || target.type !== 'Tx' || target.dateFormat || named.get(target.name) !== target
            || target.additionalActions?.some(({event})=>['F','K','V'].includes(event))) continue;
        const rule=pdfStandardCalculation(target.additionalActions);
        if (!rule || rule.names.includes(target.name) || !rule.names.some(name=>formValues.has(name))) continue;
        const sources=rule.names.map(name=>named.get(name));
        if (sources.some(source=>!source || source.type!=='Tx' || source.dateFormat
            || source.additionalActions?.some(({event})=>event==='C') && !calculated.has(source.name))) continue;
        const numbers=sources.map(source=>{
            const selected=formValues.has(source.name) ? formValues.get(source.name) : source.value;
            const value=selected===PDF_FORM_VALUE_RESET ? source.defaultValue : selected;
            const raw=value === undefined || value === null ? '' : String(value).trim();
            if (raw && !/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)$/u.test(raw)) {
                throw new RangeError(`PDF calculation requires a numeric value: ${source.name}`);
            }
            return Number(raw || '0');
        });
        const result = rule.operation === 'MIN' ? Math.min(...numbers) : rule.operation === 'MAX' ? Math.max(...numbers)
            : rule.operation === 'PRD' ? numbers.reduce((total,value)=>total*value,1)
            : numbers.reduce((total,value)=>total+value,0)/(rule.operation==='AVG' ? numbers.length : 1);
        if (!Number.isFinite(result)) throw new RangeError(`PDF calculation result is out of range: ${target.name}`);
        const text = String(Number(result.toPrecision(15)));
        if (target.maxLength !== undefined && text.length > target.maxLength) throw new RangeError(`PDF calculation result exceeds MaxLen: ${target.name}`);
        formValues.set(target.name,text);
        calculated.add(target.name);
    }
}
