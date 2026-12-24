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
import type { FormCommand, FormChange } from './pdfFormEditingValues.js';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { extractPdfAcroFormFields } from '../document/pdfAcroformStructure.js';
import { isNamedFormField, type NamedFormField, type CalculationInfo, pdfNumberAppearance, validPdfStandardDate } from '../document/pdfStandardFormRules.js';
import { validatePdfButtonFieldValue } from './pdfButtonFieldEditing.js';
import { validatePdfChoiceFieldValue } from './pdfChoiceFieldEditing.js';
import { PDF_FORM_VALUE_RESET } from './pdfFormEditingValues.js';
import { pdfResetFormActionFields, pdfResetFormFields } from './pdfFormResetEditing.js';
import { formTextAppearancePlan } from './pdfTextAppearanceEditing.js';

export function validatePdfFormCommand(model: PdfDocumentModel, command: FormCommand) {
    if (command.kind === 'pdf.executeFormAction') {
        pdfResetFormActionFields(model, command);
        return;
    }
    if (command.kind === 'pdf.resetForm') {
        pdfResetFormFields(model, command);
        return;
    }
    const matches = extractPdfAcroFormFields(model).filter(({ name, terminal }) => terminal && name === command.fieldName);
    if (matches.length > 1) throw new Error('PDF 表单字段重名，请先解除名称冲突。');
    const [field] = matches;
    if (!field) throw new RangeError(`PDF form field was not found: ${command.fieldName}`);
    if (!field.ref) throw new Error(`PDF form field does not have an editable indirect object: ${command.fieldName}`);
    if ((field.flags ?? 0) & 1) throw new Error(`PDF form field is read-only: ${command.fieldName}`);
    if (!field.type || !['Tx', 'Ch', 'Btn'].includes(field.type)) throw new Error(`PDF form field type does not accept a new value: ${field.type}`);
    if (field.type === 'Tx' && typeof command.value !== 'string') {
        throw new TypeError(`PDF text field value must be a string: ${command.fieldName}`);
    }
    if (((field.flags ?? 0) & 2) && (command.value == null || command.value.length === 0 ||
            field.type === 'Btn' && command.value === 'Off')) {
        throw new RangeError('此 PDF 表单字段必填。');
    }
    // MaxLen follows the same Unicode code-point budget as the in-page control,
    // including decomposed accents. Do not normalize the stored value.
    if (typeof command.value === 'string' && field.type === 'Tx' && field.maxLength !== undefined && [...command.value].length > field.maxLength) {
        throw new RangeError(`PDF text field exceeds MaxLen: ${command.fieldName}`);
    }
    if (field.numberRule && typeof command.value === 'string') pdfNumberAppearance(command.value,field.numberRule);
    if (field.dateFormat && command.value && (typeof command.value !== 'string' || !validPdfStandardDate(command.value,field.dateFormat))) {
        throw new RangeError(`PDF date must be a valid ${field.dateFormat} value: ${field.name}`);
    }
    if (field.type === 'Ch') validatePdfChoiceFieldValue(field, command.value, command.selectedIndexes);
    else if (command.selectedIndexes !== undefined) throw new TypeError('PDF indexes only apply to choice fields');
    if (field.type === 'Btn') {
        if (command.value === 'Off' && field.value !== 'Off' && ((field.flags ?? 0) & (1 << 15)) && ((field.flags ?? 0) & (1 << 14))) {
            throw new Error(`PDF radio field does not allow clearing its selected value: ${command.fieldName}`);
        }
        validatePdfButtonFieldValue(field, command.value);
    }
    if (['Tx', 'Ch'].includes(field.type) && (field.widgets?.length ?? 0) > 0) {
        formTextAppearancePlan(model, field, command.value ?? [], command.selectedIndexes);
    }
}

export function applyPdfFormCommandValues(model: PdfDocumentModel, command: FormCommand, formValues: Map<string, FormChange>, formIndexes: Map<string, number[]>) {
    if (command.kind === 'pdf.setFormFieldValue') {
        formValues.set(command.fieldName, command.value);
        if (command.selectedIndexes !== undefined) formIndexes.set(command.fieldName, command.selectedIndexes);
        else formIndexes.delete(command.fieldName);
        return;
    }
    const resetFields = command.kind === 'pdf.executeFormAction'
        ? pdfResetFormActionFields(model, command) : pdfResetFormFields(model, command);
    for (const field of resetFields) {
        formValues.set(field.name, PDF_FORM_VALUE_RESET);
        formIndexes.delete(field.name);
    }
}

export function applyPdfStandardCalculations(model: PdfDocumentModel, formValues: Map<string, FormChange>) {
    const fields = extractPdfAcroFormFields(model).filter(isNamedFormField);
    const named=new Map(fields.map(field=>[field.name,field]));
    const consumers=new Map<string,NamedFormField[]>();
    for(const target of fields)for(const source of target.calculation?.rule?.names??[]){
        const users=consumers.get(source)??[];
        users.push(target);
        consumers.set(source,users);
    }
    const affected=new Set(formValues.keys());
    const scheduled=new Map<NamedFormField, {step:number;rule:NonNullable<CalculationInfo['rule']>}>();
    for(const name of affected)for(const field of consumers.get(name)??[]) {
        const calculation=field.calculation;
        const state=calculation?.status;
        if(state==='unsupported')continue;
        if(state==='cycle-or-dependent')throw new Error('PDF 表单计算存在循环依赖，已取消更改。'+field.name);
        if(!calculation || state!=='local' || !calculation.rule || calculation.step === undefined)throw new Error('PDF 表单计算来源缺失、重复或不受支持。'+field.name);
        scheduled.set(field, {step:calculation.step,rule:calculation.rule});
        affected.add(field.name);
    }
    for (const [target, {rule}] of [...scheduled].sort((a,b)=>a[1].step-b[1].step)) {
        const numbers=rule.names.map(name=>{
            const source = named.get(name);
            if (!source) throw new Error('PDF 表单计算来源缺失、重复或不受支持。'+target.name);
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
        pdfNumberAppearance(text,target.numberRule);
    }
}
