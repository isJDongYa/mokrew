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
import { optionalField, isList } from '@mokrew/contracts/field-values';
import type { PdfFormValue } from '../pdfTypes.js';
import type { FormCommand, FormChange, FormImport } from './pdfFormEditingValues.js';

type Fill = Extract<FormCommand, {kind:'pdf.setFormFieldValue'}>;
interface ImportRow {
    name: string;
    values: string[];
    current?: PdfFormValue;
    masked: boolean;
    edit?: Fill;
    result?: 'matched' | 'unavailable' | 'unmatched';
    problem?: Error;
}
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { extractPdfAcroFormFields } from '../document/pdfAcroformStructure.js';
import { parsePdfXfdfFields } from '../document/pdfXfdf.js';
import { isPdfFdfFormData, readPdfFdfDocument } from '../document/pdfFdfFormData.js';
import { applyPdfStandardCalculations, validatePdfFormCommand } from './pdfFormEditing.js';
import { isPdfMultiSelectChoiceField } from './pdfChoiceFieldEditing.js';
import { isPdfPushbuttonField } from './pdfButtonFieldEditing.js';

function inspectPdfFormImport(model: PdfDocumentModel, command: FormImport) {
    const source = command.dataBase64;
    if (typeof source !== 'string' || !source || source.length > 12_000_000) throw new TypeError('A supported FDF or XFDF form-data file is required');
    const bytes = Buffer.from(source, 'base64');
    if(!/^[A-Za-z0-9+/]+={0,2}$/u.test(source) || bytes.toString('base64').replace(/=+$/u,'')!==source.replace(/=+$/u,''))
        throw new TypeError('Invalid PDF form data encoding');
    const format = isPdfFdfFormData(bytes) ? 'FDF' : 'XFDF';
    const fdf = format === 'FDF' ? readPdfFdfDocument(bytes,model) : undefined;
    if (fdf?.signature?.state==='malformed') {
        const detail=fdf.signature.issues[0];
        throw Object.assign(new Error('FDF 签名引用无效，未导入表单。'),{code:'pdf-fdf.signature-reference',detail});
    }
    const data = fdf?.fields ?? parsePdfXfdfFields(bytes,model);
    const selected=command.fieldNames;
    if(selected!==undefined && (!isList(selected)||!selected.length||new Set(selected).size!==selected.length
        ||selected.some(name=>typeof name!=='string'||!data.has(name))))throw new Error('待导入字段为空、重复或已从交换文件中移除。');
    const fields = extractPdfAcroFormFields(model);
    const rows: ImportRow[] = [];
    for (const [name, values] of data) {
        if(selected && !selected.includes(name))continue;
        const matches = fields.filter(field => field.terminal && field.name === name);
        const [field] = matches;
        const row: ImportRow={name,values,...optionalField('current', field?.value),masked:field?.type==='Tx' && Boolean((field.flags ?? 0)&(1<<13))};
        rows.push(row);
        if (matches.length>1) {
            row.problem=new TypeError(`${format} field matches multiple PDF fields: ${name}`);
        } else if (!field) row.result='unmatched';
        else if (!field.ref || (field.flags ?? 0)&1 || !field.type || !['Tx','Ch','Btn'].includes(field.type) || isPdfPushbuttonField(field)) {
            row.result='unavailable';
        } else {
            const multiple=isPdfMultiSelectChoiceField(field);
            try {
                const [first] = values;
                if (!multiple && (values.length!==1 || first === undefined)) throw new TypeError(`PDF field only accepts a single value: ${name}`);
                const fill: Fill={kind:'pdf.setFormFieldValue',fieldName:name,value:multiple ? values : first ?? null};
                validatePdfFormCommand(model,fill);
                row.edit=fill;
                row.result='matched';
            } catch (problem) { row.problem=problem instanceof Error ? problem : new Error(String(problem)) }
        }
    }
    if(selected)for(const row of rows)if(!row.edit && !row.problem)row.problem=new Error('选定的字段不存在或不可编辑。'+row.name);
    return {format,rows,signature:fdf?.signature};
}

export function previewPdfFormImport(model: PdfDocumentModel, command: FormImport) {
    const {format,rows,signature}=inspectPdfFormImport(model,command);
    const proposed=new Map<string, FormChange>();
    for (const row of rows) if (row.edit) proposed.set(row.name, row.edit.value);
    let error: string | undefined;
    if(proposed.size)try {applyPdfStandardCalculations(model,proposed)}catch(cause){error=cause instanceof Error ? cause.message : String(cause)}
    return {format,error,...(signature?{signature}:{}),ready:!error&&rows.some(row=>row.edit) && !rows.some(row=>row.problem),
        rows:rows.map(({edit,problem,result,...row})=>({...row,result:problem ? 'invalid' : result,
            ...(problem ? {reason:problem.message} : {})}))};
}

export function planPdfFormImport(model: PdfDocumentModel, command: FormImport) {
    const {format,rows}=inspectPdfFormImport(model,command);
    const rejected=rows.find(row=>row.problem);
    if (rejected) throw rejected.problem;
    const commands=rows.flatMap(row=>row.edit ? [row.edit] : []);
    if (!commands.length) throw new Error(`${format} does not contain any matching editable PDF fields`);
    return rows.flatMap(row=>row.edit && JSON.stringify(row.current)!==JSON.stringify(row.edit.value) ? [row.edit] : []);
}
