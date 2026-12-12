// @ts-nocheck
import { extractPdfAcroFormFields } from '../document/pdfAcroformStructure.js';
import { parsePdfXfdfFields } from '../document/pdfXfdf.js';
import { isPdfFdfFormData, parsePdfFdfFields } from '../document/pdfFdfFormData.js';
import { validatePdfFormCommand } from './pdfFormEditing.js';
import { isPdfMultiSelectChoiceField } from './pdfChoiceFieldEditing.js';
import { isPdfPushbuttonField } from './pdfButtonFieldEditing.js';

function inspectPdfFormImport(model, command) {
    const source = command.dataBase64;
    if (typeof source !== 'string' || !source || source.length > 12_000_000) throw new TypeError('A supported FDF or XFDF form-data file is required');
    const bytes = Buffer.from(source, 'base64');
    const format = isPdfFdfFormData(bytes) ? 'FDF' : 'XFDF';
    const data = format === 'FDF' ? parsePdfFdfFields(bytes) : parsePdfXfdfFields(bytes);
    const fields = extractPdfAcroFormFields(model);
    const rows = [];
    for (const [name, values] of data) {
        const matches = fields.filter(field => field.terminal && field.name === name);
        const [field] = matches;
        const row={name,values,current:field?.value,masked:field?.type==='Tx' && Boolean(field.flags&(1<<13))};
        rows.push(row);
        if (matches.length>1) {
            row.problem=new TypeError(`${format} field matches multiple PDF fields: ${name}`);
        } else if (!field) row.result='unmatched';
        else if (!field.ref || (field.flags ?? 0)&1 || !['Tx','Ch','Btn'].includes(field.type) || isPdfPushbuttonField(field)) {
            row.result='unavailable';
        } else {
            const multiple=isPdfMultiSelectChoiceField(field);
            try {
                if (!multiple && values.length!==1) throw new TypeError(`PDF field only accepts a single value: ${name}`);
                const fill={kind:'pdf.setFormFieldValue',fieldName:name,value:multiple ? values : values[0]};
                validatePdfFormCommand(model,fill);
                row.edit=fill;
                row.result='matched';
            } catch (problem) { row.problem=problem }
        }
    }
    return {format,rows};
}

export function previewPdfFormImport(model, command) {
    const {format,rows}=inspectPdfFormImport(model,command);
    return {format,ready:rows.some(row=>row.edit) && !rows.some(row=>row.problem),
        rows:rows.map(({edit,problem,result,...row})=>({...row,result:problem ? 'invalid' : result,
            ...(problem ? {reason:problem.message} : {})}))};
}

export function planPdfFormImport(model, command) {
    const {format,rows}=inspectPdfFormImport(model,command);
    const rejected=rows.find(row=>row.problem);
    if (rejected) throw rejected.problem;
    const commands=rows.flatMap(row=>row.edit ? [row.edit] : []);
    if (!commands.length) throw new Error(`${format} does not contain any matching editable PDF fields`);
    return commands;
}
