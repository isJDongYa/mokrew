// @ts-nocheck
import { extractPdfAcroFormFields } from '../document/pdfAcroformStructure.js';
import { parsePdfXfdfFields } from '../document/pdfXfdf.js';
import { isPdfFdfFormData, parsePdfFdfFields } from '../document/pdfFdfFormData.js';
import { validatePdfFormCommand } from './pdfFormEditing.js';
import { isPdfMultiSelectChoiceField } from './pdfChoiceFieldEditing.js';
import { isPdfPushbuttonField } from './pdfButtonFieldEditing.js';

export function planPdfFormImport(model, command) {
    const source = command.dataBase64;
    if (typeof source !== 'string' || !source || source.length > 12_000_000) throw new TypeError('A supported FDF or XFDF form-data file is required');
    const bytes = Buffer.from(source, 'base64');
    const format = isPdfFdfFormData(bytes) ? 'FDF' : 'XFDF';
    const data = format === 'FDF' ? parsePdfFdfFields(bytes) : parsePdfXfdfFields(bytes);
    const fields = extractPdfAcroFormFields(model);
    const commands = [];
    for (const [name, values] of data) {
        const matches = fields.filter(field => field.terminal && field.name === name);
        if (matches.length > 1) throw new TypeError(`${format} field matches multiple PDF fields: ${name}`);
        const [field] = matches;
        if (!field?.ref || (field.flags ?? 0) & 1 || !['Tx', 'Ch', 'Btn'].includes(field.type) || isPdfPushbuttonField(field)) continue;
        const multiple = isPdfMultiSelectChoiceField(field);
        if (!multiple && values.length !== 1) throw new TypeError(`PDF field only accepts a single value: ${name}`);
        const fill = { kind: 'pdf.setFormFieldValue', fieldName: name, value: multiple ? values : values[0] };
        validatePdfFormCommand(model, fill);
        commands.push(fill);
    }
    if (!commands.length) throw new Error(`${format} does not contain any matching editable PDF fields`);
    return commands;
}
