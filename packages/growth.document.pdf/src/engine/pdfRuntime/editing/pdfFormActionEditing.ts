// @ts-nocheck
import { extractPdfAcroFormFields } from '../document/pdfAcroformStructure.js';
import { isPdfPushbuttonField } from './pdfButtonFieldEditing.js';
import { parseRefSnapshot } from './pdfEditingValidation.js';
import { pdfResetFormFields } from './pdfFormResetEditing.js';
import { resolvedPdfDict } from './pdfSessionMutationValues.js';
import { pdfDict, pdfName } from '@mokrew/document/pdf/syntax/pdfObjectValues';
import { encodeFormValue } from './pdfTextAppearanceEditing.js';

export function planPdfFormAction(model, command) {
    const fields = extractPdfAcroFormFields(model);
    const button = fields.find(field => field.id === command.fieldId && field.terminal && isPdfPushbuttonField(field));
    const widget = button?.widgets?.find(widget => widget.id === command.widgetId);
    const ref = parseRefSnapshot(widget?.ref);
    const dictionary = resolvedPdfDict(model, ref);
    if (!dictionary) throw new RangeError('An editable PDF pushbutton Widget must be selected');
    const entries = { ...dictionary.entries };
    if (command.action === 'none') {
        delete entries.A;
    } else if (command.action === 'reset') {
        pdfResetFormFields(model, command);
        const names = command.fieldNames ?? [];
        const list = names.map(name => {
            const matches = fields.filter(field => field.name === name);
            if (matches.length !== 1) throw new Error(`PDF reset target is ambiguous: ${name}`);
            return parseRefSnapshot(matches[0].ref) ?? encodeFormValue(name);
        });
        entries.A = pdfDict({ S: pdfName('ResetForm'), ...(list.length ? { Fields: list, Flags: command.exclude ? 1 : 0 } : {}) });
    } else throw new TypeError('The PDF form action is not supported');
    return { ref, value: pdfDict(entries) };
}
