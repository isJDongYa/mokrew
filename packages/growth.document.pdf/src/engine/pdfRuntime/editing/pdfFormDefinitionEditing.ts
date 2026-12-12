// @ts-nocheck
import { extractPdfAcroFormFields } from '../document/pdfAcroformStructure.js';
import { pdfStructureStringValue } from '../document/pdfDocumentStructureHelpers.js';
import { pdfNameValue } from '../syntax/pdfValueAccessors.js';
import { isPdfDict, objectKey } from '../syntax/pdfValues.js';
import { isPdfPushbuttonField, validatePdfButtonFieldValue } from './pdfButtonFieldEditing.js';
import { pdfChoiceFieldSelection, validatePdfChoiceFieldValue } from './pdfChoiceFieldEditing.js';
import { parseRefSnapshot } from './pdfEditingValidation.js';
import { pdfDict, pdfName } from './pdfSessionMutationValues.js';
import { encodeFormValue, formTextAppearancePlan } from './pdfTextAppearanceEditing.js';

export function pdfPartialFieldName(value) {
    if (typeof value !== 'string' || !value.trim() || /[.\u0000-\u001f\u007f]/u.test(value)) {
        throw new TypeError('PDF partial field name must be nonempty text without periods or control characters');
    }
    return value.trim();
}

function fieldObject(model, reference) {
    const ref = parseRefSnapshot(reference);
    const object = ref && model.objects.get(objectKey(ref.objectNumber, ref.generationNumber));
    if (!isPdfDict(object?.value)) throw new Error(`PDF field or widget has no editable indirect dictionary: ${reference}`);
    return { ref, entries: { ...object.value.entries } };
}

function encodedDefaultValue(model, field, value) {
    if (!['Tx', 'Ch', 'Btn'].includes(field.type) || isPdfPushbuttonField(field)) {
        throw new TypeError('This PDF field type does not store a default value');
    }
    if (value === null) return undefined;
    if (field.type === 'Btn') {
        validatePdfButtonFieldValue(field, value);
        return pdfName(value);
    }
    if (field.type === 'Tx' && (typeof value !== 'string' || field.maxLength !== undefined && [...value].length > field.maxLength)) {
        throw new TypeError('PDF text field default must be text within the field length limit');
    }
    if (field.type === 'Ch') validatePdfChoiceFieldValue(field, value);
    const normalized = field.type === 'Ch' ? pdfChoiceFieldSelection(field, value).value : value;
    if (field.widgets?.length) formTextAppearancePlan(model, field, normalized);
    return Array.isArray(normalized) ? normalized.map(encodeFormValue) : encodeFormValue(normalized);
}

function definitionChanges(model, command) {
    const fields = extractPdfAcroFormFields(model);
    const field = fields.find(item => item.id === command.fieldId && item.ref);
    if (!field) throw new RangeError(`PDF form field was not found: ${command.fieldId}`);
    const current = fieldObject(model, field.ref);
    let renamed;
    let widget;
    if (command.partialName !== undefined) {
        const partial = pdfPartialFieldName(command.partialName);
        const prefix = field.partialName && field.name?.endsWith('.' + field.partialName)
            ? field.name.slice(0, -field.partialName.length) : field.partialName ? '' : field.name ? field.name + '.' : '';
        const qualified = prefix + partial;
        if (qualified !== field.name && fields.some(item => item !== field && item.name &&
            (item.name === qualified || item.name.startsWith(qualified + '.')))) {
            throw new RangeError(`PDF form field already exists: ${qualified}`);
        }
        if (field.partialName && qualified !== field.name) renamed = { previous: field.name, next: qualified };
        current.entries.T = encodeFormValue(partial);
    }
    if (command.alternateName !== undefined) {
        if (command.alternateName === null || command.alternateName === '') delete current.entries.TU;
        else {
            if (typeof command.alternateName !== 'string') throw new TypeError('PDF field description must be text');
            current.entries.TU = encodeFormValue(command.alternateName);
        }
    }
    if (command.defaultValue !== undefined) {
        if (!field.terminal) throw new TypeError('Select a terminal PDF field to change its default');
        const value = encodedDefaultValue(model, field, command.defaultValue);
        if (value === undefined) delete current.entries.DV;
        else current.entries.DV = value;
    }
    if ([command.widgetId, command.x, command.y, command.width, command.height].some(value => value !== undefined)) {
        const selected = field.widgets?.find(item => item.id === command.widgetId);
        if (!selected?.ref || !selected.rect) throw new RangeError('PDF widget does not belong to the selected field');
        const [left, , , top] = selected.rect;
        const x = command.x === undefined ? left : command.x;
        const y = command.y === undefined ? top - command.height : command.y;
        if (![command.width, command.height].every(value => Number.isFinite(value) && value > 0))
            throw new RangeError('PDF widget dimensions must be positive finite values');
        if (![x, y, x + command.width, y + command.height].every(Number.isFinite))
            throw new RangeError('PDF widget bounds must be finite');
        widget = field.ref === selected.ref ? current : fieldObject(model, selected.ref);
        widget.entries.Rect = [x, y, x + command.width, y + command.height];
    }
    if (command.partialName === undefined && command.alternateName === undefined && command.defaultValue === undefined && !widget) {
        throw new TypeError('PDF field edit must change a name, description, default value or widget size');
    }
    return { current, widget, renamed };
}

function rewriteFieldReferences(model, value, { previous, next }, depth = 0) {
    if (depth > 128) return value;
    if (Array.isArray(value)) {
        const items = value.map(item => rewriteFieldReferences(model, item, { previous, next }, depth + 1));
        return items.some((item, index) => item !== value[index]) ? items : value;
    }
    if (!isPdfDict(value)) return value;
    const entries = { ...value.entries };
    let changed = false;
    for (const [key, child] of Object.entries(entries)) {
        entries[key] = rewriteFieldReferences(model, child, { previous, next }, depth + 1);
        changed ||= entries[key] !== child;
    }
    const action = pdfNameValue(model.resolve(entries.S));
    const type = pdfNameValue(model.resolve(entries.Type));
    if (action === 'ResetForm' || action === 'SubmitForm' || type === 'SigFieldLock') {
        const fields = model.resolve(entries.Fields);
        if (Array.isArray(fields)) {
            const mapped = fields.map(item => {
                const name = pdfStructureStringValue(model.resolve(item));
                return name === previous || name?.startsWith(previous + '.') ? encodeFormValue(next + name.slice(previous.length)) : item;
            });
            if (mapped.some((item, index) => item !== fields[index])) { entries.Fields = mapped; changed = true; }
        }
    }
    return changed ? pdfDict(entries) : value;
}

export function validatePdfFormDefinition(model, command) {
    definitionChanges(model, command);
}

export function writePdfFormDefinition(model, command, addObject) {
    const { current, widget, renamed } = definitionChanges(model, command);
    const replacements = new Map([current, ...(widget && widget !== current ? [widget] : [])].map(({ ref, entries }) =>
        [objectKey(ref.objectNumber, ref.generationNumber), { ref, value: pdfDict(entries) }]));
    if (renamed) for (const [key, object] of model.objects) {
        const replacement = replacements.get(key);
        const source = replacement?.value ?? object.value;
        const value = rewriteFieldReferences(model, source, renamed);
        if (value !== source) replacements.set(key, { value, ref: { kind: 'ref', objectNumber: object.objectNumber, generationNumber: object.generationNumber } });
    }
    for (const { ref, value } of replacements.values()) addObject(ref, value);
}
