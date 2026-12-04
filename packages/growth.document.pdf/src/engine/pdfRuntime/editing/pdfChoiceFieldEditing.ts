// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/editing/pdfChoiceFieldEditing.mjs
const PDF_CHOICE_EDIT = 1 << 18;
const PDF_CHOICE_MULTI_SELECT = 1 << 21;

export function validatePdfChoiceFieldValue(field, value) {
    if (value === null) {
        if (field.inheritedValue === undefined) return;
        throw new Error(`PDF choice field has an inherited value: ${field.name}`);
    }
    const values = Array.isArray(value) ? value : [value];
    const multiSelect = isPdfMultiSelectChoiceField(field);
    if (Array.isArray(value) && !multiSelect) {
        throw new TypeError(`PDF single-select choice field value must be a string: ${field.name}`);
    }
    if (values.some((item) => typeof item !== 'string')) {
        throw new TypeError(`PDF choice field value must be a string${multiSelect ? ' or string array' : ''}: ${field.name}`);
    }
    if (new Set(values).size !== values.length) {
        throw new RangeError(`PDF multi-select choice field values must be unique: ${field.name}`);
    }
    const allowed = new Set((field.options ?? []).map(({ exportValue }) => exportValue));
    const editable = ((field.flags ?? 0) & PDF_CHOICE_EDIT) !== 0;
    if (!editable && allowed.size > 0 && values.some((item) => !allowed.has(item))) {
        throw new RangeError(`PDF choice field value is not present in Opt: ${field.name}`);
    }
}

export function pdfChoiceFieldSelection(field, value) {
    if (!isPdfMultiSelectChoiceField(field)) return { value };
    const requested = new Set(Array.isArray(value) ? value : [value]);
    const ordered = (field.options ?? [])
        .map(({ exportValue }, index) => ({ exportValue, index }))
        .filter(({ exportValue }) => requested.has(exportValue));
    return {
        value: ordered.map(({ exportValue }) => exportValue),
        selectedIndexes: ordered.map(({ index }) => index),
    };
}

export function isPdfMultiSelectChoiceField(field) {
    return field?.type === 'Ch' && ((field.flags ?? 0) & PDF_CHOICE_MULTI_SELECT) !== 0;
}
