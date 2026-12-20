// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/document/pdfAcroformStructure.mjs
import { decodePdfStreamData } from '../filters/pdfFilters.js';
import { pdfIntegerValue, pdfNameValue, pdfNumberArray, pdfNumericValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfRef, isPdfStream } from '@mokrew/document/pdf/syntax/pdfValues';
import { createPdfAnnotationSnapshot } from './pdfAnnotationStructure.js';
import { pdfStructureResolvedArray, pdfStructureResolvedDict, pdfStructureResolvedValue, pdfStructureRefKey, pdfStructureSnapshotValue, pdfStructureStringValue, } from './pdfDocumentStructureHelpers.js';
import { pdfStructureAdditionalActionsSnapshot } from './pdfActionStructure.js';
import { pdfStandardDateFormat, pdfStandardNumberRule, describePdfCalculations } from './pdfStandardFormRules.js';
const PDF_FORM_FIELD_FLAGS = {
    common: [
        [1, 'ReadOnly'],
        [2, 'Required'],
        [4, 'NoExport'],
    ],
    Tx: [
        [4096, 'Multiline'],
        [8192, 'Password'],
        [1048576, 'FileSelect'],
        [4194304, 'DoNotSpellCheck'],
        [8388608, 'DoNotScroll'],
        [16777216, 'Comb'],
        [33554432, 'RichText'],
    ],
    Btn: [
        [16384, 'NoToggleToOff'],
        [32768, 'Radio'],
        [65536, 'Pushbutton'],
        [33554432, 'RadiosInUnison'],
    ],
    Ch: [
        [131072, 'Combo'],
        [262144, 'Edit'],
        [524288, 'Sort'],
        [2097152, 'MultiSelect'],
        [4194304, 'DoNotSpellCheck'],
        [67108864, 'CommitOnSelChange'],
    ],
};
export function refSnapshot(value) {
    return pdfStructureRefKey(value) ?? undefined;
}
function fieldFlagNames(flags, type) {
    if (typeof flags !== 'number') {
        return undefined;
    }
    const names = [...PDF_FORM_FIELD_FLAGS.common, ...(type ? PDF_FORM_FIELD_FLAGS[type] ?? [] : [])]
        .flatMap(([bit, name]) => (flags & bit) !== 0 ? [name] : []);
    return names.length > 0 ? names : undefined;
}
function isWidgetAnnotation(dict) {
    return pdfNameValue(dict.entries.Subtype) === 'Widget';
}
function isWidgetOnly(dict) {
    return isWidgetAnnotation(dict) && dict.entries.T === undefined;
}
export function fieldRefId(value) {
    return isPdfRef(value) ? `field:${pdfStructureRefKey(value)}` : null;
}
function childFieldValues(document, kids) {
    return kids.filter((kid) => {
        const dict = pdfStructureResolvedDict(document, kid);
        return Boolean(dict && !isWidgetOnly(dict));
    });
}
function fieldOptions(document, value) {
    const options = pdfStructureResolvedArray(document, value).flatMap((option) => {
        const resolved = pdfStructureResolvedValue(document, option);
        const string = value => pdfStructureStringValue(pdfStructureResolvedValue(document, value));
        const exportValue = Array.isArray(resolved) ? string(resolved[0]) : string(resolved);
        const displayValue = Array.isArray(resolved) ? string(resolved[1]) : undefined;
        if (exportValue !== undefined) return [{ exportValue, ...(displayValue !== undefined ? { displayValue } : {}) }];
        return [];
    });
    return options.length > 0 ? options : undefined;
}
function widgetPages(document) {
    const pages = new Map();
    const annotations = new Map();
    for (const page of document.getPages()) {
        const context = { pageNumber: page.pageNumber, pageRef: page.pageRef };
        const key = refSnapshot(page.pageRef);
        if (key) pages.set(key, context);
        for (const annotation of pdfStructureResolvedArray(document, page.dict.entries.Annots)) {
            const id = isPdfRef(annotation) ? refSnapshot(annotation) : annotation;
            if (!annotations.has(id)) annotations.set(id, context);
        }
    }
    return { pages, annotations };
}
function fieldWidgets(document, fieldValue, field, kids, { pages, annotations }) {
    const widgetValues = [
        ...(isWidgetAnnotation(field) ? [fieldValue] : []),
        ...kids.filter((kid) => {
            const kidDict = pdfStructureResolvedDict(document, kid);
            return Boolean(kidDict && isWidgetOnly(kidDict));
        }),
    ];
    const widgets = widgetValues.flatMap((widgetValue, index) => {
        const widget = pdfStructureResolvedDict(document, widgetValue);
        const pageRef = isPdfRef(widget?.entries.P) ? refSnapshot(widget.entries.P) : undefined;
        const page = (pageRef && pages.get(pageRef)) ?? annotations.get(isPdfRef(widgetValue) ? refSnapshot(widgetValue) : widgetValue);
        const snapshot = createPdfAnnotationSnapshot(document, widgetValue, {
            fallbackIdIndex: index + 1,
            pageNumber: page?.pageNumber,
            pageRef: page?.pageRef ?? null,
        });
        return snapshot ? [snapshot] : [];
    });
    return widgets.length > 0 ? widgets : undefined;
}
function fieldValue(document, input, type, entry = false) {
    const value = pdfStructureResolvedValue(document, input);
    if (isPdfStream(value) && type === 'Tx') {
        try { return pdfStructureStringValue(decodePdfStreamData(value.data, value.dict).toString('latin1')); }
        catch { return undefined; }
    }
    if (typeof value === 'string') return pdfStructureStringValue(value);
    if (Array.isArray(value)) return entry ? undefined : value.map(item => fieldValue(document, item, type, true)).filter(item => item !== undefined);
    return pdfStructureSnapshotValue(value);
}
function signatureLock(document, field) {
    const lock = pdfStructureResolvedDict(document, field.entries.Lock);
    if (!lock) return undefined;
    const action = pdfNameValue(lock.entries.Action);
    const permissions = pdfIntegerValue(lock.entries.P);
    const fieldNames = pdfStructureResolvedArray(document, lock.entries.Fields).flatMap(entry => {
        const name = pdfStructureStringValue(pdfStructureResolvedValue(document, entry));
        return name === undefined ? [] : [name];
    });
    const signature = pdfStructureResolvedDict(document, field.entries.V);
    return { action, fieldNames, ...(permissions === null ? {} : { permissions }),
        signed: Boolean(signature?.entries.Contents !== undefined && pdfStructureResolvedArray(document, signature.entries.ByteRange).length >= 4) };
}
function extractFormFields(document, values, output, inherited, pageContexts, visited = new Set(), depth = 0) {
    if (depth > 40) {
        return;
    }
    for (const value of values) {
        const fieldRef = isPdfRef(value) ? value : null;
        const key = pdfStructureRefKey(fieldRef);
        if (key && visited.has(key)) {
            continue;
        }
        if (key) {
            visited.add(key);
        }
        const field = pdfStructureResolvedDict(document, value);
        if (!field) {
            continue;
        }
        const entry = key => pdfStructureResolvedValue(document, field.entries[key]);
        const partialName = pdfStructureStringValue(entry('T'));
        const name = partialName
            ? [inherited.name, partialName].filter(Boolean).join('.')
            : inherited.name;
        const type = pdfNameValue(entry('FT')) ?? inherited.type;
        const ownValue = fieldValue(document, field.entries.V, type);
        const valueSnapshot = typeof ownValue !== 'undefined' ? ownValue : inherited.value;
        const ownDefaultValue = fieldValue(document, field.entries.DV, type);
        const defaultValue = typeof ownDefaultValue !== 'undefined' ? ownDefaultValue : inherited.defaultValue;
        const richTextValue = pdfStructureStringValue(entry('RV'));
        const defaultStyle = pdfStructureStringValue(entry('DS'));
        const ownMaxLength = pdfIntegerValue(entry('MaxLen'));
        const maxLength = ownMaxLength !== null && ownMaxLength >= 0 ? ownMaxLength : inherited.maxLength;
        const selectedIndexes = pdfNumberArray(entry('I'));
        const topIndex = pdfNumericValue(entry('TI'));
        const flags = pdfIntegerValue(entry('Ff')) ?? inherited.flags;
        const defaultAppearance = pdfStructureStringValue(entry('DA')) ?? inherited.defaultAppearance;
        const quadding = pdfNumericValue(entry('Q')) ?? inherited.quadding;
        const alternateName = pdfStructureStringValue(entry('TU'));
        const mappingName = pdfStructureStringValue(entry('TM'));
        const additionalActions = pdfStructureAdditionalActionsSnapshot(document, field.entries.AA);
        const options = fieldOptions(document, field.entries.Opt);
        const kids = pdfStructureResolvedArray(document, field.entries.Kids);
        const childValues = childFieldValues(document, kids);
        const childRefs = childValues.flatMap((child) => {
            const childRef = isPdfRef(child) ? refSnapshot(child) : undefined;
            return childRef ? [childRef] : [];
        });
        const widgets = fieldWidgets(document, value, field, kids, pageContexts);
        const fieldSnapshot = {
            id: `field:${key ?? output.length + 1}`,
            ...(key ? { ref: key } : {}),
            ...(inherited.parentRef ? { parentRef: inherited.parentRef } : {}),
            childRefs,
            terminal: childValues.length === 0,
        };
        if (name) {
            fieldSnapshot.name = name;
        }
        if (partialName) {
            fieldSnapshot.partialName = partialName;
        }
        if (alternateName) {
            fieldSnapshot.alternateName = alternateName;
        }
        if (mappingName) {
            fieldSnapshot.mappingName = mappingName;
        }
        if (type) {
            fieldSnapshot.type = type;
        }
        if (typeof valueSnapshot !== 'undefined') {
            fieldSnapshot.value = valueSnapshot;
        }
        if (inherited.value !== undefined) fieldSnapshot.inheritedValue = inherited.value;
        if (typeof defaultValue !== 'undefined') {
            fieldSnapshot.defaultValue = defaultValue;
        }
        if (richTextValue) {
            fieldSnapshot.richTextValue = richTextValue;
        }
        if (defaultStyle) {
            fieldSnapshot.defaultStyle = defaultStyle;
        }
        if (typeof maxLength === 'number') {
            fieldSnapshot.maxLength = maxLength;
        }
        if (selectedIndexes) {
            fieldSnapshot.selectedIndexes = selectedIndexes;
        }
        if (typeof topIndex === 'number') {
            fieldSnapshot.topIndex = topIndex;
        }
        if (typeof flags === 'number') {
            fieldSnapshot.flags = flags;
            const flagNames = fieldFlagNames(flags, type);
            if (flagNames) {
                fieldSnapshot.flagNames = flagNames;
            }
        }
        if (defaultAppearance) {
            fieldSnapshot.defaultAppearance = defaultAppearance;
            const face=defaultAppearance.match(/\/([^\s/()[\]<>%]+)\s+([\d.]+)\s+Tf\b/u);
            const acroForm=pdfStructureResolvedDict(document,document.catalog.entries.AcroForm);
            const fonts=face && pdfStructureResolvedDict(document,pdfStructureResolvedDict(document,acroForm.entries.DR)?.entries.Font);
            const name=face && pdfNameValue(pdfStructureResolvedDict(document,fonts?.entries[face[1]])?.entries.BaseFont);
            if (name) fieldSnapshot.appearanceFont=name;
        }
        if (typeof quadding === 'number') {
            fieldSnapshot.quadding = quadding;
        }
        if (options) {
            fieldSnapshot.options = options;
        }
        if (additionalActions) {
            fieldSnapshot.additionalActions = additionalActions;
            if (type === 'Tx' && !(flags & (4096 | 8192 | 1048576 | 33554432))) {
                const dateFormat = pdfStandardDateFormat(additionalActions);
                if (dateFormat) fieldSnapshot.dateFormat = dateFormat;
                const numeric=pdfStandardNumberRule(additionalActions);
                if (numeric) fieldSnapshot.numberRule=numeric;
            }
        }
        if (widgets) {
            fieldSnapshot.widgets = widgets;
        }
        if (type === 'Sig') {
            const signature=pdfStructureResolvedDict(document,field.entries.V);
            const signed=signature?.entries.Contents!==undefined && pdfStructureResolvedArray(document,signature.entries.ByteRange).length>=4;
            fieldSnapshot.signatureStatus=signed ? 'signed' : signature || (flags&1) ? 'restricted' : 'unsigned';
            const lock = signatureLock(document, field);
            if (lock) fieldSnapshot.signatureLock = lock;
        }
        output.push(fieldSnapshot);
        const ownRef = key ?? inherited.parentRef;
        extractFormFields(document, childValues, output, {
            name,
            type,
            value: valueSnapshot,
            defaultValue,
            flags,
            defaultAppearance,
            quadding,
            maxLength,
            ...(ownRef ? { parentRef: ownRef } : {}),
        }, pageContexts, visited, depth + 1);
    }
}
export function extractPdfAcroFormFields(document) {
    const acroForm = pdfStructureResolvedDict(document, document.catalog.entries.AcroForm);
    if (!acroForm) {
        return [];
    }
    const fields = [];
    extractFormFields(document, pdfStructureResolvedArray(document, acroForm.entries.Fields), fields, {
        defaultAppearance: pdfStructureStringValue(acroForm.entries.DA),
        quadding: pdfNumericValue(acroForm.entries.Q) ?? undefined,
    }, widgetPages(document));
    describePdfCalculations(fields,pdfStructureResolvedArray(document,acroForm.entries.CO).flatMap(entry=>fieldRefId(entry)??[]));
    return fields;
}
export { extractPdfAcroForm } from './pdfAcroformSummary.js';
