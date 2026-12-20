// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/editing/pdfEditingValidation.mjs
import { encodePdfTextStringHex } from '@mokrew/document/pdf/syntax/pdfTextString';
import { isPdfDict, isPdfRef, objectKey } from '@mokrew/document/pdf/syntax/pdfValues';

export function validatePageBox(value, label) {
    if (!Array.isArray(value) || value.length !== 4 || value.some((item) => !Number.isFinite(item))) {
        throw new TypeError(`PDF ${label} must contain four finite coordinates`);
    }
    if (value[2] <= value[0] || value[3] <= value[1]) {
        throw new RangeError(`PDF ${label} must have positive width and height`);
    }
}

export function validateRgb(value) {
    if (!Array.isArray(value) || value.length !== 3 || value.some((item) => !Number.isFinite(item) || item < 0 || item > 1)) {
        throw new RangeError('PDF color must contain three numbers from 0 through 1');
    }
}

export function parseRefSnapshot(value) {
    const match = /^(\d+)[ :](\d+)$/u.exec(value ?? '');
    return match ? { kind: 'ref', objectNumber: Number(match[1]), generationNumber: Number(match[2]) } : null;
}

export function parseOutlineRef(value) {
    return parseRefSnapshot(typeof value === 'string' ? value.replace(/^outline:/u, '') : value);
}

export function validateOutlineTitle(value) {
    if (typeof value !== 'string' || value.trim().length === 0) {
        throw new TypeError('PDF outline title must not be empty');
    }
    validatePdfTextString(value);
}

export function validatePdfTextString(value) {
    encodePdfTextStringHex(value);
}

export function editableOutlineRootContext(model, allowMissing) {
    const rootRef = model.catalog.entries.Outlines;
    if (rootRef === undefined && allowMissing) {
        if (!isPdfRef(model.trailer.entries.Root)) {
            throw new Error('PDF outline creation requires an editable indirect Catalog');
        }
        return null;
    }
    if (!isPdfRef(rootRef)) throw new Error('PDF outline editing requires an indirect Outlines root');
    const rootObject = model.objects.get(objectKey(rootRef.objectNumber, rootRef.generationNumber));
    if (!isPdfDict(rootObject?.value)) throw new Error('PDF outline root is not an editable indirect dictionary');
    return { rootRef, rootObject };
}

export function editableOutlineItemContext(model, outlineId) {
    const itemRef = parseOutlineRef(outlineId);
    if (!itemRef) throw new TypeError(`PDF outline id must identify an indirect object: ${outlineId}`);
    const key = objectKey(itemRef.objectNumber, itemRef.generationNumber);
    const object = model.objects.get(key);
    if (!isPdfDict(object?.value)) throw new RangeError(`PDF outline item was not found: ${outlineId}`);
    return { key, ref: itemRef, object };
}
