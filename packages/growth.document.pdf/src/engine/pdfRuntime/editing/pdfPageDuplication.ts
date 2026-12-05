// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/editing/pdfPageDuplication.mjs
import { cloneTaggedPageAssociations, planPdfTaggedPageDuplication } from './pdfPageTagDuplication.js';
import { createPdfAuthoredContentStreamAst, readPdfDocumentContentStreamAst } from '../document/pdfDocumentAst.js';
import { isPdfDict, isPdfName, isPdfRef, isPdfStream, objectKey } from '../syntax/pdfValues.js';

export function validateDuplicatablePdfPage(model, page) {
    if (!page?.dict || !isPdfDict(page.dict)) {
        throw new Error('PDF page duplication requires an editable page dictionary');
    }
    planPdfTaggedPageDuplication(model,page);
    for (const annotation of resolveArray(model, page.dict.entries.Annots)) {
        if (!isPdfRef(annotation)) {
            throw new Error('PDF page duplication requires indirect annotation dictionaries');
        }
        const value = model.objects.get(objectKey(annotation.objectNumber, annotation.generationNumber))?.value;
        validateDuplicatableAnnotation(value);
    }
}

export function clonePdfPageForDuplication({ model, sourcePage, pageRef, pageTreeRef, sourceEntries, objects, addObject, addContentStream, nextRef }) {
    if (!sourcePage?.dict || !isPdfDict(sourcePage.dict)) {
        throw new Error('PDF page duplication requires an editable page dictionary');
    }
    const pendingValue = (valueRef) => objects.get(objectKey(valueRef.objectNumber, valueRef.generationNumber))?.value
        ?? model.objects.get(objectKey(valueRef.objectNumber, valueRef.generationNumber))?.value;
    const cloneContent = (value) => {
        if (Array.isArray(value)) return value.map(cloneContent);
        const source = isPdfRef(value) ? pendingValue(value) : value;
        if (Array.isArray(source)) return source.map(cloneContent);
        if (!isPdfStream(source)) {
            throw new Error('PDF page duplication requires content streams or arrays of content streams');
        }
        const contentRef = nextRef();
        const ast = readPdfDocumentContentStreamAst(model, source, { ref: isPdfRef(value) ? value : undefined });
        addObject(contentRef, {
            kind: 'stream',
            dict: dict({ ...source.dict.entries }),
            data: Buffer.from(source.data),
        });
        if (ast.meta.dirtyState !== 'clean') {
            addContentStream(contentRef, createPdfAuthoredContentStreamAst(model, contentRef, ast.nodes, ast));
        }
        return contentRef;
    };
    if (!sourceEntries || typeof sourceEntries !== 'object' || Array.isArray(sourceEntries)) {
        throw new Error('PDF page duplication requires materialized source page entries');
    }
    const entries = { ...sourceEntries, Parent: pageTreeRef };
    const structureKey = cloneTaggedPageAssociations({ model, sourcePage, pageRef, addObject, nextRef });
    if (structureKey !== undefined) entries.StructParents = structureKey;
    if (entries.Contents !== undefined) entries.Contents = cloneContent(entries.Contents);
    const sourceAnnotations = resolvePendingArray(model, objects, entries.Annots);
    if (sourceAnnotations.length > 0) {
        const annotationMap = new Map();
        const annotations = sourceAnnotations.map((annotation) => {
            if (!isPdfRef(annotation)) throw new Error('PDF page duplication requires indirect annotation dictionaries');
            const value = pendingValue(annotation);
            validateDuplicatableAnnotation(value);
            const clonedRef = nextRef();
            annotationMap.set(objectKey(annotation.objectNumber, annotation.generationNumber), clonedRef);
            return { value, clonedRef };
        });
        const remap = (value) => {
            if (isPdfRef(value)) {
                if (sameRef(value, sourcePage.pageRef)) return pageRef;
                return annotationMap.get(objectKey(value.objectNumber, value.generationNumber)) ?? value;
            }
            if (Array.isArray(value)) return value.map(remap);
            if (isPdfDict(value)) {
                return dict(Object.fromEntries(Object.entries(value.entries).map(([key, entry]) => [key, remap(entry)])));
            }
            return value;
        };
        for (const annotation of annotations) addObject(annotation.clonedRef, remap(annotation.value));
        entries.Annots = annotations.map(({ clonedRef }) => clonedRef);
    }
    else {
        delete entries.Annots;
    }
    return {
        ...sourcePage,
        pageRef,
        dict: dict(entries),
        created: true,
        blank: Boolean(sourcePage.blank),
    };
}

function validateDuplicatableAnnotation(value) {
    if (!isPdfDict(value)) {
        throw new Error('PDF page duplication requires editable annotation dictionaries');
    }
    if (isPdfName(value.entries.Subtype) && value.entries.Subtype.value === 'Widget') {
        throw new Error('PDF page duplication is blocked until the AcroForm widget field graph can be cloned');
    }
    if (value.entries.StructParent !== undefined) {
        throw new Error('PDF page duplication is blocked until annotation structure-tree mappings can be cloned');
    }
}

function resolveArray(model, value) {
    if (value === undefined) return [];
    const resolved = model.resolve(value);
    return Array.isArray(resolved) ? [...resolved] : [];
}

function resolvePendingArray(model, objects, value) {
    if (value === undefined) return [];
    if (Array.isArray(value)) return [...value];
    if (isPdfRef(value)) {
        const key = objectKey(value.objectNumber, value.generationNumber);
        const resolved = objects.get(key)?.value ?? model.objects.get(key)?.value;
        return Array.isArray(resolved) ? [...resolved] : [];
    }
    return [];
}

function dict(entries) {
    return { kind: 'dict', entries };
}

function sameRef(left, right) {
    return isPdfRef(left) && isPdfRef(right)
        && left.objectNumber === right.objectNumber
        && left.generationNumber === right.generationNumber;
}
