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
import type { PdfPageModel, PdfDocumentMutation } from '../pdfTypes.js';
import type { PdfDictValue, PdfRefValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { cloneTaggedPageAssociations, planPdfTaggedPageDuplication } from './pdfPageTagDuplication.js';
import { createPdfAuthoredContentStreamAst, readPdfDocumentContentStreamAst } from '../document/pdfDocumentAst.js';
import { isPdfDict, isPdfName, isPdfRef, isPdfStream, objectKey } from '@mokrew/document/pdf/syntax/pdfValues';

export function validateDuplicatablePdfPage(model: PdfDocumentModel, page: PdfPageModel) {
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

type PendingObjects=ReadonlyMap<string,PdfDocumentMutation['objects'][number]>;
type EditablePage=import('./pdfPageSequence.js').EditablePage;
type CloneContext=import('./pdfCatalogWriter.js').ObjectWriter & {
    objects:PendingObjects;
    sourcePage:EditablePage;
    pageRef:PdfRefValue;
    pageTreeRef:PdfRefValue;
    sourceEntries:PdfDictValue['entries'];
    addContentStream(ref:PdfRefValue,ast:ReturnType<typeof createPdfAuthoredContentStreamAst>):void;
};

export function clonePdfPageForDuplication({ model, sourcePage, pageRef, pageTreeRef, sourceEntries, objects, addObject, addContentStream, nextRef }: CloneContext):EditablePage {
    if (!sourcePage?.dict || !isPdfDict(sourcePage.dict)) {
        throw new Error('PDF page duplication requires an editable page dictionary');
    }
    const pendingValue = (valueRef: PdfRefValue) => objects.get(objectKey(valueRef.objectNumber, valueRef.generationNumber))?.value
        ?? model.objects.get(objectKey(valueRef.objectNumber, valueRef.generationNumber))?.value;
    const cloneContent = (value: PdfValue): PdfValue => {
        if (Array.isArray(value)) return value.map(cloneContent);
        const source = isPdfRef(value) ? pendingValue(value) : value;
        if (Array.isArray(source)) return source.map(cloneContent);
        if (!isPdfStream(source)) {
            throw new Error('PDF page duplication requires content streams or arrays of content streams');
        }
        const contentRef = nextRef();
        const ast = readPdfDocumentContentStreamAst(model, source, { ref: isPdfRef(value) ? value : undefined });
        addObject(contentRef, {
            kind: 'stream' as const,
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
    const entries:PdfDictValue["entries"] = { ...sourceEntries, Parent: pageTreeRef };
    const structureKey = cloneTaggedPageAssociations({ model, sourcePage, pageRef, addObject, nextRef });
    if (structureKey !== undefined) entries.StructParents = structureKey;
    if (entries.Contents !== undefined) entries.Contents = cloneContent(entries.Contents);
    const sourceAnnotations = resolvePendingArray(model, objects, entries.Annots);
    if (sourceAnnotations.length > 0) {
        const annotationMap = new Map<string,PdfRefValue>();
        const annotations = sourceAnnotations.map((annotation) => {
            if (!isPdfRef(annotation)) throw new Error('PDF page duplication requires indirect annotation dictionaries');
            const value = pendingValue(annotation);
            validateDuplicatableAnnotation(value);
            const clonedRef = nextRef();
            const id=objectKey(annotation.objectNumber,annotation.generationNumber);
            if (annotationMap.has(id)) throw new Error('同一批注重复挂载，无法确认副本归属。');
            if (value.entries.P!==undefined && !sameRef(value.entries.P,sourcePage.pageRef))
                throw new Error('批注的页面引用与当前页不一致。');
            annotationMap.set(id, clonedRef);
            return { value, clonedRef };
        });
        const remapEntries = (value:PdfDictValue):PdfDictValue['entries'] =>
            Object.fromEntries(Object.entries(value.entries).map(([key, entry]) => [key, remap(entry)]));
        const remap = (value: PdfValue): PdfValue => {
            if (isPdfRef(value)) {
                if (sameRef(value, sourcePage.pageRef)) return pageRef;
                return annotationMap.get(objectKey(value.objectNumber, value.generationNumber)) ?? value;
            }
            if (Array.isArray(value)) return value.map(remap);
            if (isPdfDict(value)) {
                return dict(remapEntries(value));
            }
            return value;
        };
        // Explicit self-links travel with the clone even when the action or
        // destination is indirect. Named destinations retain their document scope.
        const destination=(value: PdfValue)=>{
            const array=isPdfRef(value)?pendingValue(value):value;
            return Array.isArray(array) && sameRef(array[0],sourcePage.pageRef)?remap(array):value;
        };
        for (const annotation of annotations) {
            const original=annotation.value.entries;
            const copy:PdfDictValue["entries"]={...remapEntries(annotation.value),P:pageRef};
            if (original.Dest!==undefined) copy.Dest=destination(original.Dest);
            const action=isPdfRef(original.A)?pendingValue(original.A):original.A;
            if (isPdfDict(action) && isPdfName(action.entries.S) && action.entries.S.value==='GoTo' && action.entries.D!==undefined) {
                const target=destination(action.entries.D);
                if(target!==action.entries.D) copy.A=dict({...remapEntries(action),D:target});
            }
            addObject(annotation.clonedRef, dict(copy));
        }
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

function validateDuplicatableAnnotation(value: PdfValue | undefined): asserts value is PdfDictValue {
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

function resolveArray(model: PdfDocumentModel, value: PdfValue | undefined): PdfValue[] {
    if (value === undefined) return [];
    const resolved = model.resolve(value);
    return Array.isArray(resolved) ? [...resolved] : [];
}

function resolvePendingArray(model: PdfDocumentModel, objects: PendingObjects, value: PdfValue | undefined):PdfValue[] {
    if (value === undefined) return [];
    if (Array.isArray(value)) return [...value];
    if (isPdfRef(value)) {
        const key = objectKey(value.objectNumber, value.generationNumber);
        const resolved = objects.get(key)?.value ?? model.objects.get(key)?.value;
        return Array.isArray(resolved) ? [...resolved] : [];
    }
    return [];
}

function dict(entries: Record<string, PdfValue>): PdfDictValue {
    return { kind: 'dict' as const, entries };
}

function sameRef(left: PdfValue | undefined, right: PdfValue | undefined) {
    return isPdfRef(left) && isPdfRef(right)
        && left.objectNumber === right.objectNumber
        && left.generationNumber === right.generationNumber;
}
