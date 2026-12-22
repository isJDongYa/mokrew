import type { PdfPageModel } from '../pdfTypes.js';
import type { PdfDictValue, PdfIndirectObject, PdfRefValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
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

export function clonePdfPageForDuplication({ model, sourcePage, pageRef, pageTreeRef, sourceEntries, objects, addObject, addContentStream, nextRef }: Record<string, any>) {
    if (!sourcePage?.dict || !isPdfDict(sourcePage.dict)) {
        throw new Error('PDF page duplication requires an editable page dictionary');
    }
    const pendingValue = (valueRef: PdfRefValue) => objects.get(objectKey(valueRef.objectNumber, valueRef.generationNumber))?.value
        ?? model.objects.get(objectKey(valueRef.objectNumber, valueRef.generationNumber))?.value;
    const cloneContent = (value: any[]): any => {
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
            const id=objectKey(annotation.objectNumber,annotation.generationNumber);
            if (annotationMap.has(id)) throw new Error('同一批注重复挂载，无法确认副本归属。');
            if (value.entries.P!==undefined && !sameRef(value.entries.P,sourcePage.pageRef))
                throw new Error('批注的页面引用与当前页不一致。');
            annotationMap.set(id, clonedRef);
            return { value, clonedRef };
        });
        const remap = (value: PdfValue): any => {
            if (isPdfRef(value)) {
                if (sameRef(value, sourcePage.pageRef)) return pageRef;
                return annotationMap.get(objectKey(value.objectNumber, value.generationNumber)) ?? value;
            }
            if (Array.isArray(value)) return value.map(remap);
            if (isPdfDict(value)) {
                return dict(Object.fromEntries(Object.entries(value.entries).map(([key, entry]): any => [key, remap(entry)])));
            }
            return value;
        };
        // Explicit self-links travel with the clone even when the action or
        // destination is indirect. Named destinations retain their document scope.
        const destination=(value: PdfValue | undefined)=>{
            const array=isPdfRef(value)?pendingValue(value):value;
            return Array.isArray(array) && sameRef(array[0],sourcePage.pageRef)?remap(array):value;
        };
        for (const annotation of annotations) {
            const original=annotation.value.entries;
            const copy={...remap(annotation.value).entries,P:pageRef};
            if (original.Dest!==undefined) copy.Dest=destination(original.Dest);
            const action=isPdfRef(original.A)?pendingValue(original.A):original.A;
            if (isPdfDict(action) && (action.entries.S as { value?: string })?.value==='GoTo') {
                const target=destination(action.entries.D);
                if(target!==action.entries.D) copy.A=dict({...remap(action).entries,D:target});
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

function validateDuplicatableAnnotation(value: PdfValue | undefined) {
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

function resolvePendingArray(model: PdfDocumentModel, objects: Map<string, PdfIndirectObject>, value: Record<string, any>) {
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

function sameRef(left: PdfRefValue, right: Record<string, any>) {
    return isPdfRef(left) && isPdfRef(right)
        && left.objectNumber === right.objectNumber
        && left.generationNumber === right.generationNumber;
}
