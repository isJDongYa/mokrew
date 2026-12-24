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
import { omitUndefined } from '@mokrew/contracts/field-values';
import type { ParsedPdfPage, PdfPageInheritedAttributeSource, PdfDictValue, PdfIndirectObject, PdfRefValue, PdfValue } from '../syntax/valueTypes.js';
import { pdfDictFromValue, pdfDictValue, pdfNumberArray, pdfNumericValue, pdfStreamFromValue, resolvePdfValue, } from '../syntax/pdfValueAccessors.js';
import { isPdfDict, isPdfName, isPdfRef, objectKey, } from '../syntax/pdfValues.js';
const PAGE_TREE_DEPTH_LIMIT = 256;
const PAGE_TREE_NODE_LIMIT = 100_000;
function normalizePdfRotation(value: number): 0 | 90 | 180 | 270 {
    const normalized = ((Math.round(value / 90) * 90) % 360 + 360) % 360;
    return normalized === 90 || normalized === 180 || normalized === 270 ? normalized : 0;
}
function collectPageContentStreams(objects: Map<string, PdfIndirectObject>, page: PdfDictValue) {
    const contents = pdfDictValue(objects, page, 'Contents');
    if (Array.isArray(contents)) {
        return contents
            .map((entry) => pdfStreamFromValue(resolvePdfValue(objects, entry)))
            .filter((entry) => entry !== null);
    }
    const stream = pdfStreamFromValue(contents);
    return stream ? [stream] : [];
}
function hasPdfDictEntry(dict: PdfDictValue, key: string) {
    return Object.prototype.hasOwnProperty.call(dict.entries, key);
}
function pageAttributeSource(objectType: 'Page' | 'Pages', objectRef: PdfRefValue | null) {
    return {
        objectType,
        objectRef,
        inherited: objectType === 'Pages',
    };
}
function defaultPageAttributeSource(): PdfPageInheritedAttributeSource {
    return {
        objectType: 'default',
        objectRef: null,
        inherited: false,
    };
}
interface InheritedAttribute<T> {
    value: T;
    source: PdfPageInheritedAttributeSource;
}
interface PageAncestors {
    ancestors: PdfRefValue[];
    resources?: InheritedAttribute<PdfDictValue>;
    mediaBox?: InheritedAttribute<number[]>;
    cropBox?: InheritedAttribute<number[]>;
    rotation?: InheritedAttribute<number>;
}
interface PageTreeRepair {
    ref: PdfRefValue;
    value: PdfDictValue;
    diagnostic: {
        objectRef: string;
        omitted: {index: number; targetRef: string}[];
        declaredCount: number | null;
        recoveredCount: number;
    };
}
export function pdfPageAt<T>(pages: readonly T[], pageNumber: number): T {
    const page = pages[pageNumber - 1];
    if (page === undefined) throw new RangeError('Unknown PDF page ' + pageNumber);
    return page;
}

export function pdfBoxCoordinates(box: readonly number[]): [number, number, number, number] {
    const [left, bottom, right, top] = box;
    if (left === undefined || bottom === undefined || right === undefined || top === undefined)
        throw new RangeError('PDF page box requires four coordinates');
    return [left, bottom, right, top];
}

function pageInheritance(ancestors: PdfRefValue[], resources: InheritedAttribute<PdfDictValue>, mediaBox: InheritedAttribute<number[]>, cropBox: InheritedAttribute<number[]>, rotation: InheritedAttribute<number>) {
    return {
        ancestors: ancestors.map((entry) => ({ ...entry })),
        attributes: {
            Resources: { ...resources.source },
            MediaBox: { ...mediaBox.source },
            CropBox: { ...cropBox.source },
            Rotate: { ...rotation.source },
        },
    };
}
function backEdge(owner: PdfRefValue,kids: PdfValue,index: number,target: PdfRefValue,empty = false) {
    const objectRef = refKey(owner).replace(' ',':');
    const targetRef = refKey(target).replace(' ',':');
    const kidsRef = isPdfRef(kids) ? refKey(kids).replace(' ',':') : undefined;
    const details = objectRef + ' /Kids[' + index + '] -> ' + targetRef;
    return Object.assign(new Error('PDF Page Tree contains a cycle'
        + (empty ? ' without any readable pages' : '') + ' at ' + details),
        {code:'pdf-pages.back-edge',objectRef,index,targetRef,...(kidsRef ? {kidsRef} : {})});
}
function pageTreeFieldError(ref: PdfRefValue | null,key: string,message: string) {
    return Object.assign(new Error(message),{code:'pdf-pages.invalid-field',
        objectRef:ref?refKey(ref).replace(' ',':'):'Catalog',key});
}
export function recoverPdfPageTree(objects: Map<string, PdfIndirectObject>, catalog: PdfDictValue, strict = false) {
    const repairs: PageTreeRepair[] = [];
    const pages = collectPdfPages(objects, catalog, strict ? undefined : repairs);
    if (repairs.length && !pages.length) {
        const repair = repairs.find(item=>item.diagnostic.omitted.length);
        if (!repair || !repair.diagnostic.omitted[0]) throw pageTreeFieldError(null,'Pages','No readable PDF pages');
        const kids = referencedDict(objects,repair.ref)?.entries.Kids;
        const index = repair.diagnostic.omitted[0].index;
        const children = resolvePdfValue(objects,kids);
        const target = Array.isArray(children) ? children[index] : undefined;
        if (!kids || !isPdfRef(target)) throw pageTreeFieldError(repair.ref,'Kids','Invalid PDF page reference');
        throw backEdge(repair.ref,kids,index,target,true);
    }
    return { pages, repairs };
}
export function collectPdfPages(objects: Map<string, PdfIndirectObject>, catalog: PdfDictValue, repairs?: PageTreeRepair[]) {
    const pagesRootRef = catalog?.entries?.Pages;
    if (pagesRootRef === undefined) {
        if (!repairs) throw pageTreeFieldError(null,'Pages','PDF Catalog Pages is missing');
        return [];
    }
    if (!isPdfRef(pagesRootRef)) throw pageTreeFieldError(null,'Pages','PDF Catalog Pages must be an indirect reference');
    const pagesRoot = referencedDict(objects, pagesRootRef);
    if (!pagesRoot) {
        if (!repairs) throw pageTreeFieldError(null,'Pages','PDF Catalog Pages reference is unresolved');
        return [];
    }
    const pages: ParsedPdfPage[] = [];
    const visiting = new Set<string>();
    const visited = new Set<string>();
    let visitedCount = 0;
    const walk = (node: PdfDictValue, nodeRef: PdfRefValue, parentRef: PdfRefValue | null, inherited: PageAncestors, depth: number) => {
        if (depth > PAGE_TREE_DEPTH_LIMIT) throw new Error(`PDF Page Tree exceeds depth limit ${PAGE_TREE_DEPTH_LIMIT}`);
        const key = refKey(nodeRef);
        if (visiting.has(key)) throw new Error('PDF Page Tree contains a cycle');
        if (visited.has(key)) throw new Error('PDF Page Tree contains a duplicate Page or Pages reference');
        visiting.add(key);
        visited.add(key);
        visitedCount += 1;
        if (visitedCount > PAGE_TREE_NODE_LIMIT) throw new Error(`PDF Page Tree exceeds node limit ${PAGE_TREE_NODE_LIMIT}`);
        const type = isPdfName(node.entries.Type) ? node.entries.Type.value : undefined;
        if (type !== 'Page' && type !== 'Pages') throw pageTreeFieldError(nodeRef,'Type',`PDF Page Tree node has invalid Type: ${type ?? 'missing'}`);
        if (parentRef ? !sameRef(node.entries.Parent, parentRef) : pdfDictValue(objects, node, 'Parent') !== undefined) {
            assertAcyclicParents(objects, nodeRef);
            throw pageTreeFieldError(nodeRef,'Parent',parentRef ? 'PDF Page Tree Parent does not match its containing Kids array'
                : 'PDF Page Tree root must not have a Parent');
        }
        const objectType = type === 'Page' ? 'Page' : 'Pages';
        const source = pageAttributeSource(objectType, nodeRef);
        const directResources = hasPdfDictEntry(node, 'Resources')
            ? pdfDictFromValue(pdfDictValue(objects, node, 'Resources'))
            : null;
        const directMediaBox = hasPdfDictEntry(node, 'MediaBox') ? pdfNumberArray(pdfDictValue(objects, node, 'MediaBox')) : null;
        const directCropBox = hasPdfDictEntry(node, 'CropBox') ? pdfNumberArray(pdfDictValue(objects, node, 'CropBox')) : null;
        const directRotation = hasPdfDictEntry(node, 'Rotate') ? pdfNumericValue(pdfDictValue(objects, node, 'Rotate')) : null;
        const resources = directResources ? { value: directResources, source } : inherited.resources;
        const mediaBox = directMediaBox ? { value: directMediaBox, source } : inherited.mediaBox;
        const cropBox = directCropBox ? { value: directCropBox, source } : inherited.cropBox;
        const rotation = directRotation !== null ? { value: directRotation, source } : inherited.rotation;
        if (type === 'Page') {
            const emptyResources: InheritedAttribute<PdfDictValue> = {
                value: { kind: 'dict', entries: {} },
                source: defaultPageAttributeSource(),
            };
            const defaultMediaBox = {
                value: [0, 0, 612, 792],
                source: defaultPageAttributeSource(),
            };
            const pageResources = resources ?? emptyResources;
            const pageMediaBox = mediaBox ?? defaultMediaBox;
            const pageCropBox = cropBox ?? {value:pageMediaBox.value,
                source:{...pageMediaBox.source,defaultFrom:'MediaBox'}};
            const boxSource=(key: string): PdfPageInheritedAttributeSource=>hasPdfDictEntry(node,key) && pdfNumberArray(pdfDictValue(objects,node,key))
                ? {...source} : {...defaultPageAttributeSource(),defaultFrom:'CropBox'};
            const pageBleedBox = hasPdfDictEntry(node, 'BleedBox')
                ? pdfNumberArray(pdfDictValue(objects, node, 'BleedBox')) ?? pageCropBox.value
                : pageCropBox.value;
            const pageTrimBox = hasPdfDictEntry(node, 'TrimBox')
                ? pdfNumberArray(pdfDictValue(objects, node, 'TrimBox')) ?? pageCropBox.value
                : pageCropBox.value;
            const pageArtBox = hasPdfDictEntry(node, 'ArtBox')
                ? pdfNumberArray(pdfDictValue(objects, node, 'ArtBox')) ?? pageCropBox.value
                : pageCropBox.value;
            const unit = pdfDictValue(objects, node, 'UserUnit');
            const directUserUnit = pdfNumericValue(unit);
            if (unit !== undefined && (directUserUnit === null || directUserUnit <= 0)) {
                throw pageTreeFieldError(nodeRef,'UserUnit','PDF Page UserUnit must be a positive number');
            }
            const pageRotation = {
                value: normalizePdfRotation(rotation?.value ?? 0),
                source: rotation?.source ?? defaultPageAttributeSource(),
            };
            const inheritedPage=pageInheritance(inherited.ancestors,pageResources,pageMediaBox,pageCropBox,pageRotation);
            const inheritance={
                ...inheritedPage,
                attributes:{...inheritedPage.attributes, BleedBox:boxSource('BleedBox'),
                    TrimBox:boxSource('TrimBox'), ArtBox:boxSource('ArtBox')},
            };
            pages.push({
                pageNumber: pages.length + 1,
                pageRef: nodeRef,
                dict: node,
                resources: pageResources.value,
                mediaBox: pageMediaBox.value,
                cropBox: pageCropBox.value,
                bleedBox: pageBleedBox,
                trimBox: pageTrimBox,
                artBox: pageArtBox,
                userUnit: directUserUnit ?? 1,
                rotation: pageRotation.value,
                inheritance,
                contents: collectPageContentStreams(objects, node),
            });
            visiting.delete(key);
            return 1;
        }
        const kids = pdfDictValue(objects, node, 'Kids');
        if (node.entries.Kids === undefined || !Array.isArray(kids)) throw pageTreeFieldError(nodeRef,'Kids','PDF Pages node requires a Kids array');
        if (parentRef && !kids.length) throw pageTreeFieldError(nodeRef,'Kids','PDF non-root Pages node has no children');
        const ancestors = nodeRef ? [...inherited.ancestors, nodeRef] : inherited.ancestors;
        const includedKids: PdfRefValue[] = [];
        const omitted: { index: number; targetRef: string }[] = [];
        const repairStart = repairs?.length;
        let count = 0;
        for (const [index, kidRef] of kids.entries()) {
            if (!isPdfRef(kidRef)) throw new Error('PDF Page Tree Kids must contain indirect references');
            if (visiting.has(refKey(kidRef))) {
                if (!repairs) throw backEdge(nodeRef,node.entries.Kids,index,kidRef);
                omitted.push({ index, targetRef: refKey(kidRef).replace(' ', ':') });
                continue;
            }
            const kidDict = referencedDict(objects, kidRef);
            if (!kidDict) throw new Error('PDF Page Tree Kid reference does not resolve to a dictionary');
            count += walk(kidDict, kidRef, nodeRef, omitUndefined({ ancestors, resources, mediaBox, cropBox, rotation }), depth + 1);
            includedKids.push(kidRef);
        }
        const declaredCount = pdfNumericValue(pdfDictValue(objects, node, 'Count'));
        const affected = omitted.length > 0 || (repairs?.length ?? 0) > (repairStart ?? 0);
        if (declaredCount === null || !Number.isSafeInteger(declaredCount) || declaredCount < 0 || (declaredCount !== count && !affected)) {
            throw pageTreeFieldError(nodeRef,'Count','PDF Pages Count at object ' + key + ' does not match descendant pages'
                + ' (' + (declaredCount ?? 'missing') + ' declared, ' + count + ' found)');
        }
        if (repairs && (omitted.length || declaredCount !== count)) {
            repairs.push({
                ref: nodeRef,
                value: { kind: 'dict', entries: { ...node.entries, ...(omitted.length ? { Kids: includedKids } : {}),
                    ...(count !== declaredCount ? { Count: count } : {}) } },
                diagnostic: { objectRef: key.replace(' ', ':'), omitted, declaredCount, recoveredCount: count },
            });
        }
        visiting.delete(key);
        return count;
    };
    walk(pagesRoot, pagesRootRef, null, { ancestors: [] }, 0);
    return pages;
}

function assertAcyclicParents(objects: Map<string, PdfIndirectObject>, start: PdfRefValue | null) {
    const ancestors = new Set<string>();
    let nodeRef: PdfValue | undefined = start;
    // A valid Parent chain mirrors Kids. Follow explicit links only for a mismatched edge.
    while (isPdfRef(nodeRef)) {
        const key = refKey(nodeRef);
        if (ancestors.has(key)) throw new Error('PDF Page Tree contains a cycle in Parent references at object ' + key);
        if (ancestors.size >= PAGE_TREE_NODE_LIMIT) throw new Error('PDF Page Tree Parent chain exceeds node limit');
        ancestors.add(key);
        nodeRef = referencedDict(objects, nodeRef)?.entries.Parent;
    }
}

function referencedDict(objects: Map<string, PdfIndirectObject>, value: PdfRefValue) {
    const object = objects.get(refKey(value));
    return isPdfDict(object?.value) ? object.value : null;
}

function refKey(value: PdfRefValue) {
    return objectKey(value.objectNumber, value.generationNumber);
}

function sameRef(left: PdfValue | undefined, right: PdfRefValue) {
    return isPdfRef(left) && isPdfRef(right)
        && left.objectNumber === right.objectNumber
        && left.generationNumber === right.generationNumber;
}
