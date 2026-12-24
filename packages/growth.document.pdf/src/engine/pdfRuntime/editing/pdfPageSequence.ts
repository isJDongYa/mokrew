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
import { optionalField, isList } from '@mokrew/contracts/field-values';
import type { PdfObjectReference, PdfOutlineItemSnapshot, PdfPageModel } from '../pdfTypes.js';
import type { PdfRefValue, PdfValue, PdfDictValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { isPdfDict, isPdfName, isPdfRef, objectKey } from '@mokrew/document/pdf/syntax/pdfValues';
import { isTagPageEdge } from './pdfPageStructureProjection.js';
import { pdfStructureRefKey } from '../document/pdfDocumentStructureHelpers.js';
import { extractPdfNamedDestinations } from '../document/pdfDestinationStructure.js';
import { extractPdfOutline } from '../document/pdfOutlineStructure.js';
import { extractPdfPageAnnotations } from '../document/pdfAnnotationStructure.js';
import { effectivePdfVersion } from '@mokrew/document/pdf/document/pdfVersion';
import { readPdfLegacyPresentationHidden, extractPdfOpenDestination } from '../document/pdfPresentationStructure.js';

const PAGE_TREE_DEPTH_LIMIT = 256;
const PAGE_TREE_NODE_LIMIT = 100_000;
const INHERITABLE_PAGE_ENTRIES = Object.freeze(['Resources', 'MediaBox', 'CropBox', 'Rotate'] as const);

export function validateCurrentPageNumber(pageNumber: number | undefined, pageCount: number): asserts pageNumber is number {
    if (pageNumber === undefined || !Number.isSafeInteger(pageNumber) || pageNumber < 1 || pageNumber > pageCount) {
        throw new RangeError(`PDF page is outside the document: ${pageNumber}`);
    }
}

export function validatePagePosition(position: number, maximum: number, operation: string) {
    if (!Number.isSafeInteger(position) || position < 1 || position > maximum) {
        throw new RangeError(`PDF page ${operation} position must be between 1 and ${maximum}: ${position}`);
    }
}

export function effectiveVirtualPages(originalPages: PdfPageModel[], commands: readonly import('../pdfTypes.js').Pdf2DocumentEditCommand[]) {
    const pages: ((PdfPageModel & {duplicated?: boolean}) | {blank: true; pageRef?: undefined; duplicated?: boolean})[] = originalPages.map((page) => ({ ...page }));
    for (const command of commands) {
        if (command.kind === 'pdf.insertBlankPage') pages.splice(command.position - 1, 0, { blank: true });
        else if (command.kind === 'pdf.duplicatePage') {
            const source = pages[command.pageNumber - 1];
            if (!source) throw new RangeError('Invalid PDF page to duplicate');
            pages.splice(command.position - 1, 0, { ...source, duplicated: true });
        }
        else if (command.kind === 'pdf.deletePage') pages.splice(command.pageNumber - 1, 1);
        else if (command.kind === 'pdf.movePage') {
            const [page] = pages.splice(command.pageNumber - 1, 1);
            if (!page) throw new RangeError('Invalid PDF page to move');
            pages.splice(command.position - 1, 0, page);
        }
        else if (command.kind === 'pdf.keepPages') {
            const current = [...pages];
            pages.splice(0, pages.length, ...command.pageNumbers.map(pageNumber => {
                const page = current[pageNumber - 1];
                if (!page) throw new RangeError('Invalid PDF page selection');
                return page;
            }));
        }
    }
    return pages;
}

export function validatePdfPageSelection(pageNumbers: number[], pageCount: number) {
    if (!isList(pageNumbers) || pageNumbers.length === 0) {
        throw new RangeError('PDF page selection must not be empty');
    }
    if (pageNumbers.length > pageCount) {
        throw new RangeError('PDF page selection cannot contain more pages than the document');
    }
    const seen = new Set<number>();
    for (const pageNumber of pageNumbers) {
        validateCurrentPageNumber(pageNumber, pageCount);
        if (seen.has(pageNumber)) {
            throw new RangeError(`PDF page selection contains a duplicate page number: ${pageNumber}`);
        }
        seen.add(pageNumber);
    }
}

export function pdfPageObjectKey(page: PdfPageModel) {
    if (!page?.pageRef) throw new Error('PDF page does not have an editable indirect object');
    return objectKey(page.pageRef.objectNumber, page.pageRef.generationNumber);
}

export type EditablePage = import('@mokrew/document/pdf/syntax/pdfValues').ParsedPdfPage & {
    created?:boolean;
    resourceOverride?:PdfDictValue;
};
type Branch = {ref:PdfRefValue; value:PdfDictValue; kidsRef?:PdfRefValue};
type PageTree = ReturnType<typeof editablePageTreeContext>;

export function editablePageTreeContext(model: PdfDocumentModel, pages: readonly PdfPageModel[]) {
    const rootRef = model.catalog.entries.Pages;
    if (!isPdfRef(rootRef)) throw new Error('PDF page management requires an indirect Pages root');
    const nodes = new Map<string,Branch>();
    const indirectKids = new Map<string,string>();
    const parentByPageKey = new Map<string,PdfRefValue>();
    const orderedPageKeys: string[] = [];
    const visiting = new Set<string>();
    const visited = new Set<string>();
    let visitedCount = 0;

    const walk = (nodeRef: PdfValue, parentRef: PdfRefValue | null, depth: number) => {
        if (!isPdfRef(nodeRef)) throw new Error('PDF Page Tree Kids must contain indirect Page or Pages references');
        if (depth > PAGE_TREE_DEPTH_LIMIT) throw new Error(`PDF Page Tree exceeds depth limit ${PAGE_TREE_DEPTH_LIMIT}`);
        const key = refKey(nodeRef);
        if (visiting.has(key)) throw new Error('PDF Page Tree contains a cycle');
        if (visited.has(key)) throw new Error('PDF Page Tree contains a duplicate Page or Pages reference');
        visiting.add(key);
        visited.add(key);
        visitedCount += 1;
        if (visitedCount > PAGE_TREE_NODE_LIMIT) throw new Error(`PDF Page Tree exceeds node limit ${PAGE_TREE_NODE_LIMIT}`);
        const object = model.objects.get(key);
        if (!isPdfDict(object?.value)) throw new Error(`PDF Page Tree object is not an editable dictionary: ${key}`);
        const value = object.value;
        const type = isPdfName(value.entries.Type) ? value.entries.Type.value : undefined;
        if (parentRef && !sameRef(value.entries.Parent, parentRef)) {
            throw new Error(`PDF Page Tree Parent does not match its containing Kids array: ${key}`);
        }
        if (type === 'Page') {
            if (!parentRef) throw new Error('PDF Page Tree root cannot be a Page');
            parentByPageKey.set(key, parentRef);
            orderedPageKeys.push(key);
            visiting.delete(key);
            return 1;
        }
        if (type !== 'Pages') throw new Error(`PDF Page Tree node has unsupported Type: ${type ?? 'missing'}`);
        const kidsRef=isPdfRef(value.entries.Kids) ? value.entries.Kids : undefined;
        const kids=kidsRef ? model.objects.get(refKey(kidsRef))?.value : value.entries.Kids;
        if (!isList(kids)) throw new Error(`PDF Pages node requires a Kids array: ${key}`);
        if (kidsRef) {
            const owners=model.objectReferences.incoming.get(refKey(kidsRef)) ?? [];
            const [owner]=owners;
            if (owners.length!==1 || !owner || owner.fromKey!==key || owner.path.join('/')!=='Kids') {
                throw new Error('Cannot change a PDF Kids array shared outside its parent: '+key);
            }
            indirectKids.set(refKey(kidsRef),key);
        }
        nodes.set(key, { ref: nodeRef, value, ...(kidsRef !== undefined && { kidsRef }) });
        let count = 0;
        for (const kid of kids) count += walk(kid, nodeRef, depth + 1);
        const declared=model.resolve(value.entries.Count);
        if (!Number.isSafeInteger(declared) || declared !== count) {
            throw new Error(`PDF Pages Count does not match descendant pages: ${key}`);
        }
        visiting.delete(key);
        return count;
    };

    const count = walk(rootRef, null, 0);
    const expectedPageKeys = pages.map(pdfPageObjectKey);
    if (count !== pages.length || orderedPageKeys.some((key, index) => key !== expectedPageKeys[index])) {
        throw new Error('PDF Page Tree order does not match the parsed page sequence');
    }
    const root = nodes.get(refKey(rootRef))?.value;
    if (!root) throw new Error('PDF Page Tree root is missing');
    if (model.resolve(root.entries.Parent) != null) {
        throw new Error('PDF Page Tree root must not have a Parent');
    }
    assertPageTreeNodesHaveNoExternalReferences(model, rootRef, nodes, new Set([...nodes.keys(), ...orderedPageKeys]),indirectKids);
    return { rootRef, root, nodes, parentByPageKey };
}

export function materializePdfPageTreeLeafEntries(model: PdfDocumentModel, page: PdfPageModel, parentRef: PdfRefValue | undefined) {
    if (!isPdfDict(page?.dict)) throw new Error('PDF page does not have an editable dictionary');
    const entries: PdfDictValue['entries'] = { ...page.dict.entries };
    if (parentRef) entries.Parent=parentRef;
    else delete entries.Parent;
    for (const key of INHERITABLE_PAGE_ENTRIES) {
        if (model.resolve(entries[key]) != null) continue;
        const sourceRef = page.inheritance?.attributes?.[key]?.objectRef;
        const source = isPdfRef(sourceRef) ? model.objects.get(refKey(sourceRef))?.value : undefined;
        if (isPdfDict(source) && source.entries[key] !== undefined) entries[key] = source.entries[key];
        else entries[key] = effectivePageEntry(page, key);
    }
    if (entries.Hid === undefined) {
        const hidden=readPdfLegacyPresentationHidden(model,page.dict,page.inheritance?.ancestors ?? [],effectivePdfVersion(model) ?? '');
        if (hidden!==undefined) entries.Hid=hidden;
    }
    return entries;
}

// A permutation within a sibling group changes the page references in
// Kids, but no page parent, inherited property or descendant count.
export function pdfSiblingPageOrder(model: PdfDocumentModel,tree: PageTree,original: readonly PdfPageModel[],ordered: readonly EditablePage[]) {
    if (original.length !== ordered.length) return undefined;
    const replacements = new Map<string,PdfRefValue>();
    const parents = new Set<string>();
    for (const [index,page] of original.entries()) {
        const next = ordered[index];
        if (!next) return undefined;
        if (sameRef(page.pageRef,next.pageRef)) continue;
        const key = pdfPageObjectKey(page);
        const parent = tree.parentByPageKey.get(key);
        if (!parent || !sameRef(parent,tree.parentByPageKey.get(pdfPageObjectKey(next)))) return undefined;
        replacements.set(key,next.pageRef);
        parents.add(refKey(parent));
    }
    const changes: Array<import('@mokrew/document/pdf/syntax/pdfValues').PdfDocumentMutation['objects'][number]> = [];
    for (const key of parents) {
        const node = tree.nodes.get(key);
        const values = node && model.resolve(node.value.entries.Kids);
        if (!node || !isList(values) || !values.every(isPdfRef)) return undefined;
        const kids = values.map(ref=>replacements.get(refKey(ref)) ?? ref);
        changes.push(node.kidsRef ? {ref:node.kidsRef,value:kids}
            : {ref:node.ref,value:{kind:'dict' as const,entries:{...node.value.entries,Kids:kids}}});
    }
    return changes;
}

// Report both the owning indirect objects and navigation through an alias.
// Page ordinals are only presentation. Match the generation-qualified reference.
export function describePageReferences(model: PdfDocumentModel, page: PdfPageModel, incoming: readonly PdfObjectReference[]=[]) {
    const target=pdfStructureRefKey(page.pageRef);
    if (!target) throw new Error('PDF page does not have an editable indirect object');
    const matches=(item?: { pageRef?: string; structureDestination?: { pageRef?: string } | undefined })=>item?.pageRef===target || item?.structureDestination?.pageRef===target;
    const references: { kind:string; id?:string; source?:number; label:string }[]=[];
    const named=extractPdfNamedDestinations(model);
    for (const entry of named) if(matches(entry))
        references.push({kind:'named',id:entry.id,label:'命名目标 '+entry.name});
    if (matches(extractPdfOpenDestination(model,named))) references.push({kind:'open',label:'打开视图'});
    const walk=(items: PdfOutlineItemSnapshot[])=>{
        for(const item of items) {
            if (matches(item)) references.push({kind:'outline',...optionalField('id', item.id),label:'书签 '+item.title});
            if (item.items?.length) walk(item.items);
        }
    };
    walk(extractPdfOutline(model,named));
    for (const [source,annotations] of extractPdfPageAnnotations(model,named)) {
        for(const item of annotations) {
            if(matches(item.destination) || matches(item.action?.destination)) {
                references.push({kind:'link',id:item.id,source,label:'第 '+source+' 页链接 '+item.ref});
            }
        }
    }
    for(const edge of incoming) {
        const path=(edge.fromKey??'trailer')+'/'+edge.path.join('/');
        references.push({kind:'object',id:path,label:'对象 '+path});
    }
    return references;
}

// An incremental update can replace an indirect outline action with a new
// destination. The old action still appears in xref but no longer owns a page.
// Follow incoming edges through shared objects and cycles to any trailer entry.
function hasLiveSource(model: PdfDocumentModel, key: string | null, detaching: string | undefined = undefined) {
    if (key == null || !isPdfRef(model.trailer.entries.Root)) return true;
    const sources = new Set([key]);
    for (const source of sources) {
        // A page owns its annotations, whose /P points back to that same
        // page. Only owners reachable without that page survive detachment.
        if(source===detaching)continue;
        for (const {fromKey} of model.objectReferences.incoming.get(source) ?? []) {
            if (fromKey == null) return true;
            sources.add(fromKey);
        }
    }
    return false;
}

export function assertPageCanBeDetached(model: PdfDocumentModel, pageTree: PageTree, page: PdfPageModel & {created?:boolean}) {
    if (page.blank || page.created) return;
    const key = pdfPageObjectKey(page);
    const parentRef = pageTree.parentByPageKey.get(key);
    const parentKey = parentRef ? refKey(parentRef) : undefined;
    const arrayRef=parentKey ? pageTree.nodes.get(parentKey)?.kidsRef : undefined;
    const owner=arrayRef ? refKey(arrayRef) : parentKey;
    const externalReferences = (model.objectReferences.incoming.get(key) ?? []).filter(edge=>edge.fromKey!==owner &&
        !(model.catalog.entries.StructTreeRoot && isTagPageEdge(model,edge)) && hasLiveSource(model,edge.fromKey,key));
    if (externalReferences.length > 0) {
        const references=describePageReferences(model,page,externalReferences);
        const shown=references.slice(0,12).map(item=>item.label.replace(/[\x00-\x1f]/gu,' ').slice(0,100)).join('，');
        const more=references.length>12?'，另有 '+(references.length-12)+' 项':'';
        throw Object.assign(new Error('页面仍被引用，已保留原页。'+shown+more+
            ' (PDF page deletion is blocked because the page has references outside its Page Tree parent)'),
            {code:'PDF_PAGE_REFERENCED',pageRef:key,references});
    }
}

function assertPageTreeNodesHaveNoExternalReferences(model: PdfDocumentModel, rootRef: PdfRefValue, nodes: ReadonlyMap<string,Branch>, treeKeys: Set<string>, indirectKids: ReadonlyMap<string,string>) {
    const catalogRef = model.trailer.entries.Root;
    const catalogKey = isPdfRef(catalogRef) ? refKey(catalogRef) : undefined;
    const rootKey = refKey(rootRef);
    for (const [key] of nodes) {
        const external = (model.objectReferences.incoming.get(key) ?? [])
            .filter(({ fromKey, path }) => {
                if (fromKey === catalogKey) return key !== rootKey || path.length !== 1 || path[0] !== 'Pages';
                if (fromKey===null) return true;
                if (indirectKids.has(fromKey)) return path.length!==1;
                if (!treeKeys.has(fromKey)) return hasLiveSource(model,fromKey);
                if (path.length === 1 && path[0] === 'Parent') return false;
                return !nodes.has(fromKey) || path.length !== 2 || path[0] !== 'Kids';
            });
        if (external.length > 0) {
            throw new Error(`PDF Page Tree canonicalization is blocked because a Pages node has external references: ${key}`);
        }
    }
}

function effectivePageEntry(page: PdfPageModel, key: string) {
    if (key === 'Resources') return page.resources ?? { kind: 'dict' as const, entries: {} };
    if (key === 'MediaBox') return [...(page.mediaBox ?? [0, 0, 612, 792])];
    if (key === 'CropBox') return [...(page.cropBox ?? page.mediaBox ?? [0, 0, 612, 792])];
    return Number.isFinite(page.rotation) ? page.rotation : 0;
}

function refKey(value: PdfRefValue): string {
    return objectKey(value.objectNumber, value.generationNumber);
}

function sameRef(left: PdfValue | undefined, right: PdfRefValue | undefined) {
    return isPdfRef(left) && isPdfRef(right)
        && left.objectNumber === right.objectNumber
        && left.generationNumber === right.generationNumber;
}
