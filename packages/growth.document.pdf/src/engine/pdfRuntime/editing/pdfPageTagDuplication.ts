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
import { isList } from '@mokrew/contracts/field-values';
import type { PdfDictValue, PdfPageModel, PdfRefValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { collectPdfNumberTree } from '../document/pdfCatalogResources.js';
import { pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfDict, isPdfRef } from '@mokrew/document/pdf/syntax/pdfValues';
import { samePdfRef } from './pdfSessionMutationValues.js';
import { pdfDict } from '@mokrew/document/pdf/syntax/pdfObjectValues';

const refId = (value: PdfRefValue) => value.objectNumber + ':' + value.generationNumber;

function kidList(model: PdfDocumentModel, value: PdfValue | undefined) {
    const resolved = model.resolve(value);
    return isList(resolved) ? resolved : value === undefined ? [] : [value];
}

function unsafeTagReferences(dictionary: PdfDictValue) {
    return ['ID','Ref','AF'].some(key => dictionary.entries[key] !== undefined);
}

export function planPdfTaggedPageDuplication(model: PdfDocumentModel,page: PdfPageModel) {
    const key = model.resolve(page.dict.entries.StructParents);
    if (key === undefined) return undefined;
    const rootRef = model.catalog.entries.StructTreeRoot;
    const root = model.resolve(rootRef);
    if (typeof key!=="number" || !Number.isSafeInteger(key) || key < 0 || !isPdfRef(rootRef) || !isPdfDict(root)) {
        throw new Error('PDF tagged page duplication requires a valid structure root and StructParents key');
    }
    const parentTree = collectPdfNumberTree(model,root.entries.ParentTree);
    const parents = model.resolve(parentTree.entries.find(entry => entry.key === key)?.value);
    if (!isList(parents)) throw new Error('PDF tagged page has no ParentTree mapping to duplicate');
    const elements = new Map<string,{ref:PdfRefValue;dict:PdfDictValue}>();
    const leaves = new Map<string,Set<number>>();
    const branches = new Map<string,{ref:PdfRefValue;parent:PdfRefValue}>();
    const knownRoots = kidList(model,root.entries.K);
    for (const [mcid, ref] of parents.entries()) {
        if (ref === null) continue;
        const element = model.resolve(ref);
        if (!isPdfRef(ref) || !isPdfDict(element) || unsafeTagReferences(element)) {
            throw new Error('PDF tagged page has content owners with shared semantic identifiers');
        }
        const reference = refId(ref);
        const markedIds = leaves.get(reference) ?? new Set<number>();
        markedIds.add(mcid);
        leaves.set(reference,markedIds);
        const seen = new Set<string>();
        let cursor = ref;
        let child: PdfRefValue | undefined;
        while (isPdfRef(cursor) && !samePdfRef(cursor,rootRef)) {
            const id = refId(cursor);
            if (seen.has(id)) throw new Error('PDF structure tag ancestry is circular');
            seen.add(id);
            const dict = model.resolve(cursor);
            if (!isPdfDict(dict)) throw new Error('PDF structure tag ancestry has a missing element');
            const parent = dict.entries.P;
            if (samePdfRef(parent,rootRef) && pdfNameValue(dict.entries.S) === 'Document' && child) {
                if (!knownRoots.some(value => samePdfRef(value,cursor))) throw new Error('PDF structure document is unreachable');
                branches.set(refId(child),{ ref:child, parent:cursor });
                break;
            }
            if (unsafeTagReferences(dict)) throw new Error('PDF structure hierarchy has semantic references that require repair before page duplication');
            elements.set(id,{ ref:cursor, dict });
            if (samePdfRef(parent,rootRef)) {
                if (!knownRoots.some(value => samePdfRef(value,cursor))) throw new Error('PDF structure element is unreachable');
                branches.set(id,{ ref:cursor, parent:rootRef });
                break;
            }
            if (!isPdfRef(parent)) throw new Error('PDF structure hierarchy has no reachable parent');
            const owner = model.resolve(parent);
            if (!isPdfDict(owner) || !kidList(model,owner.entries.K).some(value => samePdfRef(value,cursor))) throw new Error('PDF structure tag is absent from its declared parent');
            child = cursor;
            cursor = parent;
        }
    }
    for (const [id, mcids] of leaves) {
        const source = elements.get(id);
        if (!source) throw new Error('PDF page marked content is attached directly to the structure root');
        const found = new Set<number>();
        for (const kid of kidList(model,source.dict.entries.K)) {
            const item = model.resolve(kid);
            const mcr = isPdfDict(item) && pdfNameValue(item.entries.Type)==='MCR' ? item.entries : undefined;
            if (mcr?.Stm !== undefined) {
                throw new Error('PDF tagged page duplication requires marked content in page content streams');
            }
            const number = typeof item==='number' && Number.isSafeInteger(item) ? item : mcr?.MCID;
            const ownsPage = samePdfRef(mcr?.Pg ?? source.dict.entries.Pg,page.pageRef);
            if (ownsPage && typeof number==="number" && mcids.has(number)) found.add(number);
        }
        if (found.size !== mcids.size) throw new Error('PDF ParentTree entries cannot be matched to marked content on the source page');
    }
    return { rootRef, root, parentTree, branches:[...branches.values()], parents, elements, leaves };
}

export function cloneTaggedPageAssociations({ model, sourcePage, pageRef, addObject, nextRef }: import("./pdfCatalogWriter.js").ObjectWriter & {sourcePage:PdfPageModel;pageRef:PdfRefValue}) {
    const plan = planPdfTaggedPageDuplication(model,sourcePage);
    if (!plan) return undefined;
    const { rootRef,root,parentTree,branches,parents,elements,leaves } = plan;
    const cloned = new Map([...elements.keys()].map(key => [key,nextRef()]));
    const cloneFor=(id:string)=>{
        const entry=cloned.get(id);
        if (!entry) throw new Error('PDF structure clone is missing');
        return entry;
    };
    const rootPatch={ ...root.entries };
    const updates = new Map([[refId(rootRef),{ref:rootRef, entries:rootPatch}]]);
    for (const { ref,parent } of branches) {
        const key = refId(parent);
        let owner=updates.get(key);
        if (!owner) {
            const parentDict=model.resolve(parent);
            if (!isPdfDict(parentDict)) throw new Error('PDF structure parent is missing');
            owner={ref:parent,entries:{...parentDict.entries}};
        }
        owner.entries.K = kidList(model,owner.entries.K).flatMap(child =>
            samePdfRef(child,ref) ? [child,cloneFor(refId(ref))] : [child]);
        updates.set(key,owner);
    }
    for (const [id,{ dict }] of elements) {
        const entries = { ...dict.entries };
        if (isPdfRef(entries.P)) entries.P = cloned.get(refId(entries.P)) ?? entries.P;
        entries.Pg = pageRef;
        const marked = leaves.get(id);
        entries.K = kidList(model,entries.K).flatMap<PdfValue>(kid => {
            const node = isPdfRef(kid) ? cloned.get(refId(kid)) : undefined;
            if (node) return [node];
            const item = model.resolve(kid);
            if (typeof item === 'number' && marked?.has(item)) return [item];
            if (isPdfDict(item) && pdfNameValue(item.entries.Type) === 'MCR' && typeof item.entries.MCID==='number' && marked?.has(item.entries.MCID)
                && samePdfRef(item.entries.Pg ?? dict.entries.Pg,sourcePage.pageRef)) {
                return [pdfDict({ ...item.entries, Pg:pageRef })];
            }
            return [];
        });
        addObject(cloneFor(id),pdfDict(entries));
    }
    const oldNext = model.resolve(root.entries.ParentTreeNextKey);
    let index = typeof oldNext==='number' && Number.isSafeInteger(oldNext) ? Math.max(0,oldNext) : 0;
    for (const item of parentTree.entries) index = Math.max(index,item.key + 1);
    const entries = new Map(parentTree.entries.map(item => [item.key,item.value]));
    entries.set(index,parents.map(ref => isPdfRef(ref) ? cloned.get(refId(ref)) ?? null : null));
    const treeRef = nextRef();
    const oldTree = model.resolve(root.entries.ParentTree);
    const tree: PdfDictValue['entries'] = { ...(isPdfDict(oldTree) ? oldTree.entries : {}), Nums:[...entries].sort(([left],[right]) => left - right).flat() };
    delete tree.Kids;
    delete tree.Limits;
    addObject(treeRef,pdfDict(tree));
    rootPatch.ParentTree = treeRef;
    rootPatch.ParentTreeNextKey = index + 1;
    for (const { ref,entries } of updates.values()) addObject(ref,pdfDict(entries));
    return index;
}
