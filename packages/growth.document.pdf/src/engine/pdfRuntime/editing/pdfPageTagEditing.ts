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
import type { PdfDocumentMutation } from '../pdfTypes.js';
import type { PdfDictValue, PdfRefValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { readPdfDocumentContentStreamAst, replacePdfContentStreamAstNodes } from '../document/pdfDocumentAst.js';
import { collectPdfNumberTree } from '../document/pdfCatalogResources.js';
import { pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { type PdfStreamValue, isPdfDict, isPdfRef, isPdfStream, objectKey } from '@mokrew/document/pdf/syntax/pdfValues';
import { validatePdfTextString } from './pdfEditingValidation.js';
import { samePdfRef } from './pdfSessionMutationValues.js';
import { maxPdfObjectNumber, pdfDict, pdfName, pdfRef } from '@mokrew/document/pdf/syntax/pdfObjectValues';
import { encodeFormValue } from './pdfTextAppearanceEditing.js';

type Page = ReturnType<PdfDocumentModel['getPages']>[number];
export interface ContentTag {
    pageNumber:number;
    target: { streamObjectNumber:number;streamGenerationNumber:number;operatorIndex:number;startOperatorIndex?:number };
    role:'P'|'H1'|'H2'|'H3'|'Span'|'Figure'|'Artifact';
    alternateDescription?:string;
}
const textPaintOperators = new Set(['Tj', 'TJ', "'", '"']);
const pathPaintOperators = new Set(['S','s','f','F','f*','B','B*','b','b*']);
const pathBuildOperators = new Set(['m','l','c','v','y','h','re']);
const roles = new Set(['P', 'H1', 'H2', 'H3', 'Span', 'Figure', 'Artifact']);

function selectedPainting(page: Page, model: PdfDocumentModel, target: ContentTag['target']) {
    const refValues = [target?.streamObjectNumber, target?.streamGenerationNumber, target?.operatorIndex];
    if (!refValues.every(value => Number.isSafeInteger(value) && value >= 0) || !target.streamObjectNumber) {
        throw new TypeError('PDF content tag requires an editable painting operator target');
    }
    const raw = page.dict.entries.Contents;
    const resolved = model.resolve(raw);
    const references = isList(resolved) ? resolved : [raw];
    const reference = references.find(value => isPdfRef(value) && value.objectNumber === target.streamObjectNumber
        && value.generationNumber === target.streamGenerationNumber);
    if (!isPdfRef(reference)) throw new Error('PDF content tag target is outside of the selected page');
    const allowedOwnerKeys = new Set([objectKey(page.pageRef.objectNumber,page.pageRef.generationNumber)]);
    if (isList(resolved) && isPdfRef(raw)) {
        const key = objectKey(raw.objectNumber,raw.generationNumber);
        if ((model.objectReferences.incoming.get(key) ?? []).every(owner => owner.fromKey!==null && allowedOwnerKeys.has(owner.fromKey))) allowedOwnerKeys.add(key);
    }
    const owners = model.objectReferences.incoming.get(objectKey(reference.objectNumber,reference.generationNumber)) ?? [];
    if (owners.some(owner => owner.fromKey===null || !allowedOwnerKeys.has(owner.fromKey)) || references.filter(value => samePdfRef(value,reference)).length !== 1) {
        throw new Error('PDF content tag target belongs to a shared content stream');
    }

    let depth = 0;
    let witness: { reference:PdfRefValue; stream:PdfStreamValue; ast:ReturnType<typeof readPdfDocumentContentStreamAst>; index:number; operator:string } | undefined;
    const mcids = new Set<number>();
    for (const source of references) {
        const stream = model.resolve(source);
        if (!isPdfStream(stream) || stream.dict.entries.F !== undefined) throw new Error('PDF content tagging requires local editable content streams');
        const ast = readPdfDocumentContentStreamAst(model, stream, { ...((isPdfRef(source)) && { ref: source }) });
        const properties = model.resolve(page.resources?.entries.Properties);
        for (const [index,node] of ast.nodes.entries()) {
            if (samePdfRef(source,reference) && index === target.operatorIndex) {
                if (depth !== 0) throw new Error('PDF content already belongs to a marked sequence');
                witness = { reference, stream, ast, index, operator:node.operator };
            }
            if (node.operator === 'BDC' || node.operator === 'BMC') depth += 1;
            if (node.operator === 'EMC') depth -= 1;
            if (node.operator === 'BDC' || node.operator === 'DP') {
                const value = node.operands[1];
                const propertyName = pdfNameValue(value);
                const dict = propertyName && isPdfDict(properties) ? model.resolve(properties.entries[propertyName]) : value;
                const id = isPdfDict(dict) ? dict.entries.MCID : undefined;
                if (typeof id==='number' && Number.isSafeInteger(id) && id >= 0) mcids.add(id);
            }
            if (depth < 0) throw new Error('PDF page contains an unbalanced marked sequence');
        }
    }
    if (depth || !witness) throw new Error('PDF content tags require a balanced sequence and a valid painting operator');
    return { ...witness, mcids };
}

function children(model: PdfDocumentModel, value: PdfValue | undefined) {
    if (value === undefined) return [];
    const resolved = model.resolve(value);
    return isList(resolved) ? [...resolved] : [value];
}

function attachStructureTag(model: PdfDocumentModel, page: Page, command: ContentTag, mcids: ReadonlySet<number>) {
    const result: PdfDocumentMutation['objects'][number][] = [];
    let objectNumber = maxPdfObjectNumber(model);
    const nextRef = () => pdfRef(++objectNumber);
    const put = (ref: PdfRefValue, entries: Record<string, PdfValue>) => result.push({ ref, value:pdfDict(entries) });
    const catalogRef = model.trailer.entries.Root;
    if (!isPdfRef(catalogRef)) throw new Error('PDF content tagging requires an indirect Catalog');
    const originalRoot = model.catalog.entries.StructTreeRoot;
    if (originalRoot !== undefined && !isPdfRef(originalRoot)) throw new Error('PDF content tagging requires an indirect structure root');
    const rootRef = originalRoot ?? nextRef();
    const oldRoot = originalRoot ? model.resolve(rootRef) : pdfDict({ Type:pdfName('StructTreeRoot') });
    if (!isPdfDict(oldRoot)) throw new Error('PDF content tagging requires an editable structure root');
    const root = { ...oldRoot.entries };
    const rootChildren = children(model,root.K);
    let parentRef:PdfRefValue | undefined;
    let parent:PdfDictValue['entries']={ Type:pdfName('StructElem'), S:pdfName('Document'), P:rootRef };
    for (const candidate of rootChildren) {
        if (!isPdfRef(candidate)) continue;
        const value=model.resolve(candidate);
        if (!isPdfDict(value) || pdfNameValue(value.entries.S)!=='Document') continue;
        parentRef=candidate;
        parent={...value.entries};
        break;
    }
    if (!parentRef) {
        parentRef = nextRef();
        rootChildren.push(parentRef);
        root.K = rootChildren;
    }

    const rawParents = root.ParentTree;
    const parentEntries = new Map(collectPdfNumberTree(model,rawParents).entries.map(item => [item.key,item.value]));
    const pageKey = page.dict.entries.StructParents;
    let key = typeof pageKey==="number" && Number.isSafeInteger(pageKey) && pageKey >= 0 ? pageKey : 0;
    if (key !== pageKey) {
        if (mcids.size) throw new Error('PDF page has marked content without a parent number tree key');
        const reserved = typeof root.ParentTreeNextKey==="number" && Number.isSafeInteger(root.ParentTreeNextKey) ? root.ParentTreeNextKey : 0;
        key = Math.max(reserved, ...[...parentEntries.keys()].map(value => value + 1));
        put(page.pageRef,{ ...page.dict.entries, StructParents:key });
    }
    const previous = model.resolve(parentEntries.get(key));
    if (previous !== undefined && !isList(previous)) throw new Error('PDF page parent number tree key does not identify an array');
    const parents = previous ? [...previous] : [];
    let mcid = parents.length;
    for (const existing of mcids) mcid = Math.max(mcid,existing + 1);
    if (mcid > 100_000) throw new RangeError('PDF page has too many marked content identifiers');
    const elementRef = nextRef();
    put(elementRef,{ Type:pdfName('StructElem'), S:pdfName(command.role), P:parentRef, Pg:page.pageRef, K:mcid,
        ...(command.alternateDescription ? { Alt:encodeFormValue(command.alternateDescription) } : {}) });
    parent.K = [...children(model,parent.K), elementRef];
    put(parentRef,parent);
    while (parents.length < mcid) parents.push(null);
    parents.push(elementRef);
    parentEntries.set(key,parents);
    const treeRef = nextRef();
    const oldTree = model.resolve(rawParents);
    const tree: PdfDictValue['entries'] = { ...(isPdfDict(oldTree) ? oldTree.entries : {}),
        Nums:[...parentEntries].sort(([left],[right]) => left - right).flat() };
    delete tree.Kids;
    delete tree.Limits;
    put(treeRef,tree);
    root.ParentTree = treeRef;
    root.ParentTreeNextKey = Math.max(typeof root.ParentTreeNextKey==='number' && Number.isSafeInteger(root.ParentTreeNextKey) ? root.ParentTreeNextKey : 0, key + 1);
    put(rootRef,root);

    const mark = model.resolve(model.catalog.entries.MarkInfo);
    const oldMarkInfo = isPdfDict(mark) ? mark : undefined;
    if (!originalRoot || oldMarkInfo?.entries?.Marked !== true) {
        put(catalogRef,{ ...model.catalog.entries, StructTreeRoot:rootRef, MarkInfo:pdfDict({ ...oldMarkInfo?.entries, Marked:true }) });
    }
    return { objects:result, mcid };
}

export function planPdfContentTag(model: PdfDocumentModel, command: ContentTag) {
    if (!roles.has(command.role)) throw new RangeError('PDF content tag has an unsupported role');
    const page = model.getPages().find(page => page.pageNumber === command.pageNumber);
    if (!page || !isPdfRef(page.pageRef)) throw new RangeError('PDF content tag requires an indirect page');
    if (command.alternateDescription !== undefined) {
        validatePdfTextString(command.alternateDescription);
        if (command.alternateDescription.length > 4_096) throw new RangeError('PDF alternate description exceeds 4096 characters');
    }
    const { reference, ast, index, operator, mcids } = selectedPainting(page,model,command.target);
    const path=pathPaintOperators.has(operator);
    const graphic=operator==='Do' || path;
    if (graphic ? !['Figure','Artifact'].includes(command.role) : command.role==='Figure' || !textPaintOperators.has(operator)) {
        throw new Error('PDF content tag does not match the selected painting operator');
    }
    const start=path ? command.target.startOperatorIndex : index;
    if (start===undefined || path && (!Number.isSafeInteger(start) || start<0 || start>=index || !['m','re'].includes(ast.nodes[start]?.operator ?? '')
        || pathBuildOperators.has(ast.nodes[start-1]?.operator ?? '')
        || !ast.nodes.slice(start,index).every(node=>pathBuildOperators.has(node.operator)))) {
        throw new Error('PDF path tag requires a contiguous, editable path construction and paint operation');
    }
    const tag = command.role === 'Artifact' ? undefined : attachStructureTag(model,page,command,mcids);
    const operands = [pdfName(command.role), pdfDict(tag ? { MCID:tag.mcid } : { Type:pdfName('Layout') })];
    const nodes:Parameters<typeof replacePdfContentStreamAstNodes>[1][number][] = [...ast.nodes];
    nodes.splice(index+1,0,{operator:'EMC',operands:[]});
    nodes.splice(start,0,{operator:'BDC',operands});
    return { objects:tag?.objects ?? [], contentStreams:[{ ref:reference, ast:replacePdfContentStreamAstNodes(ast,nodes) }] };
}
