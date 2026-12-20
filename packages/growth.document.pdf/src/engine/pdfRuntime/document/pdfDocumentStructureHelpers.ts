// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/document/pdfDocumentStructureHelpers.mjs
import { pdfArrayValue, pdfDictFromValue, pdfDictValue, pdfNameArray, pdfNameValue, pdfNumberArray, resolvePdfValue, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfRef, isPdfStream, objectKey, } from '@mokrew/document/pdf/syntax/pdfValues';
import { decodePdfTextString } from '@mokrew/document/pdf/syntax/pdfTextString';
export function pdfStructureResolvedValue(document, value) {
    return resolvePdfValue(document.objects, value);
}
export function pdfStructureResolvedDict(document, value) {
    return pdfDictFromValue(pdfStructureResolvedValue(document, value));
}
export function pdfStructureStringValue(value) {
    return typeof value === 'string' ? decodePdfTextString(value) : undefined;
}
export function pdfStructureRefKey(value) {
    return value ? objectKey(value.objectNumber, value.generationNumber).replace(' ', ':') : null;
}
export function pdfStructureSnapshotValue(value) {
    if (Array.isArray(value)) {
        const items = value.map(pdfStructureSnapshotValue);
        return items.every((item) => typeof item !== 'undefined') ? items : undefined;
    }
    if (typeof value === 'string' || typeof value === 'number' || typeof value === 'boolean') {
        return value;
    }
    const name = pdfNameValue(value);
    return name ?? undefined;
}
export function pdfStructureNormalizedRect(value) {
    const rect = pdfNumberArray(value);
    return rect && rect.length >= 4 ? [rect[0] ?? 0, rect[1] ?? 0, rect[2] ?? 0, rect[3] ?? 0] : undefined;
}
export function pdfStructureResolvedArray(document, value) {
    return pdfArrayValue(pdfStructureResolvedValue(document, value));
}
export function pdfStructureRefSnapshot(value) {
    return pdfStructureRefKey(value) ?? undefined;
}
export function pdfStructureValueType(value) {
    if (Array.isArray(value)) {
        return 'array';
    }
    if (isPdfStream(value)) {
        return 'stream';
    }
    if (value && typeof value === 'object') {
        if ('kind' in value) {
            return value.kind;
        }
        return 'object';
    }
    if (value === null) {
        return 'null';
    }
    return typeof value;
}
export function pdfStructureNameArrayOrSingle(value) {
    const name = pdfNameValue(value);
    if (name) {
        return [name];
    }
    return pdfNameArray(value) ?? [];
}
export function pdfStructureResolvedRefId(prefix, value) {
    if (isPdfRef(value)) {
        return `${prefix}:${pdfStructureRefKey(value)}`;
    }
    return null;
}
export function pdfStructureOcgRefIds(values, prefix = 'ocg') {
    return values.flatMap((entry) => {
        const id = pdfStructureResolvedRefId(prefix, entry);
        return id ? [id] : [];
    });
}
export function pdfStructureFirstStreamEntry(document, efDict) {
    if (!efDict) {
        return null;
    }
    for (const key of ['UF', 'F', 'DOS', 'Mac', 'Unix']) {
        const stream = pdfStructureResolvedValue(document, efDict.entries[key]);
        if (isPdfStream(stream)) {
            return { key, stream };
        }
    }
    return null;
}
function pdfStructureTreeKey(value) {
    if (typeof value === 'string') {
        return value;
    }
    return pdfNameValue(value);
}
function pdfStructureNameTreeLimits(value) {
    const limits = pdfArrayValue(value);
    const first = pdfStructureTreeKey(limits[0]);
    const last = pdfStructureTreeKey(limits[1]);
    return first != null && last != null ? [first, last] : undefined;
}
function collectPdfNameTreeInto(document, value, traversal, depth, visited, requireStrings) {
    const rawRef = isPdfRef(value) ? value : null;
    const ref = pdfStructureRefSnapshot(rawRef);
    const issue=(reason,detail={})=>{
        if (!traversal.diagnostics) traversal.diagnostics=[];
        if (traversal.diagnostics.length<256) traversal.diagnostics.push({code:'pdf-name-tree.'+reason,ref,depth,...detail});
    };
    if (depth>40) return issue('depth');
    if (value===undefined && depth===0) return;
    if (ref) {
        if (visited.has(ref)) return issue('repeated-node');
        visited.add(ref);
    }
    const tree = pdfStructureResolvedDict(document, value);
    if (!tree) return issue('invalid-node');
    const start=traversal.entries.length;
    const nameList=pdfDictValue(document.objects, tree, 'Names');
    const childList=pdfDictValue(document.objects, tree, 'Kids');
    if (Array.isArray(nameList)===Array.isArray(childList)) issue('node-kind');
    const names = pdfArrayValue(nameList);
    const kids = pdfArrayValue(childList);
    if (names.length%2) issue('incomplete-pair',{index:names.length-1});
    const limits = pdfStructureNameTreeLimits(pdfDictValue(document.objects, tree, 'Limits'));
    traversal.nodes.push({
        ...(ref ? { ref } : {}),
        ...(limits ? { limits } : {}),
        depth,
        entryCount: Math.floor(names.length / 2),
        kidCount: kids.length,
    });
    for (let index = 0; index + 1 < names.length; index += 2) {
        const rawName = pdfStructureResolvedValue(document,names[index]);
        const rawValue = names[index + 1];
        if (typeof rawValue === 'undefined') {
            continue;
        }
        const name = requireStrings ? (typeof rawName === 'string' ? rawName : undefined) : pdfStructureTreeKey(rawName);
        if (typeof rawName!=='string') issue('invalid-key',{index});
        if (name != null) {
            const previous=traversal.entries.at(-1);
            if (previous && Buffer.compare(Buffer.from(previous.name,'latin1'),Buffer.from(name,'latin1'))>=0)
                issue('order',{index,previous:previous.name,name});
            traversal.entries.push({
                name,
                value: rawValue,
                ...(ref ? { sourceNodeRef: ref } : {}),
                ...(limits ? { sourceNodeLimits: limits } : {}),
                indexInNode: index / 2,
                depth,
            });
        }
    }
    for (const kid of kids) {
        collectPdfNameTreeInto(document, kid, traversal, depth + 1, visited, requireStrings);
    }
    if (depth && traversal.entries.length>start && (!limits || limits[0]!==traversal.entries[start].name ||
        limits[1]!==traversal.entries.at(-1).name)) issue('limits');
}
type PdfNameTree = {
    diagnostics?: {code:string; ref?:string; depth:number}[];
    rootRef?: string;
    nodes: { ref?: string; limits?: [string, string]; depth: number; entryCount: number; kidCount: number }[];
    entries: { name: string; value: unknown; sourceNodeRef?: string; sourceNodeLimits?: [string, string]; indexInNode: number; depth: number }[];
};

export function collectPdfNameTree(document, value, requireStrings = false): PdfNameTree {
    const rootRef = isPdfRef(value) ? pdfStructureRefSnapshot(value) : undefined;
    const traversal = {
        ...(rootRef ? { rootRef } : {}),
        nodes: [],
        entries: [],
    };
    collectPdfNameTreeInto(document, value, traversal, 0, new Set(), requireStrings);
    return traversal;
}
