// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/document/pdfDocumentStructureHelpers.mjs
import { pdfArrayValue, pdfDictFromValue, pdfDictValue, pdfNameArray, pdfNameValue, pdfNumberArray, pdfNumericValue, resolvePdfValue, } from '../syntax/pdfValueAccessors.js';
import { isPdfRef, isPdfStream, objectKey, } from '../syntax/pdfValues.js';
import { decodePdfTextString } from '../syntax/pdfTextString.js';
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
export function pdfStructureXmlText(raw, pattern) {
    const match = raw.match(pattern);
    if (!match?.[1]) {
        return undefined;
    }
    return match[1]
        .replace(/&lt;/g, '<')
        .replace(/&gt;/g, '>')
        .replace(/&amp;/g, '&')
        .replace(/&quot;/g, '"')
        .replace(/&apos;/g, "'");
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
    return first && last ? [first, last] : undefined;
}
function collectPdfNameTreeInto(document, value, traversal, depth, visited, requireStrings) {
    if (depth > 40 || typeof value === 'undefined') {
        return;
    }
    const rawRef = isPdfRef(value) ? value : null;
    const ref = pdfStructureRefSnapshot(rawRef);
    if (ref) {
        if (visited.has(ref)) {
            return;
        }
        visited.add(ref);
    }
    const tree = pdfStructureResolvedDict(document, value);
    if (!tree) {
        return;
    }
    const names = pdfArrayValue(pdfDictValue(document.objects, tree, 'Names'));
    const kids = pdfArrayValue(pdfDictValue(document.objects, tree, 'Kids'));
    const limits = pdfStructureNameTreeLimits(pdfDictValue(document.objects, tree, 'Limits'));
    traversal.nodes.push({
        ...(ref ? { ref } : {}),
        ...(limits ? { limits } : {}),
        depth,
        entryCount: Math.floor(names.length / 2),
        kidCount: kids.length,
    });
    for (let index = 0; index + 1 < names.length; index += 2) {
        const rawName = names[index];
        const rawValue = names[index + 1];
        if (typeof rawValue === 'undefined') {
            continue;
        }
        const name = requireStrings ? (typeof rawName === 'string' ? rawName : undefined) : pdfStructureTreeKey(rawName);
        if (name) {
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
}
type PdfNameTree = {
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
