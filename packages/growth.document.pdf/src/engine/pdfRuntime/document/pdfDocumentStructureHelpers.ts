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
import { itemAt } from '@mokrew/contracts/field-values';
import type { PdfNameTreeTraversal } from '../pdfTypes.js';
import type { PdfDictValue, PdfRefValue, PdfStreamValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from './pdfDocumentModel.js';
import { pdfArrayValue, pdfDictFromValue, pdfDictValue, pdfNameArray, pdfNameValue, pdfNumberArray, resolvePdfValue, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfRef, isPdfStream, objectKey, } from '@mokrew/document/pdf/syntax/pdfValues';
import { decodePdfTextString } from '@mokrew/document/pdf/syntax/pdfTextString';
export function pdfStructureResolvedValue(document: Pick<PdfDocumentModel, 'objects'>, value: PdfValue | undefined): PdfValue | undefined {
    return resolvePdfValue(document.objects, value);
}
export function pdfStructureResolvedDict(document: Pick<PdfDocumentModel, 'objects'>, value: PdfValue | undefined): PdfDictValue | null {
    return pdfDictFromValue(pdfStructureResolvedValue(document, value));
}
export function pdfStructureStringValue(value: unknown): string | undefined {
    return typeof value === 'string' ? decodePdfTextString(value) : undefined;
}
type Reference = Pick<PdfRefValue,'objectNumber'|'generationNumber'>;
export function pdfStructureRefKey(value: Reference): string;
export function pdfStructureRefKey(value: Reference | null | undefined): string | null;
export function pdfStructureRefKey(value: Reference | null | undefined): string | null {
    return value ? objectKey(value.objectNumber, value.generationNumber).replace(' ', ':') : null;
}
type SnapshotValue = string | number | boolean | SnapshotValue[];
export function pdfStructureSnapshotValue(value: PdfValue | undefined): SnapshotValue | undefined {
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
export function pdfStructureNormalizedRect(value: PdfValue | undefined): [number, number, number, number] | undefined {
    const rect = pdfNumberArray(value);
    return rect && rect.length >= 4 ? [rect[0] ?? 0, rect[1] ?? 0, rect[2] ?? 0, rect[3] ?? 0] : undefined;
}
export function pdfStructureResolvedArray(document: Pick<PdfDocumentModel, 'objects'>, value: PdfValue | undefined): PdfValue[] {
    return pdfArrayValue(pdfStructureResolvedValue(document, value));
}
export function pdfStructureRefSnapshot(value: Pick<PdfRefValue,'objectNumber'|'generationNumber'> | null): string | undefined {
    return pdfStructureRefKey(value) ?? undefined;
}
export function pdfStructureValueType(value: PdfValue | undefined): string {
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
export function pdfStructureNameArrayOrSingle(value: PdfValue | undefined): string[] {
    const name = pdfNameValue(value);
    if (name) {
        return [name];
    }
    return pdfNameArray(value) ?? [];
}
export function pdfStructureResolvedRefId(prefix: string, value: PdfValue | undefined): string | null {
    if (isPdfRef(value)) {
        return `${prefix}:${pdfStructureRefKey(value)}`;
    }
    return null;
}
export function pdfStructureOcgRefIds(values: PdfValue[], prefix = 'ocg'): string[] {
    return values.flatMap((entry) => {
        const id = pdfStructureResolvedRefId(prefix, entry);
        return id ? [id] : [];
    });
}
export function pdfStructureFirstStreamEntry(document: Pick<PdfDocumentModel, 'objects'>, efDict: PdfDictValue | null): { key: string; stream: PdfStreamValue } | null {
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
function pdfStructureTreeKey(value: PdfValue | undefined): string | null {
    if (typeof value === 'string') {
        return value;
    }
    return pdfNameValue(value);
}
function pdfStructureNameTreeLimits(value: PdfValue | undefined): [string, string] | undefined {
    const limits = pdfArrayValue(value);
    const first = pdfStructureTreeKey(limits[0]);
    const last = pdfStructureTreeKey(limits[1]);
    return first != null && last != null ? [first, last] : undefined;
}
function collectPdfNameTreeInto(document: PdfDocumentModel, value: PdfValue | undefined, traversal: PdfNameTreeTraversal, depth: number, visited: Set<string>, requireStrings: boolean): void {
    const rawRef = isPdfRef(value) ? value : null;
    const ref = pdfStructureRefSnapshot(rawRef);
    const issue=(reason: string,detail={})=>{
        if (!traversal.diagnostics) traversal.diagnostics=[];
        if (traversal.diagnostics.length<256) traversal.diagnostics.push({code:'pdf-name-tree.'+reason,...(ref !== undefined && { ref }),depth,...detail});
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
    if (depth && traversal.entries.length>start && (!limits || limits[0]!==itemAt(traversal.entries, start).name ||
        limits[1]!==traversal.entries.at(-1)?.name)) issue('limits');
}

export function collectPdfNameTree(document: PdfDocumentModel, value: PdfValue | undefined, requireStrings = false): PdfNameTreeTraversal {
    const rootRef = isPdfRef(value) ? pdfStructureRefSnapshot(value) : undefined;
    const traversal: PdfNameTreeTraversal = {
        ...(rootRef ? { rootRef } : {}),
        nodes: [],
        entries: [],
    };
    collectPdfNameTreeInto(document, value, traversal, 0, new Set<string>(), requireStrings);
    return traversal;
}
