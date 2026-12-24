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
import type { PdfCMapSnapshot, PdfCidSystemInfoSnapshot, PdfCidToGidMapSnapshot } from '../../pdfTypes.js';
import type { PdfDictValue, PdfIndirectObject, PdfRefValue, PdfStreamValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from '../pdfDocumentModel.js';
import { decodePdfEmbeddedStreamData } from '../../filters/pdfEmbeddedStreamData.js';
import { pdfArrayValue, pdfDictFromValue, pdfDictValue, pdfNameValue, pdfNumericValue, pdfNumberArray, resolvePdfValue, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { parsePdfCidCmap } from '../../font/pdfCidCmap.js';
import { isPdfName, isPdfStream, objectKey, } from '@mokrew/document/pdf/syntax/pdfValues';
export function resolvedValue(document: PdfDocumentModel, value: PdfValue | undefined): PdfValue | undefined {
    return resolvePdfValue(document.objects, value);
}
export function resolvedDict(document: PdfDocumentModel, value: PdfValue | undefined): PdfDictValue | null {
    return pdfDictFromValue(resolvedValue(document, value));
}
export function refKey(value: PdfRefValue | null): string | null {
    return value ? objectKey(value.objectNumber, value.generationNumber).replace(' ', ':') : null;
}
export function fontId(resourceName: string, ref: PdfRefValue | null, pageNumber: number): string {
    return ref ? `font:${refKey(ref)}:${resourceName}` : `font:page-${pageNumber}:${resourceName}`;
}
export function writingModeFromCMapName(name: string | undefined): 0 | 1 {
    return name?.endsWith('-V') ? 1 : 0;
}
export function decodeCMapStream(stream: PdfStreamValue,objects: Map<string, PdfIndirectObject>): string {
    return decodePdfEmbeddedStreamData(objects,stream).toString('latin1');
}
export function countHexSources(text: string): { count: number; maxCodeBytes: number } {
    let count = 0;
    let maxCodeBytes = 1;
    for (const match of text.matchAll(/<([0-9A-Fa-f\s]+)>/g)) {
        const source = (match[1] ?? '').replace(/\s+/g, '');
        if (!source) {
            continue;
        }
        count += 1;
        maxCodeBytes = Math.max(maxCodeBytes, Math.ceil(source.length / 2));
    }
    return { count, maxCodeBytes };
}
export function parseStreamCMap(stream: PdfStreamValue,objects: Map<string, PdfIndirectObject>): PdfCMapSnapshot {
    const text = decodeCMapStream(stream,objects);
    const name = text.match(/\/CMapName\s+\/([^\s]+)\s+def/)?.[1];
    const ordinary=parsePdfCidCmap(objects,stream);
    const writingMode=ordinary?.writingMode ?? (text.match(/\/WMode\s+([01])\s+def/)?.[1]==='1' ? 1 : writingModeFromCMapName(name));
    let bfCharCount = 0;
    let bfRangeCount = 0;
    let maxCodeBytes = Math.max(1,...(ordinary?.spaces.map((range)=>range.bytes) ?? []));
    for (const block of text.matchAll(/beginbfchar([\s\S]*?)endbfchar/g)) {
        const counted = countHexSources(block[1] ?? '');
        bfCharCount += Math.floor(counted.count / 2);
        maxCodeBytes = Math.max(maxCodeBytes, counted.maxCodeBytes);
    }
    for (const block of text.matchAll(/beginbfrange([\s\S]*?)endbfrange/g)) {
        const rangeText = block[1] ?? '';
        const rangeLines = Array.from(rangeText.matchAll(/<([0-9A-Fa-f\s]+)>\s*<([0-9A-Fa-f\s]+)>\s*(?:<([0-9A-Fa-f\s]+)>|\[[\s\S]*?\])/g));
        bfRangeCount += rangeLines.length;
        for (const line of rangeLines) {
            const source = (line[1] ?? '').replace(/\s+/g, '');
            maxCodeBytes = Math.max(maxCodeBytes, Math.ceil(source.length / 2));
        }
    }
    const snapshot: PdfCMapSnapshot = {
        kind: 'stream' as const,
        writingMode,
        bfCharCount,
        bfRangeCount,
        maxCodeBytes,
        ...(ordinary?.spaces.length ? { codeSpaceRanges:ordinary.spaces } : {}),
    };
    if (name) {
        snapshot.name = name;
    }
    return snapshot;
}
export function parseCMapValue(document: PdfDocumentModel, value: PdfValue | undefined): PdfCMapSnapshot | undefined {
    const resolved = resolvedValue(document, value);
    const name = pdfNameValue(resolved);
    if (name) {
        return {
            kind: 'predefined',
            name,
            writingMode: writingModeFromCMapName(name),
        };
    }
    if (isPdfStream(resolved)) {
        return parseStreamCMap(resolved,document.objects);
    }
    return undefined;
}
export function countCidWidths(value: PdfValue | undefined): number {
    const entries = pdfArrayValue(value);
    let count = 0;
    for (let index = 0; index < entries.length;) {
        const first = entries[index];
        index += 1;
        if (typeof first !== 'number' || !Number.isFinite(first)) {
            continue;
        }
        const next = entries[index];
        if (Array.isArray(next)) {
            count += next.filter((entry) => typeof entry === 'number' && Number.isFinite(entry)).length;
            index += 1;
            continue;
        }
        if (typeof next === 'number' && Number.isFinite(next)) {
            const last = next;
            const width = entries[index + 1];
            index += 2;
            if (typeof width === 'number' && Number.isFinite(width) && last >= first) {
                count += last - first + 1;
            }
            continue;
        }
    }
    return count;
}
export function countCidVerticalWidths(value: PdfValue | undefined): number {
    const entries = pdfArrayValue(value);
    let count = 0;
    for (let index = 0; index < entries.length;) {
        const first = entries[index];
        index += 1;
        if (typeof first !== 'number' || !Number.isFinite(first)) {
            continue;
        }
        const next = entries[index];
        if (Array.isArray(next)) {
            count += Math.floor(next.filter((entry) => typeof entry === 'number' && Number.isFinite(entry)).length / 3);
            index += 1;
            continue;
        }
        if (typeof next === 'number' && Number.isFinite(next)) {
            const last = next;
            const metrics = entries.slice(index + 1, index + 4);
            index += 4;
            if (last >= first && metrics.length === 3 && metrics.every((entry) => typeof entry === 'number' && Number.isFinite(entry))) {
                count += last - first + 1;
            }
            continue;
        }
    }
    return count;
}
export function parseVerticalDefaultWidth(value: PdfValue | undefined): [number, number] | undefined {
    const widths = pdfNumberArray(value);
    return widths && widths.length >= 2 ? [widths[0] ?? 0, widths[1] ?? 0] : undefined;
}
export function parseCidSystemInfo(document: PdfDocumentModel, descendant: PdfDictValue | null): PdfCidSystemInfoSnapshot | undefined {
    const dict = pdfDictFromValue(pdfDictValue(document.objects, descendant, 'CIDSystemInfo'));
    if (!dict) {
        return undefined;
    }
    const snapshot: PdfCidSystemInfoSnapshot = {};
    const registry = typeof dict.entries.Registry === 'string' ? dict.entries.Registry : undefined;
    const ordering = typeof dict.entries.Ordering === 'string' ? dict.entries.Ordering : undefined;
    const supplement = pdfNumericValue(dict.entries.Supplement);
    if (registry) {
        snapshot.registry = registry;
    }
    if (ordering) {
        snapshot.ordering = ordering;
    }
    if (typeof supplement === 'number') {
        snapshot.supplement = supplement;
    }
    return Object.keys(snapshot).length > 0 ? snapshot : undefined;
}
export function parseCidToGidMap(document: PdfDocumentModel, descendant: PdfDictValue | null): PdfCidToGidMapSnapshot | undefined {
    const value = pdfDictValue(document.objects, descendant, 'CIDToGIDMap');
    if (isPdfName(value) && value.value === 'Identity') {
        return { kind: 'identity' };
    }
    if (isPdfStream(value)) {
        const decoded = decodePdfEmbeddedStreamData(document.objects,value);
        return { kind: 'stream' as const, entries: Math.floor(decoded.byteLength / 2) };
    }
    return undefined;
}
