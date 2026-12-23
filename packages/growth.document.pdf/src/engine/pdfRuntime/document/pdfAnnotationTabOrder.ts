import type { PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from './pdfDocumentModel.js';
import { validPdfPageTabs } from './pdfPageFields.js';
import { pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfDict, isPdfRef } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfStructureRefKey, pdfStructureResolvedValue } from './pdfDocumentStructureHelpers.js';

export const pdfAnnotationTabModes = new Set(['R', 'C', 'S', 'A', 'W']);

function logicalOrder(document: PdfDocumentModel) {
    const order = new Map();
    const seen = new Set();
    function visit(value: PdfValue | undefined, depth: number) {
        if (depth > 128) return;
        const resolved = pdfStructureResolvedValue(document, value);
        if (!Array.isArray(resolved) && !isPdfDict(resolved) || seen.has(resolved)) return;
        seen.add(resolved);
        if (Array.isArray(resolved)) {
            for (const child of resolved) visit(child, depth + 1);
        } else if (pdfNameValue(resolved.entries.Type) === 'OBJR') {
            const ref = resolved.entries.Obj;
            if (isPdfRef(ref)) {
                const key = pdfStructureRefKey(ref);
                if (!order.has(key)) order.set(key, order.size);
            }
        } else visit(resolved.entries.K, depth + 1);
    }
    visit(document.catalog.entries.StructTreeRoot, 0);
    return order;
}

function visualRect(annotation: Record<string, any>, rotation: number) {
    if (!annotation.rect) return;
    const [x1, y1, x2, y2] = annotation.rect;
    const orient = (x: number, y: number) => rotation === 90 ? [y, x] : rotation === 180 ? [-x, y] : rotation === 270 ? [-y, -x] : [x, -y];
    const [a, b] = (orient(x1, y1)) as [number, number];
    const [c, d] = orient(x2, y2);
    return [Math.min(a, c!), Math.min(b, d!), Math.max(a, c!), Math.max(b, d!)];
}

function geometricOrder(items: any[], rotation: number, byRow: boolean, rightToLeft: boolean) {
    const bounds = items.flatMap(annotation => {
        const rect = visualRect(annotation, rotation);
        return rect ? [{ annotation, rect }] : [];
    });
    const axis = byRow ? 1 : 0;
    const across = 1 - axis;
    const direction = !byRow && rightToLeft ? -1 : 1;
    const aligned = byRow && rightToLeft ? -1 : 1;
    const start = (rect: number[], axis: number, direction: number) => direction * rect[axis + (direction === -1 ? 2 : 0)]!;
    const stop = (rect: number[], axis: number, direction: number) => direction * rect[axis + (direction === -1 ? 0 : 2)]!;
    bounds.sort((a, b) => start(a.rect, axis, direction) - start(b.rect, axis, direction));
    const bands: {start: number; end: number; items: typeof bounds}[] = [];
    for (const item of bounds) {
        const near = start(item.rect, axis, direction);
        const far = stop(item.rect, axis, direction);
        let band = bands.at(-1)!;
        if (!band || near > band.end || Math.min(far, band.end) - near <= 0 && near !== band.start) {
            band = { start: near, end: far, items: [] };
            bands.push(band);
        } else band.end = Math.min(band.end, far);
        band.items.push(item);
    }
    const ordered = bands.flatMap(band => band.items.sort((a: Record<string, any>, b: Record<string, any>) =>
        start(a.rect, across, aligned) - start(b.rect, across, aligned)).map((item: Record<string, any>) => item.annotation));
    const found = new Set(ordered);
    return [...ordered, ...items.filter(annotation => !found.has(annotation))];
}

export function extractPdfAnnotationTabOrders(document: PdfDocumentModel, pageAnnotations: Map<number, import('../pdfTypes.js').PdfAnnotationSnapshot[]>, rightToLeft = false) {
    let tags: any;
    const result = [];
    for (const { pageNumber, dict, rotation } of document.getPages()) {
        const source = pdfNameValue(pdfStructureResolvedValue(document, dict.entries.Tabs));
        const items = pageAnnotations.get(pageNumber) ?? [];
        if (!source && !items.length) continue;
        const mode = source && validPdfPageTabs(document,source) ? source : undefined;
        let ordered = items;
        if (mode === 'R' || mode === 'C') ordered = geometricOrder(items, rotation, mode === 'R', rightToLeft);
        if (mode === 'S') {
            tags ??= logicalOrder(document);
            ordered = [...items].sort((a, b) => (tags.get(a.ref) ?? Number.MAX_SAFE_INTEGER) - (tags.get(b.ref) ?? Number.MAX_SAFE_INTEGER));
        }
        if (mode === 'W') ordered = [...items.filter((item: Record<string, unknown>) => item.subtype === 'Widget'), ...items.filter((item: Record<string, unknown>) => item.subtype !== 'Widget')];
        result.push({
            pageNumber,
            ...(source ? { declaredMode: source } : {}),
            mode: mode ?? 'A',
            entries: ordered.map((item: Record<string, unknown>, index: number) => ({ id: item.id, ref: item.ref, subtype: item.subtype, position: index + 1 })),
        });
    }
    return result;
}
