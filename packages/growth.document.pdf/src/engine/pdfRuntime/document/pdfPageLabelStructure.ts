import type { PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from './pdfDocumentModel.js';
import { pdfDictValue, pdfIntegerValue, pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { collectPdfNumberTree } from './pdfCatalogResources.js';
import { pdfStructureResolvedDict, pdfStructureStringValue } from './pdfDocumentStructureHelpers.js';

const PAGE_LABEL_STYLES = new Set(['D', 'R', 'r', 'A', 'a']);

export function extractPdfPageLabels(document: PdfDocumentModel) {
    const pageCount = document.getPages().length;
    const pageLabelRanges = collectPdfPageLabelRanges(document, document.catalog.entries.PageLabels)
        .filter(({ pageIndex }) => pageIndex >= 0 && pageIndex < pageCount)
        .sort((left, right) => left.pageIndex - right.pageIndex);
    return {
        pageLabelRanges,
        pageLabels: pageLabelRanges.length > 0 ? resolvePdfPageLabels(pageLabelRanges, pageCount) : [],
    };
}

export function collectPdfPageLabelRanges(document: PdfDocumentModel, rootValue: PdfValue | undefined) {
    const unique = new Map();
    for (const { key:pageIndex, value, sourceNodeRef } of collectPdfNumberTree(document,rootValue).entries) {
        const label = pdfStructureResolvedDict(document, value);
        if (pageIndex < 0 || !label) continue;
        const style = pdfNameValue(pdfDictValue(document.objects, label, 'S'));
        if (style !== null && !PAGE_LABEL_STYLES.has(style)) continue;
        const prefix = pdfStructureStringValue(pdfDictValue(document.objects, label, 'P'));
        const start = pdfIntegerValue(pdfDictValue(document.objects, label, 'St')) ?? 1;
        if (start < 1) continue;
        unique.set(pageIndex,{ pageNumber:pageIndex + 1, pageIndex, style,
            ...(prefix !== undefined ? { prefix } : {}), start, ...(sourceNodeRef ? { sourceNodeRef } : {}) });
    }
    return [...unique.values()];
}

function resolvePdfPageLabels(ranges: any[], pageCount: number) {
    const labels = [];
    let rangeIndex = 0;
    for (let pageIndex = 0; pageIndex < pageCount; pageIndex += 1) {
        while (ranges[rangeIndex + 1]?.pageIndex <= pageIndex) rangeIndex += 1;
        const range = ranges[rangeIndex]?.pageIndex <= pageIndex
            ? ranges[rangeIndex]
            : { pageIndex: 0, pageNumber: 1, style: 'D', start: 1 };
        const number = range.start + pageIndex - range.pageIndex;
        const prefix = range.prefix ?? '';
        labels.push({
            pageNumber: pageIndex + 1,
            label: `${prefix}${formatPageLabelNumber(range.style, number)}`,
            rangePageNumber: range.pageNumber,
            style: range.style,
            prefix,
            number,
        });
    }
    return labels;
}

function formatPageLabelNumber(style: string, value: number) {
    if (style === null) return '';
    if (style === 'D') return String(value);
    if (style === 'R' || style === 'r') {
        const roman = romanNumeral(value);
        return style === 'r' ? roman.toLowerCase() : roman;
    }
    const letter = String.fromCharCode((style === 'a' ? 97 : 65) + ((value - 1) % 26));
    return letter.repeat(Math.ceil(value / 26));
}

function romanNumeral(value: number) {
    const parts = [[1000, 'M'], [900, 'CM'], [500, 'D'], [400, 'CD'], [100, 'C'], [90, 'XC'], [50, 'L'], [40, 'XL'], [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I']];
    let remaining = value;
    let output = '';
    for (const [amount, token] of parts) {
        while (remaining >= (amount! as number)) { output += token; remaining -= amount! as number; }
    }
    return output;
}
