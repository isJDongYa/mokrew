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
import type { Pdf2DocumentEditCommand } from '../pdfTypes.js';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { extractPdfPageLabels, type LabelRange } from '../document/pdfPageLabelStructure.js';
import { pdfPageLabelNumberTree } from '@mokrew/document/pdf/document/pdfPageLabelNumberTree';


export type PageLabel = {pageNumber:number; style?:'D'|'R'|'r'|'A'|'a'|null; prefix?:string; start?:number};
type LabelCommand=Extract<Pdf2DocumentEditCommand,{kind:'pdf.deletePageLabelRange'|'pdf.setPageLabelRange'}>;
const PAGE_LABEL_STYLES = ['D', 'R', 'r', 'A', 'a'];

export function validatePdfPageLabelCommand(command: LabelCommand) {
    if (command.kind === 'pdf.deletePageLabelRange') return;
    if (command.style !== undefined && command.style !== null && !PAGE_LABEL_STYLES.includes(command.style)) {
        throw new TypeError(`PDF page label style must be one of ${PAGE_LABEL_STYLES.join(', ')} or null`);
    }
    if (command.prefix !== undefined && typeof command.prefix !== 'string') {
        throw new TypeError('PDF page label prefix must be a string');
    }
    if (command.style === undefined && command.prefix === undefined) {
        throw new TypeError('PDF page label range must include a style or prefix');
    }
    if (command.start !== undefined && (!Number.isSafeInteger(command.start) || command.start < 1)) {
        throw new RangeError('PDF page label start must be a positive integer');
    }
}

export function updatedPdfPageLabelRanges(model: PdfDocumentModel, commands: readonly Pdf2DocumentEditCommand[]) {
    let pageCount = model.getPages().length;
    let ranges = new Map(extractPdfPageLabels(model).pageLabelRanges.map((range) => [range.pageNumber, range]));
    for (const command of commands) {
        if (command.kind === 'pdf.duplicatePage' && command.preserveSourceLabel === true && ranges.size) {
            const order = Array.from({ length: pageCount }, (_, index) => index + 1);
            order.splice(command.position - 1, 0, command.pageNumber);
            ranges = remapPdfPageLabelRanges(ranges, order, pageCount);
            pageCount++;
            continue;
        }
        if (command.kind === 'pdf.insertBlankPage' || command.kind === 'pdf.duplicatePage') {
            ranges = transformPdfPageLabelRanges(ranges, (pageNumber: number) => pageNumber >= command.position ? pageNumber + 1 : pageNumber);
            pageCount += 1;
            continue;
        }
        if (command.kind === 'pdf.deletePage') {
            pageCount -= 1;
            ranges = transformPdfPageLabelRanges(ranges, (pageNumber: number) => {
                if (pageNumber < command.pageNumber) return pageNumber;
                if (pageNumber === command.pageNumber) return pageNumber <= pageCount ? pageNumber : null;
                return pageNumber - 1;
            });
            continue;
        }
        if (command.kind === 'pdf.movePage') {
            if (command.pageNumber === command.position) continue;
            if (ranges.size) {
                const order = Array.from({ length: pageCount }, (_, index) => index + 1);
                const [page] = order.splice(command.pageNumber - 1, 1);
            if(page===undefined)throw new RangeError('Missing source page for label move');
                order.splice(command.position - 1, 0, page);
                ranges = remapPdfPageLabelRanges(ranges, order, pageCount);
            }
            continue;
        }
        if (command.kind === 'pdf.keepPages') {
            if (ranges.size && (command.pageNumbers.length !== pageCount || command.pageNumbers.some((page, index) => page !== index + 1))) {
                ranges = remapPdfPageLabelRanges(ranges, command.pageNumbers, pageCount);
            }
            pageCount = command.pageNumbers.length;
            continue;
        }
        if (command.kind === 'pdf.deletePageLabelRange') {
            ranges.delete(command.pageNumber);
            continue;
        }
        if (command.kind !== 'pdf.setPageLabelRange') continue;
        ranges.set(command.pageNumber, {
            pageNumber: command.pageNumber,
            pageIndex: command.pageNumber - 1,
            style: command.style ?? null,
            ...(command.prefix !== undefined ? { prefix: command.prefix } : {}),
            start: command.start ?? 1,
        });
    }
    return [...ranges.values()]
        .filter(({ pageNumber }) => pageNumber >= 1 && pageNumber <= pageCount)
        .sort((left, right) => left.pageNumber - right.pageNumber)
        .map((range) => ({ ...range, pageIndex: range.pageNumber - 1 }));
}

function remapPdfPageLabelRanges(ranges: Map<number, LabelRange>, pageNumbers: number[], pageCount: number) {
    const byPage: LabelRange[] = [];
    let descriptor: LabelRange = { pageIndex:0, pageNumber: 1, style: 'D', start: 1 };
    for (let page = 1; page <= pageCount; page += 1) {
        descriptor = ranges.get(page) ?? descriptor;
        byPage.push(descriptor);
    }
    const result = new Map<number,LabelRange>();
    let previous: LabelRange | undefined;
    pageNumbers.forEach((original: number, index: number) => {
        const { style, prefix, pageNumber: first, start } = itemAt(byPage,original - 1);
        const pageNumber = index + 1;
        const ordinal = start + original - first;
        if (previous && previous.style === style && previous.prefix === prefix
            && (style === null || previous.start + pageNumber - previous.pageNumber === ordinal)
            && !ranges.has(original)) return;
        previous = { pageNumber, pageIndex: index, style, start: style === null ? 1 : ordinal, ...(prefix === undefined ? {} : { prefix }) };
        result.set(pageNumber, previous);
    });
    return result;
}

function transformPdfPageLabelRanges(ranges: Map<number, LabelRange>, transformPageNumber: (page:number) => number | null) {
    const transformed = new Map<number,LabelRange>();
    for (const range of [...ranges.values()].sort((left, right) => left.pageNumber - right.pageNumber)) {
        const pageNumber = transformPageNumber(range.pageNumber);
        if (pageNumber !== null) transformed.set(pageNumber, { ...range, pageNumber, pageIndex: pageNumber - 1 });
    }
    return transformed;
}


export function writePdfPageLabelRanges({ model, commands, catalogRef, pendingDict, replaceEntries, dict, name }: import("./pdfCatalogWriter.js").CatalogWriter & import("./pdfCatalogWriter.js").CatalogBuilders & {commands:readonly Pdf2DocumentEditCommand[]; catalogRef:import('@mokrew/document/pdf/syntax/pdfValues').PdfRefValue|null}) {
    const pageLabelCommands = commands.filter(({ kind }: { kind: string }) => kind === 'pdf.setPageLabelRange' || kind === 'pdf.deletePageLabelRange');
    const pageStructureChanged = commands.some(({ kind }: { kind: string }) => ['pdf.insertBlankPage', 'pdf.duplicatePage', 'pdf.deletePage', 'pdf.movePage', 'pdf.keepPages'].includes(kind));
    const hasParsedPageLabels = extractPdfPageLabels(model).pageLabelRanges.length > 0;
    if (pageLabelCommands.length === 0 && (!pageStructureChanged || !hasParsedPageLabels)) return;
    if (!catalogRef) throw new Error('PDF page label editing requires an editable indirect Catalog');
    const catalog = pendingDict(catalogRef);
    if (!catalog) throw new Error('PDF Catalog is not an editable indirect dictionary');
    const entries = { ...catalog.entries };
    const ranges = updatedPdfPageLabelRanges(model, commands);
    if (ranges.length > 0) entries.PageLabels = pdfPageLabelNumberTree(ranges, { dict, name });
    else delete entries.PageLabels;
    replaceEntries(catalogRef, entries);
}
