import type { PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from './pdfDocumentModel.js';
import { pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { decodePdfTextString } from '@mokrew/document/pdf/syntax/pdfTextString';
import { isPdfDict, isPdfRef } from '@mokrew/document/pdf/syntax/pdfValues';
import {
    collectPdfNameTree,
    pdfStructureRefKey,
    pdfStructureResolvedDict,
    pdfStructureResolvedValue,
    pdfStructureValueType,
} from './pdfDocumentStructureHelpers.js';
import { snapshotPdfStructureDestination } from './pdfStructureDestinations.js';

function destinationName(value: PdfValue | undefined) {
    if (typeof value === 'string') return decodePdfTextString(value);
    return pdfNameValue(value) ?? undefined;
}

function pageNumbersByRef(document: Record<string, any>) {
    const pages = typeof document.getPages === 'function' ? document.getPages() : document.pages;
    return new Map(pages.flatMap((page: Record<string, any>) => {
        const key = pdfStructureRefKey(page.pageRef);
        return key ? [[key, page.pageNumber]] : [];
    }));
}

function explicitDestinationArray(document: PdfDocumentModel, value: PdfValue) {
    const resolved = pdfStructureResolvedValue(document, value);
    if (Array.isArray(resolved)) return resolved;
    if (isPdfDict(resolved)) {
        const destination = pdfStructureResolvedValue(document, resolved.entries.D);
        return Array.isArray(destination) ? destination : null;
    }
    return null;
}

function destinationArraySnapshot(document: PdfDocumentModel, value: PdfValue, pageNumbers: Map<any, any>, authoredStructure?: PdfValue): { pageRef?: string; pageNumber?: number; fit?: string; parameters?: (number | null)[]; structureDestination?: Record<string, any> } {
    const container = pdfStructureResolvedValue(document, value);
    const destination = explicitDestinationArray(document, value);
    const physicalRef = isPdfRef(destination?.[0]) ? pdfStructureRefKey(destination[0]) : undefined;
    const physicalPage = physicalRef ? pageNumbers.get(physicalRef) : undefined;
    const structureValue = authoredStructure ?? (isPdfDict(container) ? container.entries.SD : undefined);
    const structureDestination = snapshotPdfStructureDestination(document, structureValue, pageNumbers)
        ?? (physicalPage ? undefined : snapshotPdfStructureDestination(document, destination, pageNumbers));
    if (!physicalRef && !structureDestination) return {};
    const pageNumber = physicalPage ?? structureDestination?.pageNumber;
    const pageRef = physicalPage ? physicalRef : structureDestination?.pageRef ?? physicalRef;
    const fit = physicalPage || !structureDestination ? pdfNameValue(destination?.[1]) : 'Fit';
    const parameters = physicalPage || !structureDestination
        ? (destination ?? []).slice(2).map(entry => entry === null || typeof entry === 'number' ? entry : null) : [];
    return {
        ...(pageRef ? { pageRef } : {}),
        ...(pageNumber ? { pageNumber } : {}),
        ...(fit ? { fit } : {}),
        parameters,
        ...(structureDestination ? { structureDestination } : {}),
    };
}

export function collectPdfNamedDestinationContexts(document: PdfDocumentModel) {
    const pages = pageNumbersByRef(document);
    const contexts = [];
    const names = pdfStructureResolvedDict(document, document.catalog.entries.Names);
    const nameTreeValue = names?.entries.Dests;
    for (const entry of collectPdfNameTree(document, nameTreeValue).entries) {
        const name = decodePdfTextString(entry.name);
        contexts.push({
            id: `named-destination:${encodeURIComponent(name!)}`,
            name,
            rawName: entry.name,
            source: 'name-tree',
            nameTreeValue,
            entryValue: entry.value,
            ...destinationArraySnapshot(document, entry.value as PdfValue, pages),
        });
    }
    const seen = new Set(contexts.map(({ name }) => name));
    const catalogDestsValue = document.catalog.entries.Dests;
    const catalogDests = pdfStructureResolvedDict(document, catalogDestsValue);
    for (const [name, value] of Object.entries(catalogDests?.entries ?? {})) {
        if (seen.has(name)) continue;
        contexts.push({
            id: `named-destination:${encodeURIComponent(name)}`,
            name,
            source: 'catalog-dests',
            catalogDestsValue,
            entryValue: value,
            ...destinationArraySnapshot(document, value, pages),
        });
    }
    return contexts.sort((left, right) => left.name! < right.name! ? -1 : left.name! > right.name! ? 1 : 0);
}

export function extractPdfNamedDestinations(document: PdfDocumentModel) {
    return collectPdfNamedDestinationContexts(document).map(({ id, name, source, pageRef, pageNumber, fit, parameters, structureDestination }) => ({
        id, name, source,
        ...(pageRef ? { pageRef } : {}),
        ...(pageNumber ? { pageNumber } : {}),
        ...(fit ? { fit } : {}),
        parameters: parameters ?? [],
        ...(structureDestination ? { structureDestination } : {}),
    }));
}

export function extractPdfDestinationSnapshot(document: PdfDocumentModel, value: PdfValue | undefined, namedDestinations: readonly {
    name?: string; pageRef?: string; pageNumber?: number; fit?: string; parameters?: unknown[];
    structureDestination?: ReturnType<typeof snapshotPdfStructureDestination>;
}[] | undefined = undefined, authoredStructure?: unknown) {
    if (typeof value === 'undefined' && authoredStructure === undefined) return undefined;
    const resolved = pdfStructureResolvedValue(document, value);
    const name = destinationName(resolved);
    if (name) {
        const named = (namedDestinations ?? collectPdfNamedDestinationContexts(document)).find((entry) => entry.name === name);
        const structureDestination = (authoredStructure === undefined ? undefined
            : snapshotPdfStructureDestination(document, authoredStructure, pageNumbersByRef(document) as Map<string, number>)) ?? (named as typeof named & { structureDestination: any })?.structureDestination;
        return {
            valueType: pdfStructureValueType(resolved),
            name,
            destinationName: name,
            ...((named as typeof named & { pageRef: any })?.pageRef ? { pageRef: (named as typeof named & { pageRef: any }).pageRef } : {}),
            ...((named as typeof named & { pageNumber: number })?.pageNumber ? { pageNumber: (named as typeof named & { pageNumber: number }).pageNumber } : {}),
            ...((named as typeof named & { fit: any })?.fit ? { fit: (named as typeof named & { fit: any }).fit } : {}),
            parameters: (named as typeof named & { parameters: any[] })?.parameters ?? [],
            ...(structureDestination ? { structureDestination } : {}),
        };
    }
    return {
        valueType: pdfStructureValueType(resolved),
        ...destinationArraySnapshot(document, value!, pageNumbersByRef(document), authoredStructure as PdfValue),
    };
}
