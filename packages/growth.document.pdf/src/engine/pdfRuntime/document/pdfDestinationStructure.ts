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
import { optionalField, isList } from '@mokrew/contracts/field-values';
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

function pageNumbersByRef(document: PdfDocumentModel) {
    const pages = document.getPages();
    return new Map<string,number>(pages.flatMap((page) => {
        const key = pdfStructureRefKey(page.pageRef);
        return key ? [[key, page.pageNumber] as const] : [];
    }));
}

function explicitDestinationArray(document: PdfDocumentModel, value: PdfValue | undefined) {
    const resolved = pdfStructureResolvedValue(document, value);
    if (isList(resolved)) return resolved;
    if (isPdfDict(resolved)) {
        const destination = pdfStructureResolvedValue(document, resolved.entries.D);
        return isList(destination) ? destination : null;
    }
    return null;
}

function destinationArraySnapshot(document: PdfDocumentModel, value: PdfValue | undefined, pageNumbers: Map<string, number>, authoredStructure?: PdfValue): { pageRef?: string; pageNumber?: number; fit?: string; parameters?: (number | null)[]; structureDestination?: ReturnType<typeof snapshotPdfStructureDestination> } {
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
    const contexts: { pageRef?: string; pageNumber?: number; fit?: string; parameters?: (number | null)[]; structureDestination?: ReturnType<typeof snapshotPdfStructureDestination>; id: string; name: string; rawName?: string; source: 'catalog-dests' | 'name-tree'; nameTreeValue?: PdfValue; catalogDestsValue?: PdfValue; entryValue: PdfValue; }[] = [];
    const names = pdfStructureResolvedDict(document, document.catalog.entries.Names);
    const nameTreeValue = names?.entries.Dests;
    for (const entry of collectPdfNameTree(document, nameTreeValue).entries) {
        const name = decodePdfTextString(entry.name) ?? entry.name;
        contexts.push({
            id: `named-destination:${encodeURIComponent(name)}`,
            name,
            rawName: entry.name,
            source: 'name-tree',
            ...(nameTreeValue !== undefined && { nameTreeValue }),
            entryValue: entry.value,
            ...destinationArraySnapshot(document, entry.value, pages),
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
            ...optionalField('catalogDestsValue', catalogDestsValue),
            entryValue: value,
            ...destinationArraySnapshot(document, value, pages),
        });
    }
    return contexts.sort((left, right) => left.name < right.name ? -1 : left.name > right.name ? 1 : 0);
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

export type PdfNamedDestinations = readonly {
    name?: string; pageRef?: string; pageNumber?: number; fit?: string; parameters?: unknown[];
    structureDestination?: ReturnType<typeof snapshotPdfStructureDestination>;
}[];
export function extractPdfDestinationSnapshot(document: PdfDocumentModel, value: PdfValue | undefined, namedDestinations?: PdfNamedDestinations, authoredStructure?: PdfValue) {
    if (typeof value === 'undefined' && authoredStructure === undefined) return undefined;
    const resolved = pdfStructureResolvedValue(document, value);
    const name = destinationName(resolved);
    if (name) {
        const named = (namedDestinations ?? collectPdfNamedDestinationContexts(document)).find((entry) => entry.name === name);
        const structureDestination = (authoredStructure === undefined ? undefined
            : snapshotPdfStructureDestination(document, authoredStructure, pageNumbersByRef(document))) ?? named?.structureDestination;
        return {
            valueType: pdfStructureValueType(resolved),
            name,
            destinationName: name,
            ...(named?.pageRef ? { pageRef: named.pageRef } : {}),
            ...(named?.pageNumber ? { pageNumber: named.pageNumber } : {}),
            ...(named?.fit ? { fit: named.fit } : {}),
            parameters: named?.parameters ?? [],
            ...(structureDestination ? { structureDestination } : {}),
        };
    }
    return {
        valueType: pdfStructureValueType(resolved),
        ...destinationArraySnapshot(document, value, pageNumbersByRef(document), authoredStructure),
    };
}
