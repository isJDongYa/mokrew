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
import { omitUndefined, optionalField } from '@mokrew/contracts/field-values';
import type { PdfDestinationOutputProfileSnapshot, PdfOutputIntentSnapshot } from '../pdfTypes.js';
import type { PdfRefValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from './pdfDocumentModel.js';
import { decodePdfEmbeddedStreamData } from '../filters/pdfEmbeddedStreamData.js';
import { pdfNameValue, pdfNumericValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfRef, isPdfStream, } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfStructureRefKey, pdfStructureResolvedArray, pdfStructureResolvedDict, pdfStructureResolvedValue, pdfStructureStringValue, } from './pdfDocumentStructureHelpers.js';
function refSnapshot(value: PdfRefValue | null): string | undefined {
    return pdfStructureRefKey(value) ?? undefined;
}
function outputProfileSnapshot(document: PdfDocumentModel, value: PdfValue | undefined): PdfDestinationOutputProfileSnapshot | undefined {
    const ref = isPdfRef(value) ? refSnapshot(value) : undefined;
    const profile = pdfStructureResolvedValue(document, value);
    if (!isPdfStream(profile)) {
        return undefined;
    }
    const colorComponents = pdfNumericValue(profile.dict.entries.N);
    const alternate = pdfNameValue(profile.dict.entries.Alternate) ?? undefined;
    let byteLength = profile.data.byteLength;
    let decodingError = false;
    let colorSpace: string | undefined;
    let validHeader = false;
    try {
        const decoded = decodePdfEmbeddedStreamData(document.objects,profile);
        byteLength = decoded.byteLength;
        validHeader = byteLength >= 128 && decoded.toString('ascii',36,40) === 'acsp'
            && decoded.readUInt32BE(0) >= 128 && decoded.readUInt32BE(0) <= byteLength;
        if (validHeader) colorSpace = decoded.toString('ascii',16,20);
    } catch { decodingError = true }
    return {
        ...(ref ? { ref } : {}),
        byteLength, validHeader,
        ...(colorSpace ? { colorSpace } : {}),
        ...(decodingError ? { decodingError } : {}),
        ...(typeof colorComponents === 'number' ? { colorComponents } : {}),
        ...(alternate ? { alternate } : {}),
    };
}
function externalProfileSnapshot(document: PdfDocumentModel, value: PdfValue | undefined) {
    const profile = pdfStructureResolvedDict(document, value);
    if (!profile) return undefined;
    const entry = (key: string) => pdfStructureResolvedValue(document, profile.entries[key]);
    const checksum = entry('CheckSum');
    const version = entry('ICCVersion');
    const urls = pdfStructureResolvedArray(document, profile.entries.URLs).flatMap(item => {
        const file = pdfStructureResolvedDict(document, item);
        const type = pdfNameValue(pdfStructureResolvedValue(document, file?.entries.FS));
        const url = pdfStructureStringValue(pdfStructureResolvedValue(document, file?.entries.F));
        return type === 'URL' && url ? [url] : [];
    });
    return omitUndefined({
        ...optionalField('ref', isPdfRef(value) ? refSnapshot(value) : undefined),
        checksum: typeof checksum === 'string' ? Buffer.from(checksum, 'latin1').toString('hex') : undefined,
        iccVersion: typeof version === 'string' ? Buffer.from(version, 'latin1').toString('hex') : undefined,
        colorSpace: pdfStructureStringValue(entry('ProfileCS')),
        name: pdfStructureStringValue(entry('ProfileName')),
        urls,
    });
}

export function extractPdfOutputIntents(document: PdfDocumentModel): PdfOutputIntentSnapshot[] {
    const scopes: { entries: Record<string, PdfValue>; pageNumber?: number }[] = [{ entries: document.catalog.entries }, ...document.getPages().map((page) => ({
        pageNumber: page.pageNumber, entries: page.dict.entries,
    }))];
    return scopes.flatMap(({ entries, pageNumber }) => pdfStructureResolvedArray(document, entries.OutputIntents).flatMap((value, index) => {
        const ref = isPdfRef(value) ? refSnapshot(value) : undefined;
        const intent = pdfStructureResolvedDict(document, value);
        if (!intent) return [];
        const entry = (key: string) => pdfStructureResolvedValue(document, intent.entries[key]);
        const type = pdfNameValue(entry('Type')) ?? undefined;
        const subtype = pdfNameValue(entry('S')) ?? undefined;
        const outputCondition = pdfStructureStringValue(entry('OutputCondition'));
        const outputConditionIdentifier = pdfStructureStringValue(entry('OutputConditionIdentifier'));
        const registryName = pdfStructureStringValue(entry('RegistryName'));
        const info = pdfStructureStringValue(entry('Info'));
        const destinationOutputProfile = outputProfileSnapshot(document, intent.entries.DestOutputProfile);
        const externalProfile = externalProfileSnapshot(document, intent.entries.DestOutputProfileRef);
        return [{
            id: 'output-intent:' + (pageNumber ? 'page:' + pageNumber + ':' : '') + (ref ?? index + 1),
            ...(pageNumber ? { pageNumber } : {}),
            ...(ref ? { ref } : {}),
            ...(type ? { type } : {}),
            ...(subtype ? { subtype } : {}),
            ...(outputCondition ? { outputCondition } : {}),
            ...(outputConditionIdentifier ? { outputConditionIdentifier } : {}),
            ...(registryName ? { registryName } : {}),
            ...(info ? { info } : {}),
            ...(destinationOutputProfile ? { destinationOutputProfile } : {}),
            ...(externalProfile ? { externalProfile } : {}),
        }];
    }));
}
