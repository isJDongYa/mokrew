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
import { optionalField } from '@mokrew/contracts/field-values';
import { decodePdfEmbeddedStreamData } from '../filters/pdfEmbeddedStreamData.js';
import { pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { type PdfValue, isPdfDict, isPdfRef, isPdfStream } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfStructureRefKey, pdfStructureResolvedDict, pdfStructureResolvedValue, pdfStructureStringValue } from './pdfDocumentStructureHelpers.js';
import { PDF_XMP_MAX_BYTES, readPdfXmpPacket } from './pdfXmpPacket.js';
import type { PdfDocumentModel } from './pdfDocumentModel.js';

type XmpSummary = Partial<ReturnType<typeof readPdfXmpPacket>['properties']> & {
    ref?: string;
    type?: string;
    subtype?: string;
    byteLength: number;
    invalidXml?: boolean;
    declarations?: ReturnType<typeof readPdfXmpPacket>['declarations'];
};

export function readPdfMetadataEntry(document: PdfDocumentModel, entry: PdfValue | undefined): XmpSummary | undefined {
    const metadata = pdfStructureResolvedValue(document, entry);
    if (!isPdfStream(metadata)) return undefined;
    const base = {
        ...(isPdfRef(entry) ? { ref: pdfStructureRefKey(entry) ?? undefined } : {}),
        ...optionalField('type', pdfNameValue(metadata.dict.entries.Type) ?? undefined),
        ...optionalField('subtype', pdfNameValue(metadata.dict.entries.Subtype) ?? undefined),
    };
    let byteLength = metadata.data.byteLength;
    try {
        const decoded = decodePdfEmbeddedStreamData(document.objects,metadata,{limits:{maxDecodedBytes:PDF_XMP_MAX_BYTES}});
        byteLength = decoded.byteLength;
        const parsed = readPdfXmpPacket(decoded);
        return { ...base, byteLength, ...parsed.properties, declarations: parsed.declarations };
    } catch {
        return { ...base, byteLength, invalidXml: true };
    }
}

export function extractPdfMetadata(document: PdfDocumentModel) {
    const entry = document.catalog.entries.Metadata;
    const summary = readPdfMetadataEntry(document, entry);
    const declarations = [...(summary?.declarations ?? [])];
    const info = pdfStructureResolvedDict(document, document.trailer.entries.Info);
    const print = pdfStructureStringValue(info?.entries.GTS_PDFXVersion);
    if (print?.startsWith('PDF/X-') && !declarations.some(item => item.family === 'PDF/X')) {
        declarations.push({ family: 'PDF/X', label: print, source: 'document-info' });
    }
    // PDF/Raster 1.0 and ISO 23504 PDF/R identify the latest revision via the line immediately before startxref.
    const bytes = document.originalBytes;
    const ending = bytes.subarray(Math.max(0, bytes.length - 65536)).toString('latin1');
    const raster = /(?:^|[\r\n])%PDF-raster-([0-9]+\.[0-9]+)[ \t]*(?:\r\n|\r|\n)startxref\s+[0-9]+\s+%%EOF[\u0000\t\n\f\r ]*$/u.exec(ending);
    if (raster) declarations.push({ family: 'PDF/R', label: raster[1] === '1.0' ? 'PDF/R-1' : 'PDF/raster-' + raster[1], source: 'trailer-comment' });
    return {
        metadata: summary,
        declarations,
        language: pdfStructureStringValue(pdfStructureResolvedValue(document, document.catalog.entries.Lang)),
    };
}

export function extractPdfObjectMetadata(document: PdfDocumentModel) {
    const catalogRef = pdfStructureRefKey((isPdfRef(document.trailer.entries.Root) ? document.trailer.entries.Root : undefined));
    const pages = new Map(document.getPages().map((page) => [pdfStructureRefKey(page.pageRef), page.pageNumber]));
    const cache = new Map<object, XmpSummary | undefined>();
    const output: (XmpSummary & {pageNumber?:number;ownerRef:string;ownerType?:string})[] = [];
    for (const object of document.objects.values()) {
        const ownerRef = object.objectNumber + ':' + object.generationNumber;
        if (ownerRef === catalogRef) continue;
        const owner = isPdfStream(object.value) ? object.value.dict : object.value;
        if (!isPdfDict(owner) || owner.entries.Metadata === undefined) continue;
        const stream = pdfStructureResolvedValue(document, owner.entries.Metadata);
        if (!isPdfStream(stream)) continue;
        if (!cache.has(stream)) cache.set(stream, readPdfMetadataEntry(document, owner.entries.Metadata));
        const metadata = cache.get(stream);
        if (!metadata) continue;
        const pageNumber = pages.get(ownerRef);
        output.push({ ownerRef, ...optionalField('ownerType', pdfNameValue(owner.entries.Type) ?? undefined),
            ...(pageNumber === undefined ? {} : { pageNumber }), ...metadata });
    }
    return output;
}
