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
import { isList } from '@mokrew/contracts/field-values';
import type { PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from './pdfDocumentModel.js';
// Keep archived XDP byte streams in the native graph and inspect only their PDF envelope.
import { isPdfRef, isPdfStream} from '@mokrew/document/pdf/syntax/pdfValues';
import {pdfBooleanValue} from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import {pdfStructureRefKey,pdfStructureResolvedValue,pdfStructureStringValue} from './pdfDocumentStructureHelpers.js';

export function snapshotPdfLegacyXfa(document: PdfDocumentModel,value: PdfValue | undefined) {
    const source=pdfStructureResolvedValue(document,value);
    const packet=(name: string,pointer: PdfValue | undefined)=>{
        const stream=pdfStructureResolvedValue(document,pointer);
        return isPdfStream(stream) ? {name,ref:pdfStructureRefKey(isPdfRef(pointer)?pointer:null) ?? undefined,storageByteLength:stream.data.length} : undefined;
    };
    let mode: 'xdp' | 'packets';
    let packets: ReturnType<typeof packet>[];
    if (isPdfStream(source)) {
        mode='xdp';
        packets=[packet('XDP',value)];
    } else if (isList(source)) {
        if (source.length > 2_048) return {mode:'packets',packets:[],unavailable:'packet-limit'};
        mode='packets';
        packets=[];
        for(let i=0;i+1<source.length;i+=2) {
            const name=pdfStructureStringValue(pdfStructureResolvedValue(document,source[i]));
            const item=name ? packet(name,source[i+1]) : undefined;
            if (item) packets.push(item);
        }
    } else return undefined;
    const needsRendering=pdfBooleanValue(pdfStructureResolvedValue(document,document.catalog.entries.NeedsRendering))===true;
    // A dynamic XFA shell may contain a static compatibility message, not the form pages.
    const staticPages=needsRendering ? [] : document.getPages().filter(page=>page.contents.some((stream)=>stream.data.length))
        .map(page=>page.pageNumber);
    return {mode,packets,needsRendering,staticPages};
}
