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
import { omitUndefined, isList } from '@mokrew/contracts/field-values';
import type { PdfCidSetSnapshot, PdfEmbeddedFontSnapshot, PdfFontStructureSnapshot, PdfResolvedFontDict } from '../pdfTypes.js';
import type { PdfDictValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from './pdfDocumentModel.js';
import { decodePdfEmbeddedStreamData } from '../filters/pdfEmbeddedStreamData.js';
import { pdfDictFromValue, pdfDictValue, pdfNameValue, pdfNumberArray, pdfNumericValue, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfRef, isPdfStream, } from '@mokrew/document/pdf/syntax/pdfValues';
import { countCidVerticalWidths, countCidWidths, fontId, parseCidSystemInfo, parseCidToGidMap, parseCMapValue, parseVerticalDefaultWidth, refKey, resolvedDict, resolvedValue } from './fontStructure/cmap.js';
function fontDescriptor(document: PdfDocumentModel, font: PdfDictValue, descendant: PdfDictValue | null): PdfResolvedFontDict | null {
    const owner = descendant ?? font;
    const rawDescriptor = owner.entries.FontDescriptor;
    const dict = pdfDictFromValue(pdfDictValue(document.objects, owner, 'FontDescriptor'));
    return dict ? { dict, ref: isPdfRef(rawDescriptor) ? rawDescriptor : null } : null;
}
export function fontDescriptorMetrics(document: PdfDocumentModel, dict: PdfDictValue | undefined | null) {
    if (!dict) return undefined;
    const metricNames = ['Flags','Ascent','Descent','Leading','CapHeight','XHeight','ItalicAngle','StemV','StemH','MissingWidth','AvgWidth','MaxWidth'] as const;
    const metrics: Partial<Record<typeof metricNames[number],number>> & {FontBBox?:number[]}={};
    for(const key of metricNames){
        const value=pdfNumericValue(pdfDictValue(document.objects,dict,key));
        if(value!==null) metrics[key]=value;
    }
    const box=pdfNumberArray(pdfDictValue(document.objects,dict,'FontBBox'));
    if(box?.length===4) metrics.FontBBox=box;
    return Object.keys(metrics).length>0 ? metrics : undefined;
}
function panoseBytes(classification: PdfValue | {kind:'hex-bytes';data:Buffer} | undefined) {
    if (typeof classification === 'string') return Buffer.from(classification, 'latin1');
    return classification && typeof classification === 'object' && 'kind' in classification
        && classification.kind === 'hex-bytes' ? classification.data : undefined;
}

export function cidDescriptorDetails(document: PdfDocumentModel, descriptor: PdfDictValue | undefined) {
    if (!descriptor) return undefined;
    const language=pdfNameValue(pdfDictValue(document.objects,descriptor,'Lang'));
    const style=pdfDictFromValue(pdfDictValue(document.objects,descriptor,'Style'));
    const classification=pdfDictValue(document.objects,style,'Panose');
    const bytes=panoseBytes(classification);
    const overrides=pdfDictFromValue(pdfDictValue(document.objects,descriptor,'FD'));
    const glyphClassMetrics=Object.fromEntries(Object.entries(overrides?.entries ?? {}).flatMap(([glyphClass,value]) => {
        const metrics=fontDescriptorMetrics(document,resolvedDict(document,value));
        return metrics ? [[glyphClass,metrics] as const] : [];
    }));
    const hasGlyphClasses=Object.keys(glyphClassMetrics).length>0;
    if (!language && bytes?.length!==12 && !hasGlyphClasses) return undefined;
    return {
        ...(language ? {language} : {}),
        ...(bytes?.length===12 ? {panose:[...bytes]} : {}),
        ...(hasGlyphClasses ? {glyphClassMetrics} : {}),
    };
}
function simpleFontEncoding(document: PdfDocumentModel, font: PdfDictValue) {
    const dict=pdfDictFromValue(pdfDictValue(document.objects,font,'Encoding'));
    if (!dict) return undefined;
    const base=pdfNameValue(pdfDictValue(document.objects,dict,'BaseEncoding'));
    const differences=pdfDictValue(document.objects,dict,'Differences');
    const glyphs: { code: number; glyph: string; }[]=[];
    let code: PdfValue | undefined;
    for(const value of isList(differences) ? differences : []){
        if(Number.isInteger(value)) code=value;
        else {
            const glyph=pdfNameValue(value);
            if(glyph && typeof code==='number' && code>=0 && code<256) glyphs.push({code:code++,glyph});
        }
    }
    return { ...(base ? {base} : {}), ...(glyphs.length ? {differences:glyphs} : {}) };
}
function parseEmbeddedFont(document: PdfDocumentModel, descriptor: PdfDictValue | null): PdfEmbeddedFontSnapshot | undefined {
    if (!descriptor) {
        return undefined;
    }
    for (const kind of ['FontFile', 'FontFile2', 'FontFile3'] as const) {
        const stream = pdfDictValue(document.objects, descriptor, kind);
        if (!isPdfStream(stream)) {
            continue;
        }
        const snapshot: PdfEmbeddedFontSnapshot = {
            kind: kind,
            byteLength: decodePdfEmbeddedStreamData(document.objects,stream).byteLength,
        };
        const subtype = pdfNameValue(stream.dict.entries.Subtype);
        if (subtype) {
            snapshot.subtype = subtype;
        }
        return snapshot;
    }
    return undefined;
}
function parseCidSet(document: PdfDocumentModel, descriptor: PdfDictValue | null): PdfCidSetSnapshot | undefined {
    if (!descriptor) {
        return undefined;
    }
    const rawCidSet = descriptor.entries.CIDSet;
    const stream = resolvedValue(document, rawCidSet);
    if (!isPdfStream(stream)) {
        return undefined;
    }
    const snapshot: PdfCidSetSnapshot = {
        byteLength: decodePdfEmbeddedStreamData(document.objects,stream).byteLength,
    };
    const ref = refKey(isPdfRef(rawCidSet) ? rawCidSet : null);
    if (ref) {
        snapshot.ref = ref;
    }
    return snapshot;
}
function firstDescendantFont(document: PdfDocumentModel, font: PdfDictValue): PdfResolvedFontDict | null {
    const descendants = pdfDictValue(document.objects, font, 'DescendantFonts');
    if (!isList(descendants)) {
        return null;
    }
    const first = descendants[0];
    const dict = resolvedDict(document, first);
    return dict ? { dict, ref: isPdfRef(first) ? first : null } : null;
}
function parseFontResource(document: PdfDocumentModel, pageNumber: number, resourceName: string, value: PdfValue): PdfFontStructureSnapshot | null {
    const fontRef = isPdfRef(value) ? value : null;
    const font = resolvedDict(document, value);
    if (!font) {
        return null;
    }
    const descendantSource = firstDescendantFont(document, font);
    const descendant = descendantSource?.dict ?? null;
    const metrics = descendant ?? font;
    const encodingCMap = parseCMapValue(document, pdfDictValue(document.objects, font, 'Encoding'));
    const toUnicode = parseCMapValue(document, pdfDictValue(document.objects, font, 'ToUnicode'));
    const descriptor = fontDescriptor(document, font, descendant);
    const encoding = pdfNameValue(pdfDictValue(document.objects, font, 'Encoding'));
    const baseFont = pdfNameValue(pdfDictValue(document.objects, font, 'BaseFont'));
    const subtype = pdfNameValue(pdfDictValue(document.objects, font, 'Subtype'));
    const descendantSubtype = pdfNameValue(pdfDictValue(document.objects, descendant, 'Subtype'));
    const descendantBaseFont = pdfNameValue(pdfDictValue(document.objects, descendant, 'BaseFont'));
    const defaultWidth = pdfNumericValue(metrics.entries.DW);
    const widthCount = countCidWidths(pdfDictValue(document.objects, metrics, 'W'));
    const verticalDefaultWidth = parseVerticalDefaultWidth(pdfDictValue(document.objects, metrics, 'DW2'));
    const verticalWidthCount = countCidVerticalWidths(pdfDictValue(document.objects, metrics, 'W2'));
    const snapshot: PdfFontStructureSnapshot = {
        id: fontId(resourceName, fontRef, pageNumber),
        resourceName,
        writingMode: encodingCMap?.writingMode ?? 0,
    };
    const objectRef = refKey(fontRef);
    const cidSystemInfo = parseCidSystemInfo(document, descendant);
    const cidToGidMap = parseCidToGidMap(document, descendant);
    const embeddedFont = parseEmbeddedFont(document, descriptor?.dict ?? null);
    if (objectRef) {
        snapshot.objectRef = objectRef;
    }
    if (subtype) {
        snapshot.subtype = subtype;
    }
    if (baseFont) {
        snapshot.baseFont = baseFont;
        const subset=baseFont.match(/^([A-Z]{6})\+(.+)$/u);
        if(subset) snapshot.subset=omitUndefined({prefix:subset[1],baseName:subset[2]});
    }
    if (encodingCMap) snapshot.encodingCMap=encodingCMap;
    const simpleEncoding=simpleFontEncoding(document,font);
    if(simpleEncoding) snapshot.simpleEncoding=simpleEncoding;
    const descriptorMetrics=fontDescriptorMetrics(document,descriptor?.dict);
    if(descriptorMetrics) snapshot.descriptorMetrics=descriptorMetrics;
    const cidDetails=descendant && cidDescriptorDetails(document,descriptor?.dict);
    if(cidDetails) snapshot.cidDescriptor=cidDetails;
    if (encoding) {
        snapshot.encoding = encoding;
        if (subtype === 'Type0') {
            snapshot.predefinedCMap = encoding;
        }
    }
    if (descendantSubtype) {
        snapshot.descendantSubtype = descendantSubtype;
    }
    const descendantRef = refKey(descendantSource?.ref ?? null);
    if (descendantRef) {
        snapshot.descendantRef = descendantRef;
    }
    if (descendantBaseFont) {
        snapshot.descendantBaseFont = descendantBaseFont;
    }
    if (cidSystemInfo) {
        snapshot.cidSystemInfo = cidSystemInfo;
    }
    if (typeof defaultWidth === 'number') {
        snapshot.defaultWidth = defaultWidth;
    }
    if (widthCount > 0) {
        snapshot.cidWidthCount = widthCount;
    }
    if (verticalDefaultWidth) {
        snapshot.verticalDefaultWidth = verticalDefaultWidth;
    }
    if (verticalWidthCount > 0) {
        snapshot.verticalWidthCount = verticalWidthCount;
    }
    if (cidToGidMap) {
        snapshot.cidToGidMap = cidToGidMap;
    }
    const descriptorRef = refKey(descriptor?.ref ?? null);
    if (descriptorRef) {
        snapshot.fontDescriptorRef = descriptorRef;
    }
    const cidSet = parseCidSet(document, descriptor?.dict ?? null);
    if (cidSet) {
        snapshot.cidSet = cidSet;
    }
    if (toUnicode) {
        snapshot.toUnicode = toUnicode;
    }
    if (embeddedFont) {
        snapshot.embeddedFont = embeddedFont;
    }
    return snapshot;
}
export function extractPdfFontStructures(document: PdfDocumentModel): PdfFontStructureSnapshot[] {
    const fonts: PdfFontStructureSnapshot[] = [];
    const seen = new Set<string>();
    for (const page of document.getPages()) {
        const resources = page.resources;
        const fontResources = pdfDictFromValue(pdfDictValue(document.objects, resources, 'Font'));
        if (!fontResources) {
            continue;
        }
        for (const [resourceName, value] of Object.entries(fontResources.entries)) {
            const snapshot = parseFontResource(document, page.pageNumber, resourceName, value);
            if (!snapshot || seen.has(snapshot.id)) {
                continue;
            }
            seen.add(snapshot.id);
            fonts.push(snapshot);
        }
    }
    return fonts;
}
