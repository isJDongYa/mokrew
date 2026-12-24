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
import { setOptionalField, optionalField, isList } from '@mokrew/contracts/field-values';
import type { PdfDecodedGlyph, PdfFontDefinition } from '../pdfTypes.js';
import type { PdfValue, PdfDictValue, PdfStreamValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from './pdfDocumentModel.js';
import { parsePdfContentStreamAst } from '../content/pdfContentStream.js';
import { decodePdfStream } from '../content/pdfStreamContexts.js';
import { pdfFontDescriptorForFont, pdfFontFileStreamForDescriptor } from '../font/pdfFontDescriptors.js';
import { pdfArrayValue, pdfDictFromValue, pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfDict, isPdfRef, isPdfStream } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfStructureRefSnapshot } from './pdfDocumentStructureHelpers.js';

import { createPdfFontDefinition } from '../font/pdfFontDefinition.js';
import { decodeAndMeasurePdfText } from '../font/pdfTextRun.js';

type ScanState = {
    mode:number; fontName?:string|null; font?:PdfValue;
    fillPattern?:PdfValue; strokePattern?:PdfValue;
};
type MissingMapping = {
    page:number; stream?:string; operatorIndex:number; glyphIndex:number;
    font?:string|null; code?:string; source:PdfDecodedGlyph['mapping'];
};
type FontUse = { name:string; ref?:string; embedded:boolean; pages:Set<number> };

const showText = new Set(['Tj','TJ',"'",'"']);
const fillPaint = new Set(['f','F','f*','B','B*','b','b*']);
const strokePaint = new Set(['S','s','B','B*','b','b*']);

export async function inspectPdfFontEmbedding(document: PdfDocumentModel, signal?: AbortSignal, checkUnicode=false) {
    const definitions=new Map<PdfDictValue,PdfFontDefinition>();
    const streams=new Map<PdfStreamValue,string>();
    const unmapped: MissingMapping[]=[];
    const metrics={fontSize:1,horizontalScale:100,charSpacing:0,wordSpacing:0};
    const mapping={inspected:0,unmapped,unresolved:false};
    if(checkUnicode) for(const entry of document.objects.values()) {
        if (isPdfStream(entry.value)) streams.set(entry.value,entry.objectNumber+':'+entry.generationNumber);
    }
    const references = new Map<PdfDictValue|string,FontUse>();
    const pagesWithUnreadableContent = new Set<number>();
    const object = (value: PdfValue|undefined) => document.resolve(value);
    const value = (dict: PdfValue|undefined,key: string|null) =>
        key!==null && isPdfDict(dict) ? object(dict.entries[key]) : undefined;
    const font = (resources: PdfDictValue,name: string|null) =>
        name===null ? undefined : pdfDictFromValue(value(resources,'Font'))?.entries[name];
    const graphics = (resources: PdfDictValue,name: string|null) => value(value(resources,'ExtGState'),name);
    const formResources = (stream: PdfStreamValue,resources: PdfDictValue) =>
        pdfDictFromValue(value(stream.dict,'Resources')) ?? resources;
    const fontProgram = (dict: PdfDictValue|null) => {
        if (!dict) return false;
        if (pdfNameValue(dict.entries.Subtype) === 'Type3') return Boolean(Object.keys(pdfDictFromValue(value(dict,'CharProcs'))?.entries ?? {}).length);
        return Boolean(pdfFontFileStreamForDescriptor(document.objects,pdfFontDescriptorForFont(document.objects,dict),dict)?.stream?.data.length);
    };
    const remaining = { operations:2_000_000 };
    for (const page of document.getPages()) {
        signal?.throwIfAborted();
        const active = new Set<PdfStreamValue>();
        const scannedType3 = new Set<PdfDictValue>();
        const initial:ScanState = { mode:0 };
        function inspectCodes(state: ScanState,strings: readonly PdfValue[],stream: PdfStreamValue,operatorIndex: number) {
            const fontDict=object(state.font);
            if (!isPdfDict(fontDict)) { mapping.unresolved=true; return; }
            let definition=definitions.get(fontDict);
            if (!definition) {
                definition=createPdfFontDefinition(document.objects,state.fontName??'',fontDict,isPdfRef(state.font)?state.font:null);
                definitions.set(fontDict,definition);
            }
            let glyphIndex=0;
            for(const value of strings) {
                if (typeof value!=='string' || !value.length) continue;
                if(value.length>65536 || mapping.inspected>2_000_000) { mapping.unresolved=true; return; }
                const {glyphs}=decodeAndMeasurePdfText(value,definition,metrics);
                for(const glyph of glyphs) {
                    if(!glyph.unicodeMapped || /[\u0000\uFFFE\uFFFF]/u.test(glyph.text)) {
                        if(unmapped.length>=2048) {mapping.unresolved=true;return;}
                        unmapped.push({page:page.pageNumber,...optionalField('stream', streams.get(stream)),operatorIndex,glyphIndex,
                            ...optionalField('font', isPdfRef(state.font)?pdfStructureRefSnapshot(state.font):state.fontName),
                            ...optionalField('code', glyph.sourceHex),source:glyph.mapping});
                    }
                    mapping.inspected++;
                    glyphIndex++;
                }
            }
        }
        function note(current: ScanState, resources: PdfDictValue) {
            const dict = pdfDictFromValue(object(current.font));
            const name = pdfNameValue(dict?.entries.BaseFont) ?? current.fontName ?? '<default>';
            const key = dict ?? 'missing:' + name;
            const found = references.get(key) ?? {
                name, ...optionalField('ref', isPdfRef(current.font) ? pdfStructureRefSnapshot(current.font) : undefined),
                embedded:fontProgram(dict), pages:new Set<number>(),
            };
            found.pages.add(page.pageNumber);
            references.set(key,found);
            if (!dict || pdfNameValue(dict.entries.Subtype) !== 'Type3' || scannedType3.has(dict)) return;
            scannedType3.add(dict);
            const procedures = pdfDictFromValue(value(dict,'CharProcs'));
            for (const raw of Object.values(procedures?.entries ?? {})) {
                const program = object(raw);
                if (isPdfStream(program)) scan(program,pdfDictFromValue(value(dict,'Resources')) ?? resources,{ ...initial });
            }
        }
        function scanForm(form: PdfValue|undefined, resources: PdfDictValue, state: ScanState) {
            if (isPdfStream(form) && pdfNameValue(form.dict.entries.Subtype) === 'Form') scan(form,formResources(form,resources),{ ...state });
        }
        function scanPattern(pattern: PdfValue|undefined, resources: PdfDictValue, state: ScanState) {
            if (isPdfStream(pattern) && pattern.dict.entries.PatternType === 1) {
                const { fillPattern: _fill, strokePattern: _stroke, ...parent } = state;
                scan(pattern,formResources(pattern,resources),parent);
            }
        }
        function scan(stream: PdfStreamValue,resources: PdfDictValue,state: ScanState,stack: ScanState[] = []) {
            if (!isPdfStream(stream) || active.has(stream) || active.size >= 40 || remaining.operations < 0) {
                pagesWithUnreadableContent.add(page.pageNumber);
                return;
            }
            active.add(stream);
            try {
                const bytes = decodePdfStream(stream, document.objects);
                for (const [operatorIndex,{ operator, operands, operandError }] of parsePdfContentStreamAst(bytes).nodes.entries()) {
                    if (--remaining.operations < 0) {
                        pagesWithUnreadableContent.add(page.pageNumber);
                        return;
                    }
                    if (operandError) pagesWithUnreadableContent.add(page.pageNumber);
                    if (operator === 'q') stack.push({ ...state });
                    else if (operator === 'Q') Object.assign(state,stack.pop() ?? initial);
                    else if (operator === 'Tf') {
                        state.fontName = pdfNameValue(operands[0]);
                        setOptionalField(state, 'font', font(resources,state.fontName));
                    } else if (operator === 'Tr' && typeof operands[0]==='number') state.mode = operands[0];
                    else if (operator === 'gs') {
                        const settings = graphics(resources,pdfNameValue(operands[0]));
                        const selected = value(settings,'Font');
                        if (isList(selected)) {
                            setOptionalField(state, 'font', selected[0]);
                            delete state.fontName;
                        }
                        const mask = value(settings,'SMask');
                        scanForm(value(mask,'G'),resources,state);
                    } else if (operator === 'Do') scanForm(value(value(resources,'XObject'),pdfNameValue(operands[0])),resources,state);
                    else if (operator === 'scn' || operator === 'SCN') {
                        const pattern = value(value(resources,'Pattern'),pdfNameValue(operands.at(-1)));
                        if (operator === 'scn') setOptionalField(state, 'fillPattern', pattern);
                        else setOptionalField(state, 'strokePattern', pattern);
                    } else if (['cs','rg','g','k','sc'].includes(operator)) delete state.fillPattern;
                    else if (['CS','RG','G','K','SC'].includes(operator)) delete state.strokePattern;
                    else if (showText.has(operator) && state.mode !== 3) {
                        const operandsForText = operator === 'TJ' ? pdfArrayValue(operands[0]) : operands;
                        if (operandsForText.some(item=>typeof item==='string' && item.length)) {
                            note(state,resources);
                            if(checkUnicode) inspectCodes(state,operandsForText,stream,operatorIndex);
                        }
                        if ([0,2,4,6].includes(state.mode)) scanPattern(state.fillPattern,resources,state);
                        if ([1,2,5,6].includes(state.mode)) scanPattern(state.strokePattern,resources,state);
                    } else {
                        if (fillPaint.has(operator)) scanPattern(state.fillPattern,resources,state);
                        if (strokePaint.has(operator)) scanPattern(state.strokePattern,resources,state);
                    }
                }
            } catch {
                pagesWithUnreadableContent.add(page.pageNumber);
            } finally {
                active.delete(stream);
            }
        }
        const state = { ...initial };
        const stack: ScanState[] = [];
        for (const stream of page.contents) scan(stream,page.resources,state,stack);
        const fields = value(document.catalog,'AcroForm');
        const defaults = isPdfDict(fields) ? value(fields,'DR') : undefined;
        const annots = value(page.dict,'Annots');
        for (const raw of isList(annots) ? annots : []) {
            const annotations = value(object(raw),'AP');
            for (const key of ['N','R','D']) {
                const entry = value(annotations,key);
                const sources = isPdfDict(entry) ? Object.values(entry.entries).map(object) : [entry];
                for (const stream of sources) if (isPdfStream(stream)) {
                    scan(stream,formResources(stream,isPdfDict(defaults) ? defaults : page.resources),{ ...initial });
                }
            }
        }
        await new Promise(resolve => setImmediate(resolve));
    }
    const fonts = [...references.values()].map(({ pages, ...font }) => ({ ...font, pages:[...pages] }));
    return { fonts, pagesWithUnreadableContent:[...pagesWithUnreadableContent],...(checkUnicode?{mapping}:{}) };
}
