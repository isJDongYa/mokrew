import type { PdfTextState } from '../pdfTypes.js';
import type { PdfArrayValue, PdfDictValue, PdfStreamValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from './pdfDocumentModel.js';
import { parsePdfContentStreamAst } from '../content/pdfContentStream.js';
import { decodePdfStream } from '../content/pdfStreamContexts.js';
import { pdfFontDescriptorForFont, pdfFontFileStreamForDescriptor } from '../font/pdfFontDescriptors.js';
import { pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfDict, isPdfRef, isPdfStream } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfStructureRefSnapshot } from './pdfDocumentStructureHelpers.js';

import { createPdfFontDefinition } from '../font/pdfFontDefinition.js';
import { decodeAndMeasurePdfText } from '../font/pdfTextRun.js';

const showText = new Set(['Tj','TJ',"'",'"']);
const fillPaint = new Set(['f','F','f*','B','B*','b','b*']);
const strokePaint = new Set(['S','s','B','B*','b','b*']);

export async function inspectPdfFontEmbedding(document: PdfDocumentModel, signal: AbortSignal, checkUnicode=false) {
    const definitions=new Map(), streams=new Map(), unmapped: any[]=[];
    const metrics={fontSize:1,horizontalScale:100,charSpacing:0,wordSpacing:0};
    const mapping={inspected:0,unmapped,unresolved:false};
    if(checkUnicode) for(const entry of document.objects.values()) {
        if (isPdfStream(entry.value)) streams.set(entry.value,entry.objectNumber+':'+entry.generationNumber);
    }
    const references = new Map();
    const pagesWithUnreadableContent = new Set();
    const object = (value: unknown) => document.resolve(value);
    const value = (dict: PdfDictValue,key: string | null) => object(dict?.entries[key!]);
    const font = (resources: PdfDictValue,name: string) => (value(resources,'Font') as PdfDictValue)?.entries[name];
    const graphics = (resources: PdfDictValue,name: string | null) => value(value(resources,'ExtGState') as PdfDictValue,name);
    const formResources = (stream: PdfStreamValue,resources: PdfDictValue) => value(stream.dict,'Resources') ?? resources;
    const fontProgram = (raw: unknown) => {
        const dict = object(raw) as PdfDictValue;
        if (pdfNameValue(dict?.entries.Subtype) === 'Type3') return Boolean(Object.keys((value(dict,'CharProcs') as PdfDictValue)?.entries ?? {}).length);
        return Boolean(pdfFontFileStreamForDescriptor(document.objects,pdfFontDescriptorForFont(document.objects,dict as PdfDictValue | null),dict)?.stream?.data.length);
    };
    const remaining = { operations:2_000_000 };
    for (const page of document.getPages()) {
        signal?.throwIfAborted();
        const active = new Set();
        const scannedType3 = new Set();
        const initial = { mode:0, fontName:undefined, font:undefined, fillPattern:undefined, strokePattern:undefined };
        function inspectCodes(state: Record<string, any>,strings: PdfArrayValue,stream: PdfStreamValue,operatorIndex: number) {
            const fontDict=object(state.font);
            if (!isPdfDict(fontDict)) { mapping.unresolved=true; return; }
            let definition=definitions.get(fontDict);
            if (!definition) {
                definition=createPdfFontDefinition(document.objects,state.fontName,fontDict,isPdfRef(state.font)?state.font:null);
                definitions.set(fontDict,definition);
            }
            let glyphIndex=0;
            for(const value of strings) {
                if (typeof value!=='string' || !value.length) continue;
                if(value.length>65536 || mapping.inspected>2_000_000) { mapping.unresolved=true; return; }
                const {glyphs}=decodeAndMeasurePdfText(value,definition,metrics as PdfTextState);
                for(const glyph of glyphs) {
                    if(!glyph.unicodeMapped || /[\u0000\uFFFE\uFFFF]/u.test(glyph.text)) {
                        if(unmapped.length>=2048) {mapping.unresolved=true;return;}
                        unmapped.push({page:page.pageNumber,stream:streams.get(stream),operatorIndex,glyphIndex,
                            font:isPdfRef(state.font)?pdfStructureRefSnapshot(state.font):state.fontName,
                            code:glyph.sourceHex,source:glyph.mapping});
                    }
                    mapping.inspected++;
                    glyphIndex++;
                }
            }
        }
        function note(current: Record<string, unknown>, resources: PdfDictValue) {
            const dict = object(current.font) as PdfDictValue;
            const name = pdfNameValue(dict?.entries.BaseFont) ?? current.fontName ?? '<default>';
            const key = dict ?? 'missing:' + name;
            const found = references.get(key) ?? {
                name, ...(isPdfRef(current.font) ? { ref:pdfStructureRefSnapshot(current.font) } : {}),
                embedded:fontProgram(current.font), pages:new Set(),
            };
            found.pages.add(page.pageNumber);
            references.set(key,found);
            if (pdfNameValue(dict?.entries.Subtype) !== 'Type3' || scannedType3.has(dict)) return;
            scannedType3.add(dict);
            const procedures = value(dict,'CharProcs') as PdfDictValue;
            for (const raw of Object.values(procedures?.entries ?? {})) {
                const program = object(raw);
                if (isPdfStream(program)) scan(program,(value(dict,'Resources') ?? resources) as PdfDictValue,{ ...initial });
            }
        }
        function scanForm(form: Record<string, unknown>, resources: PdfDictValue, state: Record<string, unknown>) {
            if (isPdfStream(form) && pdfNameValue(form.dict.entries.Subtype) === 'Form') scan(form,formResources(form,resources) as PdfDictValue,{ ...state });
        }
        function scanPattern(pattern: Record<string, unknown>, resources: PdfDictValue, state: Record<string, unknown>) {
            if (isPdfStream(pattern) && pattern.dict.entries.PatternType === 1) {
                scan(pattern,formResources(pattern,resources) as PdfDictValue,{ ...state,fillPattern:undefined,strokePattern:undefined });
            }
        }
        function scan(stream: PdfStreamValue,resources: PdfDictValue,state: Record<string, any>,stack: any[] = []) {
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
                        state.font = font(resources,state.fontName);
                    } else if (operator === 'Tr') state.mode = operands[0];
                    else if (operator === 'gs') {
                        const settings = graphics(resources,pdfNameValue(operands[0]));
                        const selected = value(settings as PdfDictValue,'Font');
                        if (Array.isArray(selected)) {
                            state.font = selected[0];
                            state.fontName = undefined;
                        }
                        const mask = value(settings as PdfDictValue,'SMask');
                        scanForm(value(mask as PdfDictValue,'G') as Record<string, any>,resources,state);
                    } else if (operator === 'Do') scanForm(value(value(resources,'XObject') as PdfDictValue,pdfNameValue(operands[0])) as Record<string, any>,resources,state);
                    else if (operator === 'scn' || operator === 'SCN') {
                        const pattern = value(value(resources,'Pattern') as PdfDictValue,pdfNameValue(operands.at(-1)));
                        if (operator === 'scn') state.fillPattern = pattern;
                        else state.strokePattern = pattern;
                    } else if (['cs','rg','g','k','sc'].includes(operator)) state.fillPattern = undefined;
                    else if (['CS','RG','G','K','SC'].includes(operator)) state.strokePattern = undefined;
                    else if (showText.has(operator) && state.mode !== 3) {
                        const operandsForText = operator === 'TJ' ? operands[0] : operands;
                        if (Array.isArray(operandsForText) && operandsForText.some(item=>typeof item==='string' && item.length)) {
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
        const stack: any[] = [];
        for (const stream of page.contents) scan(stream,page.resources,state,stack);
        const fields = value(document.catalog,'AcroForm');
        const defaults = isPdfDict(fields) ? value(fields,'DR') : undefined;
        const annots = value(page.dict,'Annots');
        for (const raw of Array.isArray(annots) ? annots : []) {
            const annotations = value(object(raw) as PdfDictValue,'AP');
            for (const key of ['N','R','D']) {
                const entry = value(annotations as PdfDictValue,key);
                const sources = isPdfDict(entry) ? Object.values(entry.entries).map(object) : [entry];
                for (const stream of sources) if (isPdfStream(stream)) {
                    scan(stream,formResources(stream,isPdfDict(defaults) ? defaults : page.resources) as PdfDictValue,{ ...initial });
                }
            }
        }
        await new Promise(resolve => setImmediate(resolve));
    }
    const fonts = [...references.values()].map(({ pages, ...font }) => ({ ...font, pages:[...pages] }));
    return { fonts, pagesWithUnreadableContent:[...pagesWithUnreadableContent],...(checkUnicode?{mapping}:{}) };
}
