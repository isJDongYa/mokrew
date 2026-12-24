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
import { omitUndefined, itemAt, isList } from '@mokrew/contracts/field-values';
import type { PdfEnvironment } from '../pdfTypes.js';
import type { ParsedPdfPage, PdfTextEditTarget, PdfFontDefinition, PdfPageModel, PdfContentStreamAst, PdfContentAstNode } from '../pdfTypes.js';
import type { PdfIndirectObject, PdfRefValue, PdfStreamValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { readPdfDocumentContentStreamAst, replacePdfContentStreamAstNodes } from '../document/pdfDocumentAst.js';
import { interpretPdfPage } from '../content/pdfPageInterpreter.js';
import { createParsedPdfDocumentFromModel } from '../document/pdfParsedDocument.js';
import { resolvePdfGraphicsStateFont } from '../content/pdfExtGstateAdvancedOperations.js';
import { createPdfFontDefinition } from '../font/pdfFontDefinition.js';
import { decodeAndMeasurePdfText, pdfNativeTextEditRestriction } from '../font/pdfTextRun.js';
import { pdfDictFromValue, pdfDictValue, resolvePdfValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfName, isPdfRef, isPdfStream, objectKey } from '@mokrew/document/pdf/syntax/pdfValues';

const TEXT_SHOWING_OPERATORS = new Set(['Tj', 'TJ', "'", '"']);

type Change = {start:number; end:number; text:string};
export type TextReplacement = {
    pageNumber:number;
    target:PdfTextEditTarget;
    flow?:'preserve-position' | 'inline';
} & ({text:string; replacements?:never} | {text?:never; replacements:Change[]});
type ObservedRun = Parameters<NonNullable<Parameters<typeof interpretPdfPage>[8]>>[0];
type PageSource = ReturnType<typeof pageContentSources>[number];
type Program = ReturnType<typeof readPdfDocumentContentStreamAst>;
type ActiveFont = {fontName:string; fontReference?:PdfRefValue};
type Draft = {source:PageSource; ast:Program; nodes:Program['nodes'][number][]; removed:Set<number>; modified:boolean};

export function validatePdfReplaceTextCommand(command: TextReplacement & {kind?:string; start?:number; end?:number}) {
    if (command.kind === 'pdf.replaceText' && (command.start !== undefined || command.end !== undefined)) {
        throw new TypeError('局部替换请在 replacements 中提供 start、end 和 text，避免覆盖整段文字。');
    }
    if (command.flow !== undefined && !['preserve-position','inline'].includes(command.flow))
        throw new TypeError('请选择原位替换或行内续排。');
    if (command.replacements === undefined && typeof command.text !== 'string'
        || command.replacements !== undefined && command.text !== undefined)
        throw new TypeError('Provide either replacement text or a list of text ranges');
    if (command.text && command.text.length > 100_000)
        throw new RangeError('PDF replacement text exceeds 100000 characters');
    if (command.replacements !== undefined && (!isList(command.replacements) || !command.replacements.length
        || command.replacements.length > 1_000 || command.replacements.some(change => !change
            || !Number.isSafeInteger(change.start) || !Number.isSafeInteger(change.end) || change.start < 0
            || change.end < change.start || typeof change.text !== 'string' || change.text.length > 100_000)))
        throw new RangeError('Select valid PDF replacement ranges');
    const target = command.target;
    if (!target || typeof target !== 'object' || isList(target))
        throw new TypeError('PDF text replacement target must be an object');
    for (const property of ['streamObjectNumber', 'streamGenerationNumber', 'operatorIndex', 'textOperandIndex'] as const) {
        const value = target[property];
        if (!Number.isSafeInteger(value) || value < 0)
            throw new TypeError(`PDF text replacement target ${property} must be a non-negative integer`);
    }
    if (target.streamObjectNumber < 1)
        throw new RangeError('PDF text replacement stream object number must be positive');
}

function measurableSources(model: PdfDocumentModel, page: ParsedPdfPage, environmentBonds: PdfEnvironment | undefined) {
    const runs = new Map<string,ObservedRun | null>();
    const columns = new Map<PdfFontDefinition,Map<string,number[] | null>>();
    const key = (object:number,generation:number,operator:number,operand:number)=>[object,generation,operator,operand].join('/');
    interpretPdfPage('replace-text.pdf',createParsedPdfDocumentFromModel(model),page,undefined,environmentBonds,
        undefined,undefined,undefined,run=>{
            const id=key(run.stream.objectNumber,run.stream.generationNumber,run.operatorIndex,run.textOperandIndex);
            if (run.decoded.vertical && run.font.predefinedCMap==='Identity-V') {
                // A collection CMap can map several horizontal and vertical
                // forms to the same scalar. Reuse proven codes in this font.
                const seen=columns.get(run.font)??new Map<string,number[] | null>();
                for(const glyph of run.decoded.glyphs){
                    if(!glyph.unicodeMapped||glyph.conflict||glyph.codeBytes.length!==2)continue;
                    const code=seen.get(glyph.text);
                    if(code===undefined)seen.set(glyph.text,glyph.codeBytes);
                    else if(code && (code[0]!==glyph.codeBytes[0] || code[1]!==glyph.codeBytes[1]))seen.set(glyph.text,null);
                }
                columns.set(run.font,seen);
            }
            runs.set(id,runs.has(id) ? null : run);
        });
    return (target: PdfTextEditTarget)=>{
        const run=runs.get(key(target.streamObjectNumber,target.streamGenerationNumber,target.operatorIndex,target.textOperandIndex));
        if (!run) throw new Error('此位置没有唯一的可编辑原生文字，请检查共享内容、识别层或文字对象。');
        const restriction=pdfNativeTextEditRestriction(run.font,run.decoded,run.textState.renderingMode);
        // A direct substitution between existing Type 3 CharProcs is distinct
        // from opening a general text input or reflowing custom glyph drawings.
        const exactType3=restriction==='type3' && run.decoded.glyphs.every(g=>{
            const name=run.font.encodingGlyphNames?.get(g.code);
            return g.unicodeMapped && name!==undefined && run.font.type3CharProcs?.has(name);
        });
        if (restriction && !exactType3) throw new Error('此原生文字不支持直接替换（'+restriction+'），请保留原文或选择受支持的文字对象。');
        if(run.decoded.vertical)return {...run,font:omitUndefined({...run.font,verticalCodes:columns.get(run.font)})};
        return run;
    };
}

// TJ displacements are subtracted from the text-space position, in thousandths
// of the font size. Keep each unselected suffix at its original origin.
function fixedPositionParts(encoded: string, run: ObservedRun, command: TextReplacement) {
    const {font,textState,decoded} = run;
    const ranges = command.replacements ?? [{start:0,end:decoded.text.length,text:command.text}];
    const parts: (string | number)[] = [];
    replaceEncodedTextRanges(encoded,font,ranges,(prefix,before,after: string,selection)=>{
        const direction=decoded.vertical?-1:1;
        const measure = (codes: string) => direction*decodeAndMeasurePdfText(codes,font,textState).advance;
        const difference = measure(after) - measure(before);
        if (!Number.isFinite(difference)) throw new Error('无法确定替换后的文字宽度。');
        if (difference > .01) {
            const {start,end}=selection;
            const available=measure(before),required=available+difference;
            let next=start,advance=0;
            const glyphs=decodeAndMeasurePdfText(after,font,textState).glyphs;
            for(const glyph of glyphs) {
                advance+=direction*glyph.advance;
                if(advance>available+.01) break;
                next+=glyph.text.length;
            }
            const conflict={page:command.pageNumber,start,end,firstOverflow:next,unit:'UTF-16',available,required,excess:difference,
                flow:'preserve-position',alternatives:['shorten','inline']};
            const label=(n: number)=>Number(n.toFixed(2));
            throw Object.assign(new RangeError('原位替换会覆盖相邻文字。第 '+command.pageNumber+' 页，范围 '+start+'–'+end+
                '，字符位置 '+next+' 起超出。需要 '+label(required)+' pt，可用 '+label(available)+' pt，多出 '+label(difference)+
                ' pt。请缩短内容或选择行内续排。'),{code:'PDF_TEXT_COLLISION',conflict});
        }
        parts.push(prefix+after);
        if (Math.abs(difference)>.000001) parts.push(direction*difference*1000/textState.fontSize/(decoded.vertical?1:textState.horizontalScale/100));
    }, suffix=>{
        if (suffix) parts.push(suffix);
    });
    return parts;
}

export function createPdfPageTextStreamEdits(model: PdfDocumentModel, page: ParsedPdfPage, commands: readonly TextReplacement[], environmentBonds: PdfEnvironment | undefined) {
    if (!page || page.blank)
        throw new Error('PDF existing text cannot be edited on a newly inserted blank page');
    const sources = pageContentSources(model, page);
    for (const command of commands) {
        validatePdfReplaceTextCommand(command);
        const {streamObjectNumber,streamGenerationNumber}=command.target;
        const key=objectKey(streamObjectNumber,streamGenerationNumber);
        const owned=sources.filter(source=>source.key===key);
        if (owned.length>1) throw new Error('Cannot replace text in a repeated content stream without isolating its occurrence');
        if (owned.length) assertPageOwnedContentStream(model,page,itemAt(owned, 0));
    }
    return textProgramChanges(model,page,commands,environmentBonds,sources);
}

// A Form can use its caller's font and text state. Only offer occurrence
// editing when the program supplies a local font before each text run.
export function pdfLocalFormTextProgram(objects: Map<string, PdfIndirectObject>,stream: PdfStreamValue,ast: PdfContentStreamAst) {
    const resources=pdfDictFromValue(resolvePdfValue(objects,stream.dict.entries.Resources));
    const fonts=pdfDictFromValue(pdfDictValue(objects,resources,'Font'));
    if (!fonts || ast.opaque || stream.dict.entries.OC || stream.dict.entries.Group) return false;
    // Tf belongs to the graphics state. A BT/ET pair resets the two text
    // matrices, but can use a font installed by a preceding text object.
    let local=false,inside=false,shows=0;
    const states: boolean[]=[];
    for (const node of ast.nodes) {
        if (!node.supported || node.operandError) return false;
        switch(node.operator) {
            case 'q': if(inside)return false; states.push(local);break;
            case 'Q': if(inside||!states.length)return false; local=states.pop() ?? false;break;
            case 'BT': if(inside)return false; inside=true;break;
            case 'ET': if(!inside)return false; inside=false;break;
            case 'Tf': {
                const [name,size]=node.operands;
                if(!inside||!isPdfName(name)||typeof size!=='number'||!(size>0)||!Number.isFinite(size)
                    || !pdfDictFromValue(resolvePdfValue(objects,fonts.entries[name.value])))return false;
                local=true;break;
            }
            case 'Tj': case 'TJ':
                if(!inside||!local)return false;
                shows++;break;
            // Simple painted geometry has no influence on the selected text
            // program. Clips, external graphics states and calls stay excluded.
            case 'm': case 'l': case 'c': case 'v': case 'y': case 'h': case 're':
            case 'n': case 'S': case 's': case 'f': case 'F': case 'f*':
            case 'B': case 'B*': case 'b': case 'b*':
                if(inside)return false;
                break;
            case 'rg': case 'g': case 'k': case 'RG': case 'G': case 'K': case 'cm':
            case 'Tm': case 'Td': case 'TD': case 'T*': case 'TL': case 'Tw': case 'Tc': case 'Ts': case 'Tz':
                break;
            default: return false;
        }
    }
    return !inside && !states.length && shows>0;
}

// Measure and encode using the same text interpreter as page edits. This
// private view supplies the Form's resources and never writes its source ref.
// The caller installs the resulting program only on a newly allocated Form.
export function isolatedFormTextNodes(model: PdfDocumentModel,page: ParsedPdfPage,ref: PdfRefValue,ast: Program,command: TextReplacement,environmentBonds: PdfEnvironment | undefined) {
    const form=model.resolve(ref);
    if (!command.target.formText) throw new Error('PDF 文字调用路径已失效或无法安全分离');
    const {leaf}=command.target.formText;
    validatePdfReplaceTextCommand({...command,target:leaf});
    if (!isPdfStream(form) || !pdfLocalFormTextProgram(model.objects,form,ast) ||
        leaf.streamObjectNumber!==ref.objectNumber || leaf.streamGenerationNumber!==ref.generationNumber ||
        !leaf.nodeId || ast.nodes[leaf.operatorIndex]?.meta?.nodeId!==leaf.nodeId ||
        command.target.textOperandIndex!==leaf.textOperandIndex)
        throw new Error('当前 Form 文字需要完整的本地字体和调用路径。');
    const resources=pdfDictFromValue(model.resolve(form.dict.entries.Resources));
    if (!resources) throw new Error('PDF 文字调用路径已失效或无法安全分离');
    const {Annots,...entries}=page.dict.entries;
    const local={...page,resources,contents:[form],dict:{...page.dict,entries:{...entries,Contents:ref}}};
    const changes=textProgramChanges(model,local,[{...command,target:leaf}],environmentBonds,pageContentSources(model,local));
    return changes[0]?.ast.nodes;
}

function textProgramChanges(model: PdfDocumentModel,page: ParsedPdfPage,commands: readonly TextReplacement[],environmentBonds: PdfEnvironment | undefined,sources: PageSource[]) {
    const drafts = new Map<string,Draft>();
    let lookup: ReturnType<typeof measurableSources> | undefined;
    const stateFor = (source: PageSource) => {
        const existing = drafts.get(source.key);
        if (existing) return existing;
        const ast = readPdfDocumentContentStreamAst(model, source.stream, { ref: source.ref });
        const state = { source, ast, nodes: [...ast.nodes], removed: new Set<number>(), modified: false };
        drafts.set(source.key, state);
        return state;
    };
    for (const command of commands) {
        const target = command.target;
        const key = objectKey(target.streamObjectNumber, target.streamGenerationNumber);
        const source = sources.find((candidate) => candidate.key === key);
        if (!source)
            throw new RangeError('PDF text replacement target is stale or does not belong to the selected page');
        const state = stateFor(source);
        const operation = state.nodes[target.operatorIndex];
        if (!operation || !TEXT_SHOWING_OPERATORS.has(operation.operator))
            throw new RangeError('PDF text replacement target operator is stale or is not a text-showing operator');
        const preceding=sources.filter(candidate=>candidate.index<source.index).map(candidate=>stateFor(candidate).nodes);
        const activeFont=fontAtOperation(model,page,[...preceding,state.nodes.slice(0,target.operatorIndex)]);
        if (!activeFont)
            throw new Error('PDF text replacement target has no active font');
        const font = pageFont(model,page,activeFont);
        const changed = { ...operation, operands: operation.operands.map(value => isList(value) ? [...value] : value) };
        const operand = textOperand(changed, target.textOperandIndex);
        lookup ??= measurableSources(model,page,environmentBonds);
        const run=lookup(target);
        if (command.flow === 'preserve-position') {
            if (!['Tj','TJ'].includes(operation.operator)) throw new Error('换行显示指令暂不支持原位替换。');
            if (!(run.textState.fontSize>0) || !(run.textState.horizontalScale>0)) throw new Error('无法确定此文字的原生水平推进量。');
            const original = operand.text;
            const parts = fixedPositionParts(original,run,command);
            if (parts.filter(item=>typeof item==='string').join('') === original) continue;
            if (operation.operator === 'TJ') operand.values.splice(operand.index,1,...parts);
            else { changed.operator='TJ'; changed.operands=[parts]; }
            state.nodes[target.operatorIndex]=changed;
            state.modified=true;
            continue;
        }
        const encodingFont=run.decoded.vertical ? run.font : font;
        const encoded = command.replacements === undefined ? encodePdfTextForFont(command.text, encodingFont)
            : replaceEncodedTextRanges(operand.text, encodingFont, command.replacements);
        if (operand.values[operand.index] !== encoded) {
            operand.values[operand.index] = encoded;
            state.nodes[target.operatorIndex] = changed;
            // Keep operand indexes stable through the whole batch. A plain
            // Tj with no bytes left has no state change. TJ displacements,
            // line advances and spacing in the quote operators must survive.
            if (operation.operator === 'Tj' && encoded === '') state.removed.add(target.operatorIndex);
            else state.removed.delete(target.operatorIndex);
            state.modified = true;
        }
    }
    return [...drafts.values()].filter(state => state.modified).map(({ source, ast, nodes, removed }) => ({
        ref: source.ref, ast: replacePdfContentStreamAstNodes(ast, nodes.filter((_: unknown,index: number) => !removed.has(index))),
    }));
}

export function assertPageOwnedContentStream(model: Pick<PdfDocumentModel, "objects" | "objectReferences">, page: ParsedPdfPage, source: { index: number; ref: PdfRefValue; key: string; arrayKey: string | undefined; stream: PdfStreamValue; }) {
    if (!isPdfRef(page.pageRef))
        throw new Error('PDF existing text editing requires an indirect page object');
    const pageKey = objectKey(page.pageRef.objectNumber, page.pageRef.generationNumber);
    const incoming = model.objectReferences?.incoming;
    const owningArray = source.arrayKey && (incoming?.get(source.arrayKey) ?? []).every(({ fromKey }) => fromKey === pageKey)
        ? source.arrayKey : undefined;
    const externalReferences = (incoming?.get(source.key) ?? []).filter(({ fromKey }) => {
        if (fromKey === pageKey || fromKey === owningArray) return false;
        // Appending content can replace a previously indirect /Contents array with a direct array.
        // An ownerless array retained in the source bytes no longer shares its content with another page.
        return !fromKey || !isList(model.objects.get(fromKey)?.value) || (incoming?.get(fromKey)?.length ?? 0) > 0;
    });
    if (externalReferences.length > 0)
        throw new Error('PDF text replacement is blocked because the content stream is shared outside the selected page');
}

export function encodePdfTextForFont(text: string, font: PdfFontDefinition) {
    return makePdfTextEncoder(font)(text);
}

export function makePdfTextEncoder(font: PdfFontDefinition) {
    const reverse = new Map<string,number[]>();
    for (const [hex, value] of font.toUnicode?.entries ?? []) {
        const bytes = hexBytes(hex);
        if (bytes && !font.toUnicode?.conflict?.(hex) && typeof value === 'string' && value.length > 0)
            addShortestEncoding(reverse, value, bytes);
    }
    // A Type 0 code is a CMap code, never a byte in the default WinAnsi table.
    for (const [code, value] of font.subtype==='Type0' ? [] : font.encoding ?? []) {
        if (!Number.isSafeInteger(code) || code<0 || code>255 || typeof value!=='string' || !value.length) continue;
        const hex=code.toString(16).toUpperCase().padStart(2,'0');
        const actual=font.toUnicode?.get(hex);
        if (!font.toUnicode?.conflict?.(hex) && (actual===undefined || actual===value)) addShortestEncoding(reverse,value,[code]);
    }
    for (const [text,bytes] of font.verticalCodes??[]) {
        if(bytes)reverse.set(text,bytes);
        else reverse.delete(text);
    }
    const lengths = [...new Set([...Array.from(reverse.keys(),key=>key.length),...(font.toUnicode?.rangeLengths ?? [])])].sort((a,b)=>b-a);
    return (text: string)=>encodeTokens(text,font,reverse,lengths);
}

function encodeTokens(text: string,font: PdfFontDefinition,reverse: Map<string, number[]>,lengths: number[]) {
    const output: number[] = [];
    const missing: { start: number; end: number; unicode: string; }[]=[];
    for (let offset = 0; offset < text.length;) {
        let token: string | undefined;
        for (const length of lengths) {
            if (length > text.length-offset) continue;
            const candidate = text.slice(offset,offset+length);
            if (font.verticalCodes) {
                if (font.verticalCodes.get(candidate)) { token=candidate; break; }
                continue;
            }
            for (const hex of font.toUnicode?.rangeSources?.(candidate) ?? []) {
                const bytes=hexBytes(hex);
                if (bytes && !font.toUnicode?.conflict?.(hex)) addShortestEncoding(reverse,candidate,bytes);
            }
            if (reverse.has(candidate)) { token=candidate; break; }
        }
        if (!token) {
            const cp=text.codePointAt(offset);
            if (cp===undefined) break;
            const end=offset+(cp>0xFFFF?2:1);
            missing.push({start:offset,end,unicode:'U+'+cp.toString(16).toUpperCase().padStart(4,'0')});
            offset=end;
            continue;
        }
        const bytes=reverse.get(token);
        if (!bytes) throw new Error('PDF replacement token has no mapped bytes');
        output.push(...bytes);
        offset += token.length;
    }
    if (missing.length) {
        const label=missing.slice(0,12).map(g=>'offset '+g.start+' ('+g.unicode+')').join('、');
        const count=missing.length>12?' 等 '+missing.length+' 处':'';
        throw Object.assign(new Error('PDF font '+(font.displayName||font.resourceName)+
            ' cannot encode replacement character at '+label+count+'。请保留草稿或选择可嵌入的替代字体。'),
            {code:'PDF_FONT_UNENCODABLE',unit:'UTF-16',missing});
    }
    if (font.subtype==='Type3' && output.some(code=>!font.type3CharProcs?.has(font.encodingGlyphNames?.get(code) ?? ''))) {
        throw Object.assign(new Error('Type3 字体缺少替换字符的 CharProc，无法修改原生文字。'),
            {code:'PDF_FONT_MISSING_GLYPH'});
    }
    const encoded=Buffer.from(output).toString('latin1');
    if (encoded && (font.toUnicode || font.fontSource==='embedded')) {
        const decoded=decodeAndMeasurePdfText(encoded,font,{fontSize:1,horizontalScale:100,charSpacing:0,wordSpacing:0});
        if (font.toUnicode && (decoded.text!==text || decoded.glyphs.some(g=>!g.unicodeMapped || g.conflict)))
            throw Object.assign(new Error('PDF font cannot encode replacement text without changing its Unicode mapping.'),
                {code:'PDF_FONT_UNENCODABLE'});
        // A reversible ToUnicode entry does not prove that the embedded
        // program contains the referenced glyph, especially with CIDToGIDMap.
        if (font.fontSource==='embedded' && (font.trueTypeFont || font.cffFont)) {
            let start=0;
            for(const glyph of decoded.glyphs) {
                const end=start+glyph.text.length;
                const gid=font.trueTypeFont ? glyph.glyphIndex : glyph.cffGlyphIndex;
                if (glyph.text.trim() && (gid == null || gid<=0 || (font.trueTypeFont && font.trueTypeFont.advanceWidth?.(gid)==null))) {
                    missing.push({start,end,unicode:'U+'+(glyph.text.codePointAt(0) ?? 0).toString(16).toUpperCase().padStart(4,'0')});
                }
                start=end;
            }
            if(missing.length) throw Object.assign(new Error('PDF font cannot encode missing glyphs '+
                missing.slice(0,12).map(g=>'offset '+g.start+' ('+g.unicode+')').join('、')+'。请保留草稿或选择可嵌入的替代字体。'),
                {code:'PDF_FONT_MISSING_GLYPH',unit:'UTF-16',missing});
        }
    }
    return encoded;
}

function replaceEncodedTextRanges(encoded: string, font: PdfFontDefinition, replacements: readonly Change[],
    visit?: (prefix:string, before:string, after:string, selection:Change) => void, tail?: (suffix:string) => void) {
    const { text, glyphs } = decodeAndMeasurePdfText(encoded, font, {fontSize:1,horizontalScale:100,charSpacing:0,wordSpacing:0});
    const byteOffsets = new Map([[0,0]]);
    const boundaries = new Set(Array.from(new Intl.Segmenter('und',{granularity:'grapheme'}).segment(text),part=>part.index));
    boundaries.add(text.length);
    let characters = 0;
    let bytes = 0;
    for (const glyph of glyphs) {
        characters += glyph.text.length;
        bytes += glyph.codeBytes.length;
        byteOffsets.set(characters, bytes);
    }
    let previous = 0;
    let size = text.length;
    const parts: string[] = [];
    for (const change of replacements.toSorted((a,b) => a.start-b.start || a.end-b.end)) {
        const {start,end,text:replacement} = change;
        if (start < previous || !byteOffsets.has(start) || !byteOffsets.has(end) || !boundaries.has(start) || !boundaries.has(end)) {
            throw new RangeError('PDF replacement ranges must be disjoint and aligned to whole glyphs');
        }
        size += replacement.length - (end - start);
        if (size > 100_000) throw new RangeError('PDF replacement text exceeds 100000 characters');
        const first = byteOffsets.get(start), last = byteOffsets.get(end);
        const prefix = encoded.slice(byteOffsets.get(previous), first);
        const before = encoded.slice(first, last);
        const after = text.slice(start,end)===replacement ? before : encodePdfTextForFont(replacement,font);
        visit?.(prefix,before,after,change);
        parts.push(prefix,after);
        previous = end;
    }
    const suffix = encoded.slice(byteOffsets.get(previous));
    tail?.(suffix);
    parts.push(suffix);
    return parts.join('');
}

export function pageContentSources(model: Pick<PdfDocumentModel,"objects">, page: ParsedPdfPage) {
    const raw = page.dict.entries.Contents;
    const resolved = resolvePdfValue(model.objects, raw);
    const entries = raw === undefined ? [] : isList(resolved) ? resolved : [raw];
    const arrayKey = isList(resolved) && isPdfRef(raw) ? objectKey(raw.objectNumber, raw.generationNumber) : undefined;
    return entries.flatMap((entry, index) => {
        if (!isPdfRef(entry))
            return [];
        const value = resolvePdfValue(model.objects, entry);
        return isPdfStream(value) ? [{
            index,
            ref: entry,
            key: objectKey(entry.objectNumber, entry.generationNumber),
            arrayKey,
            stream: value,
        }] : [];
    });
}

function pageFont(model: PdfDocumentModel, page: PdfPageModel, {fontName,fontReference}: ActiveFont) {
    const fonts = pdfDictFromValue(pdfDictValue(model.objects, page.resources, 'Font'));
    const rawFont = fontReference ?? fonts?.entries[fontName];
    const fontRef = isPdfRef(rawFont) ? rawFont : null;
    const fontDict=pdfDictFromValue(resolvePdfValue(model.objects,rawFont));
    if (!fontDict)
        throw new Error(`PDF text replacement font resource is missing: ${fontName}`);
    return createPdfFontDefinition(model.objects, fontName, fontDict, fontRef);
}

function fontAtOperation(model: PdfDocumentModel,page: PdfPageModel,sources: readonly (readonly PdfContentAstNode[])[]) {
    const states=pdfDictFromValue(pdfDictValue(model.objects,page.resources,'ExtGState'));
    let activeFont:ActiveFont | undefined;
    const stack:(ActiveFont | undefined)[] = [];
    for (const nodes of sources) for (const operation of nodes) {
        if (operation.operator === 'q')
            stack.push(activeFont);
        else if (operation.operator === 'Q' && stack.length)
            activeFont=stack.pop();
        else if (operation.operator === 'Tf') {
            const candidate = operation.operands.at(-2);
            if (isPdfName(candidate))
                activeFont={fontName:candidate.value};
        } else if (operation.operator==='gs' && states) {
            const state=operation.operands.at(-1);
            const dictionary=isPdfName(state) && pdfDictFromValue(pdfDictValue(model.objects,states,state.value));
            if (dictionary) activeFont=resolvePdfGraphicsStateFont(model.objects,dictionary) ?? activeFont;
        }
    }
    return activeFont;
}

function textOperand(operation: {operator:string; operands:PdfValue[]}, textOperandIndex: number) {
    if (operation.operator === 'TJ') {
        const array = operation.operands.at(-1);
        if (!isList(array))
            throw new Error('PDF TJ text replacement target has no string array');
        const indexes = array.flatMap((value, index) => typeof value === 'string' ? [index] : []);
        const arrayIndex = indexes[textOperandIndex];
        const text = arrayIndex===undefined ? undefined : array[arrayIndex];
        if (arrayIndex === undefined || typeof text!=='string')
            throw new RangeError('PDF text replacement target string operand is stale');
        return { values: array, index: arrayIndex, text };
    }
    if (textOperandIndex !== 0)
        throw new RangeError('PDF text replacement target string operand is stale');
    for (let index = operation.operands.length - 1; index >= 0; index -= 1) {
        const text=operation.operands[index];
        if (typeof text === 'string') {
            return { values: operation.operands, index, text };
        }
    }
    throw new Error('PDF text replacement target has no string operand');
}

function addShortestEncoding(map: Map<string, number[]>, text: string, bytes: number[]) {
    const existing = map.get(text);
    if (!existing || bytes.length < existing.length)
        map.set(text, bytes);
}

function hexBytes(value: string) {
    if (typeof value !== 'string' || value.length === 0 || value.length % 2 !== 0 || !/^[0-9a-f]+$/iu.test(value))
        return undefined;
    return (value.match(/../gu) ?? []).map((pair) => Number.parseInt(pair, 16));
}
