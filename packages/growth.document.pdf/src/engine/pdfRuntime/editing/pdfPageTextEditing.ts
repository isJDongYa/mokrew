// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/editing/pdfPageTextEditing.mjs
import { readPdfDocumentContentStreamAst, replacePdfContentStreamAstNodes } from '../document/pdfDocumentAst.js';
import { resolvePdfGraphicsStateFont } from '../content/pdfExtGstateAdvancedOperations.js';
import { createPdfFontDefinition } from '../font/pdfFontDefinition.js';
import { decodeAndMeasurePdfText } from '../font/pdfTextRun.js';
import { pdfDictFromValue, pdfDictValue, resolvePdfValue } from '../syntax/pdfValueAccessors.js';
import { isPdfName, isPdfRef, isPdfStream, objectKey } from '../syntax/pdfValues.js';

const TEXT_SHOWING_OPERATORS = new Set(['Tj', 'TJ', "'", '"']);

export function validatePdfReplaceTextCommand(command) {
    if (command.replacements === undefined && typeof command.text !== 'string'
        || command.replacements !== undefined && command.text !== undefined)
        throw new TypeError('Provide either replacement text or a list of text ranges');
    if (command.text?.length > 100_000)
        throw new RangeError('PDF replacement text exceeds 100000 characters');
    if (command.replacements !== undefined && (!Array.isArray(command.replacements) || !command.replacements.length
        || command.replacements.length > 1_000 || command.replacements.some(change => !change
            || !Number.isSafeInteger(change.start) || !Number.isSafeInteger(change.end) || change.start < 0
            || change.end < change.start || typeof change.text !== 'string' || change.text.length > 100_000)))
        throw new RangeError('Select valid PDF replacement ranges');
    const target = command.target;
    if (!target || typeof target !== 'object' || Array.isArray(target))
        throw new TypeError('PDF text replacement target must be an object');
    for (const property of ['streamObjectNumber', 'streamGenerationNumber', 'operatorIndex', 'textOperandIndex']) {
        const value = target[property];
        if (!Number.isSafeInteger(value) || value < 0)
            throw new TypeError(`PDF text replacement target ${property} must be a non-negative integer`);
    }
    if (target.streamObjectNumber < 1)
        throw new RangeError('PDF text replacement stream object number must be positive');
}

export function createPdfPageTextStreamEdits(model, page, commands) {
    if (!page || page.blank)
        throw new Error('PDF existing text cannot be edited on a newly inserted blank page');
    const sources = pageContentSources(model, page);
    const drafts = new Map();
    const stateFor = source => {
        if (drafts.has(source.key)) return drafts.get(source.key);
        const ast = readPdfDocumentContentStreamAst(model, source.stream, { ref: source.ref });
        const state = { source, ast, nodes: [...ast.nodes], modified: false };
        drafts.set(source.key, state);
        return state;
    };
    for (const command of commands) {
        validatePdfReplaceTextCommand(command);
        const target = command.target;
        const key = objectKey(target.streamObjectNumber, target.streamGenerationNumber);
        const source = sources.find((candidate) => candidate.key === key);
        if (!source)
            throw new RangeError('PDF text replacement target is stale or does not belong to the selected page');
        assertPageOwnedContentStream(model, page, source);
        const state = stateFor(source);
        const operation = state.nodes[target.operatorIndex];
        if (!operation || !TEXT_SHOWING_OPERATORS.has(operation.operator))
            throw new RangeError('PDF text replacement target operator is stale or is not a text-showing operator');
        const preceding=sources.filter(candidate=>candidate.index<source.index).map(candidate=>stateFor(candidate).nodes);
        const activeFont=fontAtOperation(model,page,[...preceding,state.nodes.slice(0,target.operatorIndex)]);
        if (!activeFont)
            throw new Error('PDF text replacement target has no active font');
        const font = pageFont(model,page,activeFont);
        const changed = { ...operation, operands: operation.operands.map(value => Array.isArray(value) ? [...value] : value) };
        const operand = textOperand(changed, target.textOperandIndex);
        const encoded = command.replacements === undefined ? encodePdfTextForFont(command.text, font)
            : replaceEncodedTextRanges(operand.values[operand.index], font, command.replacements);
        if (operand.values[operand.index] !== encoded) {
            operand.values[operand.index] = encoded;
            state.nodes[target.operatorIndex] = changed;
            state.modified = true;
        }
    }
    return [...drafts.values()].filter(state => state.modified).map(({ source, ast, nodes }) => ({
        ref: source.ref, ast: replacePdfContentStreamAstNodes(ast, nodes),
    }));
}

export function assertPageOwnedContentStream(model, page, source) {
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
        return !fromKey || !Array.isArray(model.objects.get(fromKey)?.value) || (incoming?.get(fromKey)?.length ?? 0) > 0;
    });
    if (externalReferences.length > 0)
        throw new Error('PDF text replacement is blocked because the content stream is shared outside the selected page');
}

export function encodePdfTextForFont(text, font) {
    const reverse = new Map();
    for (const [hex, value] of font.toUnicode?.entries ?? []) {
        const bytes = hexBytes(hex);
        if (bytes && typeof value === 'string' && value.length > 0)
            addShortestEncoding(reverse, value, bytes);
    }
    for (const [code, value] of font.encoding ?? []) {
        if (Number.isSafeInteger(code) && code >= 0 && code <= 255 && typeof value === 'string' && value.length > 0)
            addShortestEncoding(reverse, value, [code]);
    }
    const tokens = [...reverse.keys()].sort((left, right) => right.length - left.length);
    const output = [];
    for (let offset = 0; offset < text.length;) {
        const token = tokens.find((candidate) => text.startsWith(candidate, offset));
        if (!token)
            throw new Error(`PDF font ${font.displayName || font.resourceName} cannot encode replacement character at offset ${offset}`);
        output.push(...reverse.get(token));
        offset += token.length;
    }
    return Buffer.from(output).toString('latin1');
}

function replaceEncodedTextRanges(encoded, font, replacements) {
    const { text, glyphs } = decodeAndMeasurePdfText(encoded, font, {fontSize:1,horizontalScale:100,charSpacing:0,wordSpacing:0});
    const byteOffsets = new Map([[0,0]]);
    let characters = 0;
    let bytes = 0;
    for (const glyph of glyphs) {
        characters += glyph.text.length;
        bytes += glyph.codeBytes.length;
        byteOffsets.set(characters, bytes);
    }
    let previous = 0;
    let size = text.length;
    const parts = [];
    for (const change of replacements.toSorted((a,b) => a.start-b.start || a.end-b.end)) {
        const {start,end,text:replacement} = change;
        if (start < previous || !byteOffsets.has(start) || !byteOffsets.has(end)) {
            throw new RangeError('PDF replacement ranges must be disjoint and aligned to whole glyphs');
        }
        size += replacement.length - (end - start);
        if (size > 100_000) throw new RangeError('PDF replacement text exceeds 100000 characters');
        const first = byteOffsets.get(start), last = byteOffsets.get(end);
        parts.push(encoded.slice(byteOffsets.get(previous), first),
            text.slice(start, end) === replacement ? encoded.slice(first, last) : encodePdfTextForFont(replacement, font));
        previous = end;
    }
    parts.push(encoded.slice(byteOffsets.get(previous)));
    return parts.join('');
}

export function pageContentSources(model, page) {
    const raw = page.dict.entries.Contents;
    const resolved = resolvePdfValue(model.objects, raw);
    const entries = raw === undefined ? [] : Array.isArray(resolved) ? resolved : [raw];
    const arrayKey = Array.isArray(resolved) && isPdfRef(raw) ? objectKey(raw.objectNumber, raw.generationNumber) : undefined;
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

function pageFont(model, page, {fontName,fontReference}) {
    const fonts = pdfDictFromValue(pdfDictValue(model.objects, page.resources, 'Font'));
    const rawFont = fontReference ?? fonts?.entries[fontName];
    const fontRef = isPdfRef(rawFont) ? rawFont : null;
    const fontDict=pdfDictFromValue(resolvePdfValue(model.objects,rawFont));
    if (!fontDict)
        throw new Error(`PDF text replacement font resource is missing: ${fontName}`);
    return createPdfFontDefinition(model.objects, fontName, fontDict, fontRef);
}

function fontAtOperation(model,page,sources) {
    const states=pdfDictFromValue(pdfDictValue(model.objects,page.resources,'ExtGState'));
    let activeFont;
    const stack = [];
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

function textOperand(operation, textOperandIndex) {
    if (operation.operator === 'TJ') {
        const array = operation.operands.at(-1);
        if (!Array.isArray(array))
            throw new Error('PDF TJ text replacement target has no string array');
        const indexes = array.flatMap((value, index) => typeof value === 'string' ? [index] : []);
        const arrayIndex = indexes[textOperandIndex];
        if (arrayIndex === undefined)
            throw new RangeError('PDF text replacement target string operand is stale');
        return { values: array, index: arrayIndex };
    }
    if (textOperandIndex !== 0)
        throw new RangeError('PDF text replacement target string operand is stale');
    for (let index = operation.operands.length - 1; index >= 0; index -= 1) {
        if (typeof operation.operands[index] === 'string') {
            return { values: operation.operands, index };
        }
    }
    throw new Error('PDF text replacement target has no string operand');
}

function addShortestEncoding(map, text, bytes) {
    const existing = map.get(text);
    if (!existing || bytes.length < existing.length)
        map.set(text, bytes);
}

function hexBytes(value) {
    if (typeof value !== 'string' || value.length === 0 || value.length % 2 !== 0 || !/^[0-9a-f]+$/iu.test(value))
        return undefined;
    return value.match(/../gu).map((pair) => Number.parseInt(pair, 16));
}
