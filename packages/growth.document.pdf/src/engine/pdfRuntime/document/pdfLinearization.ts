import type { PdfNameValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from './pdfDocumentModel.js';
import { decodePdfStreamDataWithDiagnostics } from '../filters/pdfFilters.js';
import { isPdfDict, isPdfRef, isPdfStream, objectKey } from '@mokrew/document/pdf/syntax/pdfValues';
import { skipPdfTrivia } from '@mokrew/document/pdf/syntax/objectParser/pdfStreamBoundaries';

const MAX_HINT_BYTES = 32 * 1024 * 1024;
const MAX_SHARED_REFERENCES = 1_000_000;
const hintTables = {
    S: 'sharedObjects', T: 'thumbnails', A: 'threads', E: 'namedDestinations',
    O: 'outlines', V: 'forms', I: 'information', C: 'structure', L: 'pageLabels',
    R: 'renditions', B: 'embeddedFiles',
};

class HintReader {
    declare private readonly bytes: Uint8Array;
    declare private bit: number;
    constructor(bytes: Uint8Array) {
        this.bytes = bytes;
        this.bit = 0;
    }
    get(width: number) {
        if (width > 32 || this.bit + width > this.bytes.length * 8) throw new Error('Truncated or invalid hint table field');
        let value = 0;
        for (let index = 0; index < width; index += 1, this.bit += 1) {
            value = value * 2 + ((this.bytes[this.bit >>> 3]! >>> (7 - (this.bit & 7))) & 1);
        }
        return value;
    }
    row<T>(entries: T[], width: number, assign: (entry: T, value: number) => void) {
        for (const entry of entries) assign(entry, this.get(width));
        this.align();
    }
    align() {
        this.bit = Math.ceil(this.bit / 8) * 8;
    }
}

function readPageHints(bytes: Buffer<ArrayBuffer>, pageCount: number, adjustOffset: (...args: any[]) => any) {
    const reader = new HintReader(bytes);
    const minObjects = reader.get(32);
    const firstPageOffset = adjustOffset(reader.get(32));
    const objectBits = reader.get(16);
    const minPageLength = reader.get(32);
    const pageLengthBits = reader.get(16);
    const minContentOffset = reader.get(32);
    const contentOffsetBits = reader.get(16);
    const minContentLength = reader.get(32);
    const contentLengthBits = reader.get(16);
    const sharedCountBits = reader.get(16);
    const sharedIdBits = reader.get(16);
    const numeratorBits = reader.get(16);
    const sharedDenominator = reader.get(16);
    const pages: {objectCount?:number; byteLength?:number; contentOffset?:number; contentLength?:number; shared?:{group?:number;numerator?:number}[]}[] = Array.from({ length: pageCount }, () => ({}));
    reader.row(pages, objectBits, (page, delta) => { page.objectCount = minObjects + delta; });
    reader.row(pages, pageLengthBits, (page, delta) => { page.byteLength = minPageLength + delta; });
    let totalReferences = 0;
    reader.row(pages, sharedCountBits, (page, count) => {
        totalReferences += count;
        if (totalReferences > MAX_SHARED_REFERENCES) throw new Error('Hint table shared references exceed the decoding budget');
        page.shared = Array.from({ length: count }, () => ({}));
    });
    for (const [width, field] of [[sharedIdBits, 'group'], [numeratorBits, 'numerator']] as const) {
        for (const page of pages) for (const shared of page.shared!) shared[field] = reader.get(width);
        reader.align();
    }
    reader.row(pages, contentOffsetBits, (page, delta) => { page.contentOffset = minContentOffset + delta; });
    reader.row(pages, contentLengthBits, (page, delta) => { page.contentLength = minContentLength + delta; });
    return { firstPageOffset, pages, sharedDenominator };
}

function readSharedHints(bytes: Buffer<ArrayBuffer>, objectCount: number, adjustOffset: (...args: any[]) => any) {
    const reader = new HintReader(bytes);
    const firstObjectNumber = reader.get(32);
    const firstObjectOffset = adjustOffset(reader.get(32));
    const firstPageGroups = reader.get(32);
    const totalGroups = reader.get(32);
    const objectBits = reader.get(16);
    const minLength = reader.get(32);
    const lengthBits = reader.get(16);
    if (totalGroups > objectCount || firstPageGroups > totalGroups) throw new Error('Invalid shared object hint group count');
    const groups: {byteLength?: number; hasSignature?: boolean; signature?: string; objectCount?: number}[] = Array.from({ length: totalGroups }, () => ({}));
    reader.row(groups, lengthBits, (group, delta) => { group.byteLength = minLength + delta; });
    reader.row(groups, 1, (group, present) => { group.hasSignature = Boolean(present); });
    for (const group of groups) {
        if (group.hasSignature) group.signature = Array.from({ length: 4 }, () => reader.get(32).toString(16).padStart(8, '0')).join('');
    }
    reader.row(groups, objectBits, (group, encoded) => { group.objectCount = encoded + 1; });
    return { firstObjectNumber, firstObjectOffset, firstPageGroups, groups };
}

function byteCount(value: unknown): value is number {
    return Number.isSafeInteger(value) && (value as number) >= 0;
}

function hintStream(document: PdfDocumentModel, source: Record<string, any>, offset: number, length: number) {
    if (!source || !byteCount(offset) || !byteCount(length) || length === 0 ||
        length > document.originalBytes.length - offset) throw new Error('Hint stream range is outside the PDF');
    const stream = document.objects.get(objectKey(source.objectNumber, source.generationNumber))?.value;
    if (!isPdfStream(stream)) throw new Error('Hint range does not point to a stream');
    let end = source.objectSpan.endOffset;
    const ref = stream.dict.entries.Length;
    if (isPdfRef(ref)) {
        const lengthSource: Record<string, any> = document.objectSources.get(objectKey(ref.objectNumber, ref.generationNumber))!;
        if (lengthSource?.objectSpan && lengthSource.offset === skipPdfTrivia(document.originalBytes, end)) {
            end = lengthSource.objectSpan.endOffset;
        }
    }
    if (offset + length < end || skipPdfTrivia(document.originalBytes, end) < offset + length) {
        throw new Error('Hint stream length does not agree with its declared byte range');
    }
    const decoded = decodePdfStreamDataWithDiagnostics(stream.data, stream.dict, { limits: { maxDecodedBytes: MAX_HINT_BYTES } });
    if (decoded.unsupportedFilters.length) throw new Error('Hint stream uses an unavailable filter');
    return { bytes: decoded.data, dict: stream.dict.entries };
}

export function readLinearizedHints(document: PdfDocumentModel, byOffset: Map<number, any>, H: any, N: PdfValue | undefined, objectLimit=document.objects.size) {
    const [offset, length, overflowOffset = 0, overflowLength = 0] = H;
    const adjustOffset = (value: number) => value >= offset ? value + length : value;
    const streams = [{ offset, length }, ...(overflowOffset ? [{ offset: overflowOffset, length: overflowLength }] : [])];
    const [primary, ...overflow] = streams.map(range => hintStream(document, byOffset.get(range.offset), range.offset, range.length));
    const bytes = Buffer.concat([primary!.bytes, ...overflow.map(stream => stream.bytes)]);
    if (bytes.length > MAX_HINT_BYTES) throw new Error('Combined hint streams exceed the decoding budget');
    const offsets: Record<string, any> = {};
    for (const [key, description] of Object.entries(hintTables)) {
        const position = primary!.dict[key]!;
        if (position === undefined) continue;
        if (!byteCount(position) || position >= bytes.length) throw new Error('Hint table offset /' + key + ' is outside the decoded stream');
        offsets[description] = position;
    }
    const sharedOffset = offsets.sharedObjects;
    if (sharedOffset === undefined || sharedOffset < 36) throw new Error('Invalid shared object hint table offset');
    const pageHints = readPageHints(bytes.subarray(0, sharedOffset), N as number, adjustOffset);
    const sharedObjectHints = readSharedHints(bytes.subarray(sharedOffset), objectLimit, adjustOffset);
    if (pageHints.pages.some(page => page.shared!.some(shared => shared.group! >= sharedObjectHints.groups.length))) {
        throw new Error('Page hint references an unknown shared object group');
    }

    return { streams, offsets, pageHints, sharedObjectHints };
}

function matchesMainXref(bytes: Buffer,section: Record<string, any>,position: PdfValue | undefined) {
    let expected=section.startOffset;
    if (section.kind==='table') {
        const header=/^xref[\0\t\n\f\r ]+\d+[\0\t\n\f\r ]+\d+[\0\t\n\f\r ]+/u.exec(
            bytes.toString('latin1',expected,Math.min(bytes.length,expected+256)));
        if (!header) return false;
        expected+=header[0].length;
    }
    if (position!>expected) return false;
    for (let i=position as number;i<expected;i++) {
        if (![0,9,10,12,13,32].includes(bytes[i]!)) return false;
    }
    return true;
}

export function inspectPdfLinearization(document: PdfDocumentModel) {
    if (!document.header.span) return undefined;
    const firstOffset = skipPdfTrivia(document.originalBytes, document.header.span.endOffset);
    let parameterKey: any, parameterSource;
    for (const [key, source] of document.objectSources) {
        if (source.kind !== 'in-use' || source.offset !== firstOffset) continue;
        parameterKey = key;
        parameterSource = source;
        break;
    }
    if (!parameterSource) return undefined;
    const parameter = document.objects.get(parameterKey)?.value;
    if (!isPdfDict(parameter)) return undefined;
    const hasMarker=Object.hasOwn(parameter.entries,'Linearized');
    if (!hasMarker && !['L','H','O','E','N','T'].every(key=>Object.hasOwn(parameter.entries,key))) return undefined;
    const { Linearized, L, H, O, E, N, T, P = 0 } = parameter.entries;
    const basic = { version: Linearized, parameterRef: parameterKey.replace(' ', ':'), parameterSpan: parameterSource.valueSpan };
    const fieldSpan = (name: string) => {
        const tokens = document.inspectObjectSyntax(parameterKey)?.tokens ?? [];
        const token = tokens.find(token => token.kind === 'name' &&
            document.originalBytes.toString('latin1', token.span.startOffset, token.span.endOffset) === '/' + name);
        return token?.span ?? basic.parameterSpan;
    };
    const fail = (status: string, field: string, message: string, span = fieldSpan(field)) => ({ ...basic, status, issues: [{ field, span, message }] });
    const syntaxVersion=Math.max(Number(document.header.version)||0,Number((document.resolve(document.catalog?.entries.Version) as PdfNameValue)?.value)||0);
    if (syntaxVersion<1.2) return fail('unavailable','Linearized','Linearized PDF requires PDF 1.2 or later');
    if (!hasMarker) return fail('invalid', 'Linearized', 'Missing linearization format version');
    if (!Number.isFinite(Linearized) || Math.floor(Linearized as number) !== 1) {
        return fail('unavailable', 'Linearized', 'Unsupported linearization format version');
    }
    if (!byteCount(L) || !L) return fail('invalid', 'L', 'Linearized file length must be a positive direct integer');
    if (L !== document.originalBytes.length) return fail('stale', 'L', 'Original linearization length differs from the current file length');
    for (const [field, value] of Object.entries({ L, O, E, N, T, P })) {
        if (!byteCount(value)) return fail('invalid', field, 'Linearization parameter must be a nonnegative integer');
    }
    if ((E! as number) > L || E === 0) return fail('invalid', 'E', 'First-page section ends outside the PDF');
    if ((T! as number) >= L || T === 0) return fail('invalid', 'T', 'Main cross-reference position lies outside the PDF');
    // Table entries start after a subsection header. For a cross-reference
    // stream the target is the object header itself. T may include the
    // immediately preceding whitespace, never arbitrary earlier file data.
    const main=document.xref.revisions.flatMap(revision=>revision.sections)
        .find(section=>section.startOffset>firstOffset && section.startOffset<=L && matchesMainXref(document.originalBytes,section,T));
    if (!main) return fail('invalid','T','Main cross-reference entry is not at the declared position');
    if ((E! as number)>main.startOffset) return fail('invalid','E','First-page section overlaps the main cross-reference section');
    const pages = document.getPages();
    if (N !== pages.length || N === 0) return fail('invalid', 'N', 'Linearized page count differs from the current page tree');
    if ((P! as number) >= N) return fail('invalid', 'P', 'Linearized first page index is outside the page tree');
    const firstPage = pages[P! as number]?.pageRef;
    if (!firstPage || firstPage.objectNumber !== O) return fail('invalid', 'O', 'Linearized first-page object differs from the current page tree');
    if (!Array.isArray(H) || (H.length !== 2 && H.length !== 4) || !H.every(byteCount)) {
        return fail('invalid', 'H', 'Linearization requires one or two hint stream byte ranges');
    }

    const byOffset = new Map([...document.objectSources.values()].filter(source => source.kind === 'in-use').map(source => [source.offset, source]));
    const [offset, length, overflowOffset = 0, overflowLength = 0] = H;
    if (H.length === 4 && (!overflowOffset || !overflowLength || overflowOffset < offset! + length!)) {
        return fail('invalid', 'H', 'Linearization overflow hint range is empty or overlaps the primary stream');
    }
    try {
        const { streams,offsets,pageHints,sharedObjectHints }=readLinearizedHints(document,byOffset,H,N);
        if (sharedObjectHints.groups.length>sharedObjectHints.firstPageGroups) {
            const firstShared=byOffset.get(sharedObjectHints.firstObjectOffset);
            if (firstShared?.objectNumber!==sharedObjectHints.firstObjectNumber)
                throw new Error('Shared object offset does not point to the specified object');
        }
        const firstPageKey = objectKey(firstPage.objectNumber, firstPage.generationNumber);
        const physicalStart = (document.objectSources.get(firstPageKey) as { offset?: number } | undefined)?.offset;
        if (physicalStart!>=(E as number) || physicalStart!+pageHints.pages[0]!.byteLength! !==E) {
            return fail('invalid','E','First-page section boundary disagrees with the page offset hints');
        }
        if (pageHints.firstPageOffset !== physicalStart) {
            throw new Error('First-page hint offset disagrees with the cross-reference position');
        }
        const firstPageObjects = [...byOffset.values()].filter(source => source.offset >= physicalStart! && source.offset < (E))
            .sort((left, right) => left.offset - right.offset)
            .map(source => ({ objectRef: source.objectNumber + ':' + source.generationNumber, offset: source.offset }));
        return {
            ...basic, status: 'valid', expectedLength: L, pageCount: N, mainXrefOffset: T,
            firstPage: { index: P, objectRef: firstPageKey.replace(' ', ':'), startOffset: physicalStart, endOffset: E, objects: firstPageObjects },
            hints: { streams, offsets, pageHints, sharedObjectHints },
            issues: [],
        };
    }
    catch (error) {
        const source = byOffset.get(offset!);
        return fail('invalid', 'H', (error as Error).message, source?.objectSpan);
    }
}

export function retirePdfLinearization(document: PdfDocumentModel, changes: any[]) {
    const linearization = inspectPdfLinearization(document);
    if (linearization?.status !== 'valid') return [];
    const replaced = new Set(changes.map(({ ref }) => ref.objectNumber));
    const offsets = new Set((linearization as Record<string, any>).hints.streams.map((stream: Record<string, unknown>) => stream.offset));
    const sources = [...document.objectSources.entries()].filter(([key, source]) =>
        key.replace(' ', ':') === linearization.parameterRef || offsets.has((source as {offset?: number}).offset));
    if (sources.length !== 1 + offsets.size || sources.some(([key, source]) =>
        replaced.has(source.objectNumber) || document.objectReferences.incoming.has(key))) return [];
    return sources.map(([, source]) => ({ objectNumber: source.objectNumber, generationNumber: source.generationNumber }));
}
