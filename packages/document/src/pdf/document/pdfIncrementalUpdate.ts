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
import { itemAt } from '@mokrew/contracts/field-values';
import type {
  PdfCrossReference, PdfDictValue, PdfDocumentMutation, PdfIndirectObject, PdfKeywordValue, PdfNameValue, PdfRefValue,
  PdfValue,
} from '../syntax/valueTypes.js';
import { createHash } from 'node:crypto';
import { isPdfDict, isPdfName, isPdfRef } from '../syntax/pdfValues.js';
import { encodePdfTextStringHex } from '../syntax/pdfTextString.js';
import { serializePdfNumber } from '../syntax/pdfNumberSyntax.js';
import { effectivePdfVersion } from './pdfVersion.js';

type IncrementalDocument = Parameters<typeof effectivePdfVersion>[0] & {
    originalBytes: Buffer;
    trailer: PdfDictValue;
    objects: ReadonlyMap<string, PdfIndirectObject>;
    xref: Pick<PdfCrossReference, 'entries' | 'revisions'>;
};

type IncrementalProtection = {
    matches(model: unknown): boolean;
    protectObject(model: unknown, ref: { objectNumber: number; generationNumber: number }, value: PdfValue): PdfOutputValue;
    trailer(): Record<string, PdfOutputValue>;
    seal?: (prefix: Buffer[], suffix: Buffer) => Buffer;
};

function escapePdfString(value: string) {
    return value
        .replace(/\\/g, '\\\\')
        .replace(/\(/g, '\\(')
        .replace(/\)/g, '\\)')
        .replace(/\r/g, '\\r')
        .replace(/\n/g, '\\n');
}
function serializePdfName(value: string) {
    return `/${value.replace(/[^A-Za-z0-9_.-]/g, (char) => `#${char.charCodeAt(0).toString(16).toUpperCase().padStart(2, '0')}`)}`;
}
export { serializePdfNumber } from '../syntax/pdfNumberSyntax.js';
// Binary strings in newly written objects need a hexadecimal representation.
// Keep this write-only form out of the parser's PdfValue union.
export type PdfHexBytes = { kind: 'hex-bytes'; data: Buffer };
export type PdfOutputDict = { kind: 'dict'; entries: Record<string, PdfOutputValue>; hexStringKeys?: readonly string[] };
export type PdfOutputValue =
    | null | boolean | number | string | PdfNameValue | PdfRefValue | PdfKeywordValue
    | PdfHexBytes | PdfOutputDict | { kind: 'stream'; dict: PdfOutputDict; data: Buffer }
    | PdfOutputValue[];

function serializePdfValue(value: PdfOutputValue): string | Buffer {
    if (value === null)
        return 'null';
    if (typeof value === 'boolean')
        return value ? 'true' : 'false';
    if (typeof value === 'number')
        return serializePdfNumber(value);
    if (typeof value === 'string')
        return /[^\u0000-\u00ff]/u.test(value)
            ? `<${encodePdfTextStringHex(value)}>`
            : `(${escapePdfString(value)})`;
    if (Array.isArray(value)) {
        return `[${value.map((entry) => serializePdfValue(entry).toString()).join(' ')}]`;
    }
    if (value.kind === 'hex-bytes')
        return '<' + value.data.toString('hex') + '>';
    if (value.kind === 'name')
        return serializePdfName(value.value);
    if (value.kind === 'ref')
        return `${value.objectNumber} ${value.generationNumber} R`;
    if (value.kind === 'dict') {
        return `<< ${Object.entries(value.entries)
            .map(([key, entry]) => {
                const encoded = typeof entry === 'string' && value.hexStringKeys?.includes(key)
                    ? serializePdfValue({ kind:'hex-bytes', data:Buffer.from(entry,'latin1') }) : serializePdfValue(entry);
                return serializePdfName(key) + ' ' + encoded.toString();
            })
            .join(' ')} >>`;
    }
    if (value.kind === 'stream') {
        const entries = { ...value.dict.entries, Length: value.data.byteLength };
        return Buffer.concat([
            Buffer.from(serializePdfValue({ kind: 'dict', entries }).toString(), 'latin1'),
            Buffer.from('\nstream\n', 'latin1'),
            value.data,
            Buffer.from('\nendstream', 'latin1'),
        ]);
    }
    return value.value;
}
function maxObjectNumber(document: IncrementalDocument, mutation: PdfDocumentMutation) {
    const size = document.trailer.entries.Size;
    let max = typeof size === 'number' && Number.isSafeInteger(size) && size > 0 ? size - 1 : 0;
    for (const object of document.objects.values()) {
        max = Math.max(max, object.objectNumber);
    }
    for (const object of mutation.objects) {
        max = Math.max(max, object.ref.objectNumber);
    }
    return max;
}
export function writeObject(ref: PdfRefValue, value: PdfOutputValue) {
    const serialized = serializePdfValue(value);
    return Buffer.concat([
        Buffer.from(`${ref.objectNumber} ${ref.generationNumber} obj\n`, 'latin1'),
        typeof serialized === 'string' ? Buffer.from(serialized, 'latin1') : serialized,
        Buffer.from('\nendobj\n', 'latin1'),
    ]);
}
export function writeTrailerDict(entries: Record<string, PdfOutputValue>) {
    return serializePdfValue({ kind: 'dict', entries }).toString();
}
export function fileIdentifiers(chunks: readonly Buffer[], previous: unknown): PdfHexBytes[] {
    const hash = createHash('sha256');
    for (const chunk of chunks) hash.update(chunk);
    const revision: PdfHexBytes = { kind:'hex-bytes', data:hash.digest().subarray(0,16) };
    const permanent: PdfHexBytes = typeof previous==='string' && previous.length
        ? { kind:'hex-bytes', data:Buffer.from(previous,'latin1') } : revision;
    return [permanent,revision];
}
function requiresPdf2Identifier(catalog: PdfValue | undefined) {
    return isPdfDict(catalog) && isPdfName(catalog.entries.Version) && catalog.entries.Version.value==='2.0';
}
export function createPdfFile(objects: PdfDocumentMutation['objects'], root: PdfRefValue, info?: PdfRefValue, version = '1.7', previousId: string | undefined = undefined) {
    if (!/^(?:1\.[0-7]|2\.0)$/u.test(version)) throw new Error('Unsupported PDF output version');
    const header = Buffer.from('%PDF-' + version + '\n%\xE2\xE3\xCF\xD3\n', 'latin1');
    const chunks = [header];
    const rows = ['0000000000 65535 f \n'];
    let offset = header.byteLength;
    for (const [index, { ref, value }] of objects.entries()) {
        if (ref.objectNumber !== index + 1 || ref.generationNumber !== 0) {
            throw new Error('A new PDF requires sequential generation-zero objects');
        }
        const bytes = writeObject(ref, value);
        chunks.push(bytes);
        rows.push(String(offset).padStart(10, '0') + ' 00000 n \n');
        offset += bytes.byteLength;
    }
    const ids = version==='2.0' || requiresPdf2Identifier(objects[root.objectNumber-1]?.value) || previousId
        ? fileIdentifiers(chunks,previousId) : undefined;
    const entries = { Size: objects.length + 1, Root: root, ...(info ? { Info: info } : {}), ...(ids ? {ID:ids} : {}) };
    chunks.push(Buffer.from(`xref\n0 ${rows.length}\n${rows.join('')}trailer\n${writeTrailerDict(entries)}\nstartxref\n${offset}\n%%EOF\n`, 'latin1'));
    return Buffer.concat(chunks);
}
export function createPdfIncrementalUpdate(document: IncrementalDocument, mutation: PdfDocumentMutation, protection?: IncrementalProtection, currentModel = document) {
    const encrypted = document.trailer.entries.Encrypt !== undefined;
    if (encrypted !== Boolean(protection) || protection && !protection.matches(document)) {
        throw new Error('An encrypted PDF increment requires its authenticated editing context');
    }
    if (protection && ['Encrypt','ID','AuthCode','Prev','Size','XRefStm'].some(key=>Object.hasOwn(mutation.trailerEntries ?? {},key))) {
        throw new Error('An ordinary protected PDF edit cannot change encryption or revision settings');
    }
    const currentRevision = document.xref.revisions[0];
    if (!currentRevision) {
        throw new Error('PDF incremental update requires an existing cross-reference revision');
    }
    const chunks = [document.originalBytes];
    if (!document.originalBytes.subarray(-1).equals(Buffer.from('\n', 'latin1'))) {
        chunks.push(Buffer.from('\n', 'latin1'));
    }
    const xrefEntries: {ref: Pick<PdfRefValue,'objectNumber' | 'generationNumber'>; offset: number; flag: 'n' | 'f'}[] = [];
    let xrefOffset = chunks.reduce((length, chunk) => length + chunk.byteLength, 0);
    for (const object of mutation.objects) {
        const value = protection ? protection.protectObject(currentModel,object.ref,object.value) : object.value;
        const bytes = writeObject(object.ref, value);
        xrefEntries.push({ ref:object.ref, offset:xrefOffset, flag:'n' });
        chunks.push(bytes);
        xrefOffset += bytes.byteLength;
    }
    const first = document.xref.entries.get('0 65535');
    let freeHead = first?.kind === 'free' ? first.nextFreeObjectNumber : 0;
    // A reused number leaves the free list at its current generation. Never
    // leave an in-use object reachable through the free list's head or links.
    const free=new Map<number, Extract<import('../syntax/valueTypes.js').PdfXrefEntry, {kind:'free'}>>();
    const revived=new Set<number>();
    const written=new Set<number>();
    for (const entry of document.xref.entries.values()) if (entry.kind==='free') free.set(entry.objectNumber,entry);
    for (const {ref} of mutation.objects) {
        if (ref.objectNumber<1 || written.has(ref.objectNumber)) throw new Error('Duplicate or invalid PDF object in update');
        written.add(ref.objectNumber);
        const previous=free.get(ref.objectNumber);
        if (!previous) continue;
        if (previous.generationNumber===65535 || previous.generationNumber!==ref.generationNumber)
            throw new Error('Cannot reuse a free PDF object with an invalid generation');
        revived.add(ref.objectNumber);
    }
    const nextFree=(number: number)=>{
        const visited=new Set<number>();
        while (revived.has(number)) {
            if (visited.has(number)) throw new Error('PDF free object list contains a cycle');
            visited.add(number);
            const entry=free.get(number);
            if (!entry) throw new Error('Missing PDF free object entry');
            number=entry.nextFreeObjectNumber;
        }
        return number;
    };
    if (revived.size) {
        freeHead=nextFree(freeHead);
        for (const entry of free.values()) {
            if (!entry.objectNumber || revived.has(entry.objectNumber) || !revived.has(entry.nextFreeObjectNumber)) continue;
            const {objectNumber,generationNumber}=entry;
            xrefEntries.push({ref:{objectNumber,generationNumber},offset:nextFree(entry.nextFreeObjectNumber),flag:'f'});
        }
    }
    for (const { objectNumber, generationNumber } of mutation.freedObjects ?? []) {
        if (written.has(objectNumber) || !document.objects.has(objectNumber+' '+generationNumber)) {
            throw new Error('Cannot free a missing or replaced PDF object');
        }
        written.add(objectNumber);
        xrefEntries.push({
            ref: { objectNumber, generationNumber: Math.min(generationNumber + 1, 65535) },
            offset: freeHead,
            flag: 'f',
        });
        freeHead = objectNumber;
    }
    const xrefRows = [
        `0 1\n${String(freeHead).padStart(10, '0')} 65535 f `,
        ...xrefEntries.sort((left, right) => left.ref.objectNumber-right.ref.objectNumber)
            .map(({ ref:objectRef, offset, flag }) => `${objectRef.objectNumber} 1\n${String(offset).padStart(10, '0')} ${String(objectRef.generationNumber).padStart(5, '0')} ${flag} `),
    ].join('\n');
    const previousId = document.trailer.entries.ID;
    let ids: PdfValue | ReturnType<typeof fileIdentifiers> | undefined = previousId;
    if (!protection) {
        const root = isPdfRef(document.trailer.entries.Root) ? document.trailer.entries.Root : undefined;
        const replacement = mutation.objects.find(({ref})=>ref.objectNumber===root?.objectNumber && ref.generationNumber===root?.generationNumber);
        // Older PDFs may omit the ID pair. Once present, the second
        // identifier names this revision, independently of the PDF version.
        const originals = document.resolve(previousId);
        const permanent=Array.isArray(originals)?document.resolve(originals[0]):undefined;
        if (typeof permanent==='string' && permanent.length || effectivePdfVersion(currentModel)==='2.0' ||
            requiresPdf2Identifier(replacement?.value)) {
            ids = fileIdentifiers(chunks,permanent);
        }
    }
    if (document.trailer.entries.Root === undefined) throw new Error('Missing PDF trailer Root');
    const trailerEntries = {
        Size: maxObjectNumber(document, mutation) + 1,
        Root: document.trailer.entries.Root,
        Prev: currentRevision.startOffset,
        ...(document.trailer.entries.Info ? { Info: document.trailer.entries.Info } : {}),
        ...(ids ? { ID: ids } : {}),
        ...(mutation.trailerEntries ?? {}),
        ...protection?.trailer(),
    };
    const trailer = writeTrailerDict(trailerEntries);
    const suffix = Buffer.from(`\nstartxref\n${xrefOffset}\n%%EOF\n`, 'latin1');
    if (protection?.seal) {
        chunks.push(Buffer.from(`xref\n${xrefRows}\ntrailer\n${trailer.slice(0,-2)}`,'latin1'));
        return protection.seal(chunks,Buffer.concat([Buffer.from(' >>','latin1'),suffix]));
    }
    chunks.push(Buffer.from(`xref\n${xrefRows}\ntrailer\n${trailer}`, 'latin1'),suffix);
    return Buffer.concat(chunks);
}

export function writePdfWithFullCrossReference(objects: readonly {ref: PdfRefValue; value: PdfOutputValue}[], trailer: Record<string, PdfOutputValue>, version = '2.0') {
    if (!/^(?:1\.[0-7]|2\.0)$/u.test(version)) throw new Error('Unsupported PDF output version');
    const header = Buffer.from('%PDF-' + version + '\n%\xE2\xE3\xCF\xD3\n','latin1');
    const chunks = [header];
    const sections = [{first:0, entries:['0000000000 65535 f \n']}];
    let offset = header.length;
    let previous = 0;
    for (const { ref, value } of [...objects].sort((a,b) => a.ref.objectNumber - b.ref.objectNumber)) {
        const { objectNumber, generationNumber } = ref;
        if (!Number.isSafeInteger(objectNumber) || objectNumber <= previous || !Number.isInteger(generationNumber)
            || generationNumber < 0 || generationNumber >= 65535 || offset > 9_999_999_999) throw new Error('Invalid PDF object reference');
        if (objectNumber !== previous + 1) sections.push({first:objectNumber,entries:[]});
        itemAt(sections, sections.length - 1).entries.push(String(offset).padStart(10,'0') + ' ' + String(generationNumber).padStart(5,'0') + ' n \n');
        const bytes = writeObject(ref,value);
        chunks.push(bytes);
        offset += bytes.length;
        previous = objectNumber;
    }
    let xref='xref\n';
    for (const {first,entries} of sections) xref += `${first} ${entries.length}\n${entries.join('')}`;
    chunks.push(Buffer.from(`${xref}trailer\n${writeTrailerDict({...trailer,Size:previous+1})}\nstartxref\n${offset}\n%%EOF\n`,'latin1'));
    return Buffer.concat(chunks);
}
