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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import type { OfficePackage } from '../ooxml/officeTypes.js';
import type { OoxmlArchiveReadLimits, OoxmlEntrySource, ResolvedOoxmlArchiveReadLimits } from '../ooxml/types.js';
import { strFromU8, strToU8, unzipSync, inflateSync, Zip, ZipDeflate, zipSync } from 'fflate';
import { activeOoxmlBudget } from '../readBudget.js';
export { withOoxmlReadBudget, withOoxmlReadBudgetAsync, type OoxmlReadLimits } from '../readBudget.js';
import { packItemKey, packPiece, assertPackPartHierarchy } from './packIri.js';
export { packItemKey } from './packIri.js';
import { createHash } from 'node:crypto';
import { constants, crc32, deflateRawSync, inflateRawSync } from 'node:zlib';
import { normalizePartPath } from '../projection/pathUtils.js';
import { decodeOoxmlXmlSource } from '../ooxml/xmlAst.js';
import { zipCompressedPayload, zipDirectory } from './zipCentralDirectory.js';
// Only verified, whole ZIP members from this process are eligible. Weak keys
// let the original archive go with its session. Check both digests again at
// output because callers can hold mutable views of either byte sequence.
interface CachedMember {part: string; original: string; packed: string; member: CompressedPart}
const payloadCache = new WeakMap<Uint8Array, CachedMember>();
const sha256 = (bytes: Uint8Array) => createHash('sha256').update(bytes).digest('hex');
const largePart = 16 * 1024 * 1024;
const DEFAULT_ARCHIVE_LIMITS: Readonly<ResolvedOoxmlArchiveReadLimits> = Object.freeze({
    maxEntries: 20_000,
    maxCompressedBytes: 512 * 1024 * 1024,
    maxPartUncompressedBytes: 256 * 1024 * 1024,
    maxTotalUncompressedBytes: 1024 * 1024 * 1024,
    maxCompressionRatio: 10_000,
});
// OPC does not assign semantic meaning to ZIP entry timestamps. A fixed valid
// DOS timestamp keeps identical Office package ASTs byte-for-byte reproducible.
const DETERMINISTIC_ARCHIVE_MTIME = new Date(Date.UTC(2000, 0, 1, 0, 0, 0));
export function hasOoxmlZipSignature(input: Uint8Array): boolean {
    if (input.byteLength < 4 || input[0] !== 0x50 || input[1] !== 0x4b) return false;
    return input[2] === 3 && input[3] === 4 || input[2] === 5 && input[3] === 6;
}

function checkCompressedSize(input: Uint8Array, budget: ResolvedOoxmlArchiveReadLimits) {
    if (input.byteLength > budget.maxCompressedBytes) {
        throw new Error(`OOXML compressed package size limit exceeded: ${input.byteLength} > ${budget.maxCompressedBytes}`);
    }
}

export function copyOoxmlArchiveInput(input: Uint8Array, limits = {}) {
    checkCompressedSize(input, archiveBudget(limits));
    return Buffer.from(input);
}

// A deferred part has passed the same directory, size, ratio and duplicate
// checks as an eager entry. It must pass the payload CRC before the first
// read (including compilation). Keep the compressed slice private.
// A deferred image can be a STORE member or a DEFLATE stream containing
// only uncompressed blocks. Hash its data in place; no heap-sized decoded
// image is needed until an actual resource read. Compressed Huffman blocks,
// mixed streams and malformed framing use the ordinary bounded decoder.
function storedDigest(item: DeferredResource | undefined, digest=true) {
    if (!item || item.failure || item.bytes || item.length<largePart) return;
    const data=item.payload;
    let size=0,crc=0;
    const hash=digest?createHash('sha256'):undefined;
    function consume(bytes: Uint8Array){
        hash?.update(bytes);
        crc=crc32(bytes,crc);
        size+=bytes.length;
    }
    if(item.compression===0) consume(data);
    else if(item.compression===8){
        let at=0,final=false;
        while(!final){
            if(at+5>data.length || (itemAt(data, at)&6)!==0)return;
            final=!!(itemAt(data, at)&1);
            const len=itemAt(data, at+1)+256*itemAt(data, at+2), complement=itemAt(data, at+3)+256*itemAt(data, at+4);
            at+=5;
            if(len+complement!==65535 || at+len>data.length || size+len>item.length)return;
            consume(data.subarray(at,at+len));
            at+=len;
        }
        if(at!==data.length)return;
    }else return;
    if(size!==item.length || crc!==item.checksum){
        item.failure=Object.assign(new Error('Unreadable OOXML resource '+item.name),{code:'XLSX_RESOURCE_FAILED',partPath:item.name});
        throw item.failure;
    }
    return hash?.digest('hex')??true;
}

type CompressedPart = { payload: Uint8Array; size: number; compression: number; crc: number };
type ArchivePiece = { name: string; index: number; last: boolean; bytes: Uint8Array };
type ArchivePartInfo = Parameters<import('fflate').UnzipFileFilter>[0];
interface PhysicalEntry {
    name: string;
    part: string;
    compression: number;
    compressedBytes: number;
    bytes: number;
    crc32: number;
    piece?: number;
    last?: boolean;
}
type EntryListener = (entry: PhysicalEntry) => void;

interface DeferredResource {
    name: string;
    payload: Uint8Array;
    length: number;
    compression: number;
    checksum: number;
    bytes?: Uint8Array;
    failure?: Error;
}

// A deferred ZIP member reserves its place in key order until get() inflates it.
const deferredSlot = new Uint8Array(0);
class ResourceMap extends Map<string, Uint8Array> {
    #pending = new Map<string, DeferredResource>();
    defer(name: string, payload: Uint8Array, length: number, compression: number, checksum: number) {
        this.#pending.set(name, {name,payload,length,compression,checksum});
        super.set(name, deferredSlot);
    }
    override get(name: string) {
        const item=this.#pending.get(name);
        if (!item) return super.get(name);
        if (item.failure) throw item.failure;
        if (item.bytes) return item.bytes;
        try {
            const bytes=item.compression===0 ? Uint8Array.from(item.payload)
                : inflateRawSync(item.payload,{maxOutputLength:Math.max(1,item.length),
                  // One extra byte lets zlib finish without a second complete
                  // copy. The declared length, archive budget and CRC still apply.
                  ...(item.length>=largePart && item.length<=256*1024*1024 && {chunkSize:item.length+1})});
            if (bytes.byteLength!==item.length || crc32(bytes)!==item.checksum)
                throw new Error('OOXML ZIP checksum or length does not match for part '+name);
            item.bytes=bytes;
            return bytes;
        } catch (cause) {
            item.failure=Object.assign(new Error('Unreadable OOXML resource '+name,{cause}),{code:'XLSX_RESOURCE_FAILED',partPath:name});
            throw item.failure;
        }
    }
    status(name: string,digest?: (payload: Uint8Array) => string) {
        const item=this.#pending.get(name);
        if (!item) return;
        return {state:item.failure?'failed':item.bytes?'loaded':'unloaded',size:item.length,
            ...(digest && {compressedSha256:digest(item.payload)})};
    }
    override set(name: string,bytes: Uint8Array){this.#pending.delete(name);return super.set(name,bytes);}
    override delete(name: string){this.#pending.delete(name);return super.delete(name);}
    override clear(){this.#pending.clear();super.clear();}
    override *values(): MapIterator<Uint8Array> {for(const name of this.keys()) yield archiveBytes(this, name);}
    override *entries(): MapIterator<[string, Uint8Array]> {for(const name of this.keys()) yield [name,archiveBytes(this, name)];}
    override [Symbol.iterator](){return this.entries();}
    override forEach(cb: (bytes: Uint8Array, name: string, map: Map<string, Uint8Array>) => void, context?: unknown){for(const [name, bytes] of this)cb.call(context,bytes,name,this);}
    copy(names: Iterable<string, void, void> = this.keys()){
        const target=new ResourceMap();
        for(const name of names){
            const bytes=super.get(name);
            if (!bytes) continue;
            target.set(name,bytes);
            const part=this.#pending.get(name);
            if(part)target.#pending.set(name,part);
        }
        return target;
    }
    sameMember(other: object,name: string){
        return other instanceof ResourceMap && this.#pending.has(name) && this.#pending.get(name)===other.#pending.get(name);
    }
    sharedDigest(other: ReadonlyMap<string, Uint8Array>,name: string){
        const item=this.#pending.get(name);
        if(!(other instanceof ResourceMap) || !item || item!==other.#pending.get(name))return;
        const digest=storedDigest(item);
        return digest && {size:item.length,digest};
    }
    storedMember(name: string){
        const item=this.#pending.get(name);
        if(!item || !storedDigest(item,false))return;
        return {payload:item.payload,size:item.length,compression:item.compression,crc:item.checksum};
    }
}
export function cloneOoxmlResources(entries:ReadonlyMap<string,Uint8Array>,names?:Iterable<string, void, void>): Map<string,Uint8Array> {
    if (entries instanceof ResourceMap)return entries.copy(names);
    if (!names)return new Map(entries);
    const selected=new Map<string,Uint8Array>();
    for (const name of names) {
        const bytes = entries.get(name);
        if (bytes) selected.set(name, bytes);
    }
    return selected;
}
export function sharesDeferredOoxmlResource(original: object,output: object,name: string){
    return original instanceof ResourceMap && original.sameMember(output,name);
}
export function unchangedOoxmlResource(original: ReadonlyMap<string, Uint8Array>,output: ReadonlyMap<string, Uint8Array>,name: string){
    return original instanceof ResourceMap ? original.sharedDigest(output,name) : undefined;
}
export function ooxmlResourceStatus(entries: OoxmlEntrySource,name: string,digest?: (payload: Uint8Array) => string) {
    return entries instanceof ResourceMap ? entries.status(name,digest) : undefined;
}

export function readOoxmlArchive(input: Uint8Array, limits: OoxmlArchiveReadLimits = {}, onPhysicalEntry?: EntryListener, onCompressedPart?: 'reuse-large' | ((name: string, part: CompressedPart) => void),
    resources?: ((part:string, size:number)=>boolean) | Map<string,Uint8Array> & { accepts(path:string):boolean; defer(path:string,payload:Uint8Array,length:number,checksum:number):void },
    beforeExtract?: (part:string, size:number, logicalKey:string) => void): Map<string,Uint8Array> {
    // The synchronous path still lets fflate extract the entire archive in one call.
    const result = readArchive(input, limits, onPhysicalEntry, onCompressedPart, false, resources, beforeExtract).next();
    if (!result.done) throw new Error('Unexpected pause in synchronous OOXML archive extraction');
    return result.value;
}

// Yield points do not schedule work. The caller decides when to return control
// to the event loop, or can close the iterator without decoding the next part.
export function readOoxmlArchiveSteps(input: Uint8Array, limits = {}, onPhysicalEntry?: EntryListener, onCompressedPart?: 'reuse-large' | ((name: string, part: CompressedPart) => void))
    : Generator<void, Map<string, Uint8Array>, void> {
    return readArchive(input, limits, onPhysicalEntry, onCompressedPart, true);
}

function* readArchive(input: Uint8Array, limits: OoxmlArchiveReadLimits, onPhysicalEntry: EntryListener | undefined, onCompressedPart: 'reuse-large' | ((name: string, part: CompressedPart) => void) | undefined, stepped: boolean, resources?: Parameters<typeof readOoxmlArchive>[4], beforeExtract?: Parameters<typeof readOoxmlArchive>[5]) {
    const keyFor = limits.packIri === true ? packItemKey : opcPartComparisonKey;
    const request = activeOoxmlBudget();
    request?.archive();
    const deferPart = typeof resources === 'function' ? resources : undefined;
    const lazy = typeof resources === 'function' ? undefined : resources;
    if (input.byteLength >= 8
        && input[0] === 0xD0
        && input[1] === 0xCF
        && input[2] === 0x11
        && input[3] === 0xE0
        && input[4] === 0xA1
        && input[5] === 0xB1
        && input[6] === 0x1A
        && input[7] === 0xE1) {
        throw new Error('Encrypted Office package detected; decrypt the document before opening it in mokrew');
    }
    const budget = archiveBudget(limits);
    checkCompressedSize(input, budget);
    const canonicalParts = new Map<string, {
        entryPath: string; normalized: string; checksum: number;
        physical: ReturnType<typeof zipDirectory>[number]; deferred?: Uint8Array;
        piece: RegExpExecArray | null; length: number; compression: number; compressedBytes: number;
    }>();
    const delayed = new Map<string, Uint8Array>();
    const verifyHeaders = limits.verifyZipHeaders === true;
    const directory = zipDirectory(input, verifyHeaders ? budget : undefined);
    if (stepped) {
        yield;
        request?.checkpoint();
    }
    let physicalIndex = 0;
    let entryCount = 0;
    let totalUncompressedBytes = 0;
    const large=new Map<string, Uint8Array>();
    function filter(info: ArchivePartInfo) {
        const physical = directory[physicalIndex++];
        if (!physical) throw new Error('Missing OOXML ZIP directory entry for part ' + info.name);
        const checksum = physical.checksum;
        if (info.name.endsWith('/')) {
            assertSafeZipDirectory(info.name);
            return false;
        }
        const normalized = canonicalZipPartName(info.name);
        entryCount += 1;
        if (entryCount > budget.maxEntries) {
            throw new Error(`OOXML archive entry count limit exceeded: ${entryCount} > ${budget.maxEntries}`);
        }
        if (info.originalSize > budget.maxPartUncompressedBytes) {
            throw new Error(`OOXML part size limit exceeded for ${normalized}: ${info.originalSize} > ${budget.maxPartUncompressedBytes}`);
        }
        totalUncompressedBytes += info.originalSize;
        if (totalUncompressedBytes > budget.maxTotalUncompressedBytes) {
            throw new Error(`OOXML archive total size limit exceeded: ${totalUncompressedBytes} > ${budget.maxTotalUncompressedBytes}`);
        }
        const compressionRatio = info.originalSize === 0
            ? 0
            : info.size === 0
                ? Number.POSITIVE_INFINITY
                : info.originalSize / info.size;
        if (compressionRatio > budget.maxCompressionRatio) {
            throw new Error(`OOXML part compression ratio limit exceeded for ${normalized}: ${compressionRatio.toFixed(1)} > ${budget.maxCompressionRatio}`);
        }
        request?.expand(normalized, info.originalSize);
        const comparisonKey = keyFor(normalized);
        const previous = canonicalParts.get(comparisonKey);
        if (previous !== undefined) {
            throw new Error(`Duplicate OPC part after URI normalization: ${previous.entryPath} and ${info.name}`);
        }
        const piece = (limits.packIri === true ? packPiece : /^(.*)\/\[(0|[1-9]\d*)\]\.(last\.)?piece$/u).exec(normalized);
        beforeExtract?.(piece?.[1] ?? normalized, info.originalSize, piece?.[1] ? keyFor(piece[1]) : comparisonKey);
        const deferred = lazy && !piece && info.originalSize > 0 && info.compression === 8
            && physical?.compression === 8 && physical.compressedSize === info.size && lazy.accepts(normalized)
            ? zipCompressedPayload(input, physical) : undefined;
        canonicalParts.set(comparisonKey, { entryPath: info.name, normalized, checksum, physical, ...(deferred !== undefined && { deferred }), piece, length: info.originalSize,
            compression: info.compression, compressedBytes: info.size });
        if (deferred) return false;
        if (deferPart && (info.compression===0 || info.compression===8) &&
            !normalized.endsWith('.piece') && physical?.compressedSize===info.size &&
            physical.compression===info.compression && deferPart(normalized,info.originalSize)) {
            const payload=zipCompressedPayload(input,physical);
            if (payload) {
                delayed.set(normalized,payload);
                return false;
            }
        }
        // The directory has already been checked against all expansion
        // limits. Decode large, contiguous DEFLATE members into one
        // bounded allocation and still verify exact size and CRC below.
        if (onCompressedPart==='reuse-large' && info.compression===8 &&
            info.originalSize>=largePart && info.originalSize<=256*1024*1024 &&
            physical?.compression===8 && physical.compressedSize===info.size){
            const payload=zipCompressedPayload(input,physical);
            if(payload){large.set(normalized,payload);return false;}
        }
        return true;
    }
    // For verified archives the resolved offsets are authoritative. Re-parsing
    // the directory with a second decoder would lose partial ZIP64 fields.
    const unzipped = verifyHeaders ? emptyArchive() : stepped
        ? yield* unzipSteps(input, directory, { filter }, request, budget.maxEntries)
        : unzipSync(input, { filter });
    if (verifyHeaders) {
        for (const entry of directory) {
            if (stepped) { yield; request?.checkpoint() }
            const { name, originalSize, compressedSize: size, compression } = entry;
            if (!filter({ name, originalSize, size, compression })) continue;
            const payload = zipCompressedPayload(input, entry);
            if (!payload) throw new Error('Missing OOXML ZIP payload for part ' + name);
            unzipped[name] = compression === 0 ? Uint8Array.from(payload)
                : inflateRawSync(payload, { maxOutputLength: Math.max(1, originalSize) });
        }
    }
    const entries = lazy ?? (delayed.size ? new ResourceMap() : new Map<string, Uint8Array>());
    if (physicalIndex !== directory.length) throw new Error('OOXML ZIP entry count does not match the central directory');
    const interleaved = new Map<string, ArchivePiece[]>();
    const wholeParts = new Set<string>();
    for (const { entryPath, normalized, checksum, physical, deferred, piece, length, compression, compressedBytes } of canonicalParts.values()) {
        if (stepped) { yield; request?.checkpoint() }
        if (deferred && lazy) {
            wholeParts.add(keyFor(normalized));
            onPhysicalEntry?.({name:entryPath,part:normalized,compression,compressedBytes,bytes:length,crc32:checksum});
            lazy.defer(normalized,deferred,length,checksum);
            if (typeof onCompressedPart === 'function') onCompressedPart(normalized,{payload:deferred,size:length,compression,crc:checksum});
            continue;
        }
        const pending = delayed.get(normalized);
        if (pending && entries instanceof ResourceMap) {
            wholeParts.add(keyFor(normalized));
            entries.defer(normalized,pending,length,compression,checksum);
            onPhysicalEntry?.({name:entryPath,part:normalized,compression,compressedBytes,bytes:length,crc32:checksum});
            continue;
        }
        const packed=large.get(normalized);
        const bytes = packed ? inflateRawSync(packed,{chunkSize:length+1,maxOutputLength:length}) : unzipped[entryPath];
        if (!bytes)
            throw new Error(`OOXML ZIP extractor omitted validated part: ${entryPath}`);
        if (bytes.length !== length || crc32(bytes) !== checksum)
            throw new Error(`OOXML ZIP checksum or length does not match for part ${entryPath}`);
        if (onPhysicalEntry) onPhysicalEntry({ name: entryPath, part: piece?.[1] ?? normalized, compression, compressedBytes,
            bytes: length, crc32: checksum, ...(piece ? { piece: Number(piece[2]), last: Boolean(piece[3]) } : {}) });
        if (piece) {
            if (!piece[1]) throw new Error("Missing interleaved ZIP part name");
            const key = keyFor(piece[1]);
            const index = Number(piece[2]);
            if (!Number.isSafeInteger(index) || index >= budget.maxEntries) throw new Error(`Invalid OOXML package piece index: ${entryPath}`);
            const pieces = interleaved.get(key) ?? [];
            interleaved.set(key, pieces);
            pieces.push({ name: piece[1], index, last: Boolean(piece[3]), bytes });
        } else {
            wholeParts.add(keyFor(normalized));
            entries.set(normalized, bytes);
            if (onCompressedPart && physical?.compressedSize === compressedBytes && physical.compression === compression) {
                const payload = zipCompressedPayload(input, physical);
                if (payload && onCompressedPart === 'reuse-large') {
                    if (length >= largePart && compression === 8 && payload.length < length) {
                        payloadCache.set(bytes, { part: normalized, original: sha256(bytes), packed: sha256(payload),
                          member: { payload, size: length, compression, crc: checksum } });
                    }
                } else if (payload && typeof onCompressedPart === 'function') onCompressedPart(normalized, { payload, size: length, compression, crc: checksum });
            }
        }
    }
    for (const [key, pieces] of interleaved) {
        if (stepped) { yield; request?.checkpoint() }
        pieces.sort((left, right) => left.index - right.index);
        const first = pieces[0];
        if (!first) continue;
        const name = first.name;
        if (wholeParts.has(key)) throw new Error(`OOXML package mixes whole and interleaved values for part ${name}`);
        for (const [index, piece] of pieces.entries()) {
            if (piece.index !== index || piece.last && index !== pieces.length - 1) {
                const reason = piece.index < index ? 'duplicate index ' + piece.index
                    : piece.index > index ? 'missing index ' + index : 'misplaced last piece ' + index;
                const qualifier = piece.index > index ? ' is incomplete' : '';
                throw new Error(`OOXML interleaved sequence${qualifier} for ${name}: ${reason}`);
            }
        }
        if (!pieces.at(-1)?.last) throw new Error(`OOXML interleaved sequence is incomplete for ${name}: missing last piece after index ${pieces.length - 1}`);
        const length = pieces.reduce((sum, piece) => sum + piece.bytes.length, 0);
        if (length > budget.maxPartUncompressedBytes) throw new Error(`OOXML interleaved part size limit exceeded for ${name}: ${length}`);
        const complete = new Uint8Array(length);
        let offset = 0;
        for (const { bytes } of pieces) {
            complete.set(bytes, offset);
            offset += bytes.length;
        }
        entries.set(name, complete);
    }
    if (verifyHeaders) {
        for (const name of entries.keys()) {
            const key = keyFor(name);
            for (let slash = key.indexOf('/'); slash >= 0; slash = key.indexOf('/', slash + 1)) {
                const parent = key.slice(0, slash);
                if (wholeParts.has(parent) || interleaved.has(parent))
                    throw new Error('OPC part name derives from another part: ' + name);
            }
        }
    }
    if (!entries.has('[Content_Types].xml')) {
        throw new Error('Invalid OOXML package: [Content_Types].xml is missing');
    }
    if (limits.packIri === true) assertPackPartHierarchy(entries.keys());
    return entries;
}

function* unzipSteps(input: Uint8Array, directory: ReturnType<typeof zipDirectory>, extract: { filter: import('fflate').UnzipFileFilter }, request: ReturnType<typeof activeOoxmlBudget>, maxEntries: number) {
    // Gather only fflate's metadata. Each part must pass the original filter
    // immediately before inflation, so a bad DEFLATE block still precedes a
    // later URI or budget error. Do not materialize an unbounded second index.
    if (directory.length > maxEntries) return unzipSync(input, extract);
    const parts: ArchivePartInfo[] = [];
    let files: ReturnType<typeof unzipSync>;
    try {
        files = unzipSync(input, { filter(info) {
            if (parts.length >= directory.length) throw new Error('OOXML ZIP entry count does not match the central directory');
            parts.push(info);
            return false;
        } });
    } catch {
        // The native pass preserves diagnostic order for an unreadable header.
        return unzipSync(input, extract);
    }
    for (const [index, info] of parts.entries()) {
        yield;
        request?.checkpoint();
        const physical = directory[index];
        const payload = physical?.compressedSize === info.size && physical.compression === info.compression
            ? zipCompressedPayload(input, physical) : undefined;
        if (!payload && !info.name.endsWith('/')) {
            // ZIP64 sentinels, non-reusable local headers and unfamiliar
            // methods need fflate's own handling. Process the suffix in one
            // pass without double-counting or decoding the preceding entries.
            let skip = index;
            const suffix = unzipSync(input, { filter: item => skip-- <= 0 && extract.filter(item) });
            return Object.assign(files, suffix);
        }
        if (!extract.filter(info) || !payload) continue;
        // Match unzipSync's bounded output and copy for stored entries, including
        // zero-byte files. Complete extraction before publishing any callbacks.
        files[info.name] = info.compression === 0
            ? new Uint8Array(payload)
            : inflateSync(payload, { out: new Uint8Array(info.originalSize) });
    }
    return files;
}

export function archiveBudget(limits: OoxmlArchiveReadLimits = {}): ResolvedOoxmlArchiveReadLimits {
    const value = (name: keyof ResolvedOoxmlArchiveReadLimits) => {
        const candidate = limits[name] ?? DEFAULT_ARCHIVE_LIMITS[name];
        if (!Number.isSafeInteger(candidate) || (candidate) <= 0) {
            throw new TypeError(`OOXML archive ${name} must be a positive safe integer`);
        }
        return candidate;
    };
    return {
        maxEntries: value('maxEntries'),
        maxCompressedBytes: value('maxCompressedBytes'),
        maxPartUncompressedBytes: value('maxPartUncompressedBytes'),
        maxTotalUncompressedBytes: value('maxTotalUncompressedBytes'),
        maxCompressionRatio: value('maxCompressionRatio'),
    };
}
function assertSafeZipDirectory(entryPath: string): void {
    const withoutSlash = entryPath.slice(0, -1);
    if (withoutSlash)
        canonicalZipPartName(`${withoutSlash}/.directory`);
}
function canonicalZipPartName(entryPath: string): string {
    if (!entryPath
        || entryPath.startsWith('/')
        || entryPath.includes('\\')
        || entryPath.includes('\0')
        || entryPath.endsWith('/')) {
        throw new Error(`Unsafe OPC part name: ${entryPath || '<empty>'}`);
    }
    const segments = entryPath.split('/');
    if (segments.some((segment) => !segment || segment === '.' || segment.endsWith('.')))
        throw new Error(`Unsafe OPC part name: ${entryPath}`);
    for (const segment of segments) {
        let decoded: string;
        try {
            decoded = decodeURIComponent(segment);
        }
        catch {
            throw new Error(`Unsafe OPC part name with invalid percent encoding: ${entryPath}`);
        }
        if (decoded === '.'
            || decoded === '..'
            || decoded.includes('/')
            || decoded.includes('\\')
            || decoded.includes('\0')) {
            throw new Error(`Unsafe OPC part name: ${entryPath}`);
        }
    }
    const normalized = normalizePartPath(entryPath);
    if (!normalized)
        throw new Error(`Unsafe OPC part name: ${entryPath}`);
    return normalized;
}
export function opcPartComparisonKey(partPath: string) {
    const decodedSegments = partPath.split('/').map((segment: string) => {
        let decoded: string;
        try {
            decoded = decodeURIComponent(segment);
        }
        catch {
            throw new Error(`Unsafe OPC part name with invalid percent encoding: ${partPath}`);
        }
        if (!decoded
            || decoded === '.'
            || decoded === '..'
            || decoded.includes('/')
            || decoded.includes('\\')
            || /[\u0000-\u001F\u007F?#]/u.test(decoded)) {
            throw new Error(`Unsafe OPC part name: ${partPath}`);
        }
        return decoded.normalize('NFC').toLocaleLowerCase('en-US');
    });
    return decodedSegments.join('/');
}
export function createOoxmlPartLookup(entries: { has(path: string): boolean; keys(): Iterable<string, void, void> }, keyFor: (path: string) => string = opcPartComparisonKey) {
    let byName: Map<string, string> | undefined;
    return function resolve(partPath: string | undefined) {
        if (partPath === undefined) return undefined;
        const normalized = normalizePartPath(partPath);
        if (!normalized) return undefined;
        if (entries.has(normalized)) return normalized;
        try {
            byName ??= new Map([...entries.keys()].map(name => [keyFor(name), name]));
            return byName.get(keyFor(normalized));
        } catch { return undefined; }
    };
}
// Sampling bounds the extra work independently of the part's size. Only
// skip match search for near-incompressible data. On text with very little
// repetition allow a bounded size tradeoff, otherwise keep normal DEFLATE.
function emptyArchive() {
    const entries: Record<string, Uint8Array> = {};
    Reflect.setPrototypeOf(entries, null);
    return entries;
}

function archiveBytes(entries: Pick<ReadonlyMap<string, Uint8Array>, 'get'>, name: string) {
    const bytes = entries.get(name);
    if (!bytes) throw new Error('Missing OOXML part ' + name);
    return bytes;
}
function fastArchivePart(bytes: Uint8Array, filename: string, buffers:Set<ArrayBufferLike>) {
    if (bytes.length < largePart) return;
    const prior = payloadCache.get(bytes);
    if (prior?.part === filename && prior.original === sha256(bytes) && prior.packed === sha256(prior.member.payload))
        return prior.member;
    const options = {level:1, strategy:constants.Z_HUFFMAN_ONLY};
    // A large incompressible or edited XML member would otherwise require
    // both the complete list of compressed chunks and a concatenated buffer.
    const chunkSize=Math.min(bytes.length+65536,256*1024*1024);
    const size = 64 * 1024;
    let store = true;
    for (const fraction of [0,0.25,0.5,0.75,1]) {
        const start = Math.floor((bytes.length - size) * fraction);
        const sample = bytes.subarray(start,start+size);
        const reference = deflateRawSync(sample,{level:6}).length;
        const simple = deflateRawSync(sample,options).length;
        if (simple > (reference > size*.68 ? 1.10 : 1.02) * reference) {
            const compressed = deflateRawSync(bytes,{level:3,chunkSize});
            if(compressed.byteOffset===0)buffers.add(compressed.buffer);
            return {size:bytes.length, crc:crc32(bytes), compression:8, payload:compressed};
        }
        if (simple < size || reference < size) store = false;
    }
    const payload = store ? bytes : deflateRawSync(bytes,{...options,chunkSize});
    if(!store && payload.byteOffset===0)buffers.add(payload.buffer);
    return {size:bytes.length, crc:crc32(bytes), compression:store?0:8, payload};
}

export function writeOoxmlArchive(entries: OoxmlEntrySource, {adaptive=false,level=6}: { adaptive?: boolean; level?: 0|1|2|3|4|5|6|7|8|9 }={}): Buffer {
    if (adaptive) {
        const prepared = new Map<string, CompressedPart>();
        const buffers=new Set<ArrayBufferLike>();
        for (const filename of entries.keys()) {
            const direct=entries instanceof ResourceMap && entries.storedMember(filename);
            const part = direct || fastArchivePart(archiveBytes(entries, filename), filename, buffers);
            if (part) prepared.set(filename,part);
        }
        if (prepared.size) return writeArchiveWithPayloads(entries,prepared,buffers);
    }
    const archive = emptyArchive();
    for (const [entryPath, bytes] of entries) {
        archive[entryPath] = bytes;
    }
    const zipped = zipSync(archive, { level, mtime: DETERMINISTIC_ARCHIVE_MTIME });
    return Buffer.from(zipped.buffer,zipped.byteOffset,zipped.byteLength);
}
export function writeOoxmlArchiveReusingParts(entries: ReadonlyMap<string, Uint8Array>, previous: Uint8Array, options: {packIri?: boolean} = {}) {
    const reusable = new Map<string, CompressedPart>();
    const prior = readOoxmlArchive(previous, {...optionalField('packIri', options.packIri)}, undefined, (part, record) => reusable.set(part, record));
    return writeOoxmlArchiveFromParts(entries, prior, reusable);
}

// Callers retaining a validated opened archive can reuse compressed payloads
// without a second inflate pass. Never mutate the caller's inventory on save.
export type OoxmlCompressedPart = CompressedPart;
export function writeOoxmlArchiveFromParts(entries: ReadonlyMap<string, Uint8Array>,
    prior: ReadonlyMap<string, Uint8Array>, original: ReadonlyMap<string, OoxmlCompressedPart>,
    verifiedPayload?: (path:string,source:OoxmlCompressedPart)=>boolean) {
    const reusable = new Map(original);
    const reusedParts: string[] = [];
    for (const [part,record] of reusable) {
        if (!entries.has(part)) { reusable.delete(part); continue }
        if (verifiedPayload?.(part,record)) { reusedParts.push(part); continue }
        const bytes = entries.get(part);
        if (bytes?.byteLength !== record.size) { reusable.delete(part); continue }
        const source = prior.get(part);
        if (!bytes || !source || bytes !== source && !Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength).equals(source)) reusable.delete(part);
        else reusedParts.push(part);
    }
    const bytes = reusedParts.length ? writeArchiveWithPayloads(entries,reusable) : writeOoxmlArchive(entries);
    return { bytes, reusedParts: reusedParts.sort() };
}
function writeArchiveWithPayloads(entries: OoxmlEntrySource, reusable: Map<string, CompressedPart>, buffers?:Set<ArrayBufferLike>) {
    const chunks: Buffer[] = [];
    const archive = new Zip((error, chunk) => {
        if (error) throw error;
        if (chunk.length) chunks.push(Buffer.from(chunk.buffer, chunk.byteOffset, chunk.byteLength));
    });
    for (const filename of entries.keys()) {
        const existing = reusable.get(filename);
        if (existing) {
            const { payload, ...entry } = existing;
            const stream: import('fflate').ZipInputFile = { ...entry, filename, mtime: DETERMINISTIC_ARCHIVE_MTIME };
            archive.add(stream);
            if (!stream.ondata) throw new Error('ZIP stream is not attached');
            stream.ondata(null, payload, true);
        } else {
            const stream = new ZipDeflate(filename, { level: 6 });
            stream.mtime = DETERMINISTIC_ARCHIVE_MTIME;
            archive.add(stream);
            stream.push(archiveBytes(entries, filename), true);
        }
    }
    archive.end();
    if(buffers?.size){
        // Only a freshly compressed, private zlib output may be reused.
        // Move its bytes first (overlap-safe), then fill header, other parts
        // and directory. Never write into the source or a cached ZIP slice.
        const size=chunks.reduce((sum,c)=>sum+c.length,0);
        const owner=chunks.find(c=>buffers.has(c.buffer) && c.byteOffset===0 &&
            c.buffer.byteLength>=size && c.buffer.byteLength<=size*1.4);
        if(owner && chunks.filter(c=>c.buffer===owner.buffer).length===1){
            const result=Buffer.from(owner.buffer);
            const offset=chunks.slice(0,chunks.indexOf(owner)).reduce((sum,c)=>sum+c.length,0);
            owner.copy(result,offset);
            let at=0;
            for(const chunk of chunks){
                if(chunk!==owner)chunk.copy(result,at);
                at+=chunk.length;
            }
            result.fill(0,size);
            return result.subarray(0,size);
        }
    }
    return Buffer.concat(chunks);
}
function partText(bytes: Uint8Array, partPath: string) {
    // XML can be UTF-16 even when read outside the primary part parser.
    // Keep binary and plain text helpers independent of the XML decoder.
    if ((bytes[0] === 0xff || bytes[0] === 0xfe || bytes[0] === 0 || bytes[1] === 0)
        && /\.(?:xml|rels|vml)$/iu.test(partPath)) return decodeOoxmlXmlSource(bytes);
    return strFromU8(bytes).replace(/^\uFEFF/, '');
}
export function readArchiveText(entries: Pick<OoxmlEntrySource, 'get'>, partPath: string): string {
    const normalized = normalizePartPath(partPath);
    const bytes = normalized ? entries.get(normalized) : undefined;
    if (!bytes)
        throw new Error(`OOXML part is missing: ${partPath}`);
    return partText(bytes, normalized);
}
export function writeArchiveText(entries: {set(path: string, bytes: Uint8Array): unknown}, partPath: string, value: string): void {
    const normalized = normalizePartPath(partPath);
    if (!normalized)
        throw new Error(`Invalid OOXML part path: ${partPath}`);
    entries.set(normalized, strToU8(value));
}
export function officePackageFromArchive(entries: OoxmlEntrySource): OfficePackage {
    const resolvePartPath = createOoxmlPartLookup(entries);
    return {
        resolvePartPath,
        ...(entries.peekXmlTree && { peekXmlTree: (partPath: string) => entries.peekXmlTree?.(resolvePartPath(partPath)) }),
        readBuffer(partPath) {
            const normalized = resolvePartPath(partPath);
            const bytes = normalized ? entries.get(normalized) : undefined;
            return bytes ? Buffer.from(bytes) : null;
        },
        readText(partPath) {
            const normalized = resolvePartPath(partPath);
            const bytes = normalized ? entries.get(normalized) : undefined;
            return bytes && normalized ? partText(bytes, normalized) : null;
        },
        hasPart(partPath) {
            return resolvePartPath(partPath) !== undefined;
        },
        parts() {
            return Object.freeze([...entries.keys()].sort());
        },
    };
}
