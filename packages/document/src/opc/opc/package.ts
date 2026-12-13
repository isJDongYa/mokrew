// @ts-nocheck
// Ported from Echo Ink Studio echoink.document.opc/src/opc/package.mjs
import { strFromU8, strToU8, unzipSync, Zip, ZipDeflate, zipSync } from 'fflate';
import { createHash } from 'node:crypto';
import { constants, crc32, deflateRawSync, inflateRawSync } from 'node:zlib';
import { normalizePartPath } from '../projection/pathUtils.js';
import { zipCompressedPayload, zipDirectory } from './zipCentralDirectory.js';
// Only verified, whole ZIP members from this process are eligible. Weak keys
// let the original archive go with its session. Check both digests again at
// output because callers can hold mutable views of either byte sequence.
const payloadCache = new WeakMap();
const sha256 = bytes => createHash('sha256').update(bytes).digest('hex');
const largePart = 16 * 1024 * 1024;
const DEFAULT_ARCHIVE_LIMITS = Object.freeze({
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

// A deferred part has passed the same directory, size, ratio and duplicate
// checks as an eager entry. It must pass the payload CRC before the first
// read (including compilation). Keep the compressed slice private.
class ResourceMap extends Map<string,Uint8Array> {
    #pending = new Map();
    defer(name, payload, length, compression, checksum) {
        this.#pending.set(name, {payload,length,compression,checksum});
        super.set(name, undefined);
    }
    get(name) {
        const item=this.#pending.get(name);
        if (!item) return super.get(name);
        if (item.failure) throw item.failure;
        if (item.bytes) return item.bytes;
        try {
            const bytes=item.compression===0 ? Uint8Array.from(item.payload)
                : inflateRawSync(item.payload,{maxOutputLength:Math.max(1,item.length)});
            if (bytes.byteLength!==item.length || crc32(bytes)!==item.checksum)
                throw new Error('OOXML ZIP checksum or length does not match for part '+name);
            item.bytes=bytes;
            return bytes;
        } catch (cause) {
            item.failure=Object.assign(new Error('Unreadable OOXML resource '+name,{cause}),{code:'XLSX_RESOURCE_FAILED',partPath:name});
            throw item.failure;
        }
    }
    status(name,digest) {
        const item=this.#pending.get(name);
        if (!item) return;
        return {state:item.failure?'failed':item.bytes?'loaded':'unloaded',size:item.length,
            ...(digest && {compressedSha256:digest(item.payload)})};
    }
    set(name,bytes){this.#pending.delete(name);return super.set(name,bytes);}
    delete(name){this.#pending.delete(name);return super.delete(name);}
    clear(){this.#pending.clear();super.clear();}
    *values(){for(const name of this.keys()) yield this.get(name);}
    *entries(){for(const name of this.keys()) yield [name,this.get(name)];}
    [Symbol.iterator](){return this.entries();}
    forEach(cb,context){for(const name of this.keys())cb.call(context,this.get(name),name,this);}
    copy(){
        const target=new ResourceMap();
        for(const [name,value] of super.entries())target.set(name,value);
        target.#pending=new Map(this.#pending);
        return target;
    }
}
export function cloneOoxmlResources(entries:ReadonlyMap<string,Uint8Array>): Map<string,Uint8Array> {
    return entries instanceof ResourceMap ? entries.copy() : new Map(entries);
}
export function ooxmlResourceStatus(entries,name,digest?) {
    return entries instanceof ResourceMap ? entries.status(name,digest) : undefined;
}

export function readOoxmlArchive(input, limits = {}, onPhysicalEntry?, onCompressedPart?, deferPart?): Map<string,Uint8Array> {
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
    if (input.byteLength > budget.maxCompressedBytes) {
        throw new Error(`OOXML compressed package size limit exceeded: ${input.byteLength} > ${budget.maxCompressedBytes}`);
    }
    const canonicalParts = new Map();
    const delayed = new Map();
    const directory = zipDirectory(input);
    let physicalIndex = 0;
    let entryCount = 0;
    let totalUncompressedBytes = 0;
    const unzipped = unzipSync(input, {
        filter(info) {
            const physical = directory[physicalIndex++];
            const checksum = physical?.checksum;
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
            const comparisonKey = opcPartComparisonKey(normalized);
            const previous = canonicalParts.get(comparisonKey);
            if (previous !== undefined) {
                throw new Error(`Duplicate OPC part after URI normalization: ${previous.entryPath} and ${info.name}`);
            }
            canonicalParts.set(comparisonKey, { entryPath: info.name, normalized, checksum, physical, length: info.originalSize,
                compression: info.compression, compressedBytes: info.size });
            if (deferPart && (info.compression===0 || info.compression===8) &&
                !normalized.endsWith('.piece') && physical?.compressedSize===info.size &&
                physical.compression===info.compression && deferPart(normalized,info.originalSize)) {
                const payload=zipCompressedPayload(input,physical);
                if (payload) {
                    delayed.set(normalized,payload);
                    return false;
                }
            }
            return true;
        },
    });
    const entries = delayed.size ? new ResourceMap() : new Map();
    if (physicalIndex !== directory.length) throw new Error('OOXML ZIP entry count does not match the central directory');
    const interleaved = new Map();
    const wholeParts = new Set();
    for (const { entryPath, normalized, checksum, physical, length, compression, compressedBytes } of canonicalParts.values()) {
        if (delayed.has(normalized)) {
            wholeParts.add(opcPartComparisonKey(normalized));
            entries.defer(normalized,delayed.get(normalized),length,compression,checksum);
            onPhysicalEntry?.({name:entryPath,part:normalized,compression,compressedBytes,bytes:length,crc32:checksum});
            continue;
        }
        const bytes = unzipped[entryPath];
        if (!bytes)
            throw new Error(`OOXML ZIP extractor omitted validated part: ${entryPath}`);
        if (bytes.length !== length || crc32(bytes) !== checksum)
            throw new Error(`OOXML ZIP checksum or length does not match for part ${entryPath}`);
        const piece = /^(.*)\/\[(0|[1-9]\d*)\]\.(last\.)?piece$/u.exec(normalized);
        if (onPhysicalEntry) onPhysicalEntry({ name: entryPath, part: piece ? piece[1] : normalized, compression, compressedBytes,
            bytes: length, crc32: checksum, ...(piece ? { piece: Number(piece[2]), last: Boolean(piece[3]) } : {}) });
        if (piece) {
            const key = opcPartComparisonKey(piece[1]);
            const index = Number(piece[2]);
            if (!Number.isSafeInteger(index) || index >= budget.maxEntries) throw new Error(`Invalid OOXML package piece index: ${entryPath}`);
            if (!interleaved.has(key)) interleaved.set(key, []);
            interleaved.get(key).push({ name: piece[1], index, last: Boolean(piece[3]), bytes });
        } else {
            wholeParts.add(opcPartComparisonKey(normalized));
            entries.set(normalized, bytes);
            if (onCompressedPart && physical?.compressedSize === compressedBytes && physical.compression === compression) {
                const payload = zipCompressedPayload(input, physical);
                if (payload && onCompressedPart === 'reuse-large') {
                    if (length >= largePart && compression === 8 && payload.length < length) {
                        payloadCache.set(bytes, { part: normalized, original: sha256(bytes), packed: sha256(payload),
                          member: { payload, size: length, compression, crc: checksum } });
                    }
                } else if (payload) onCompressedPart(normalized, { payload, size: length, compression, crc: checksum });
            }
        }
    }
    for (const [key, pieces] of interleaved) {
        pieces.sort((left, right) => left.index - right.index);
        const name = pieces[0].name;
        if (wholeParts.has(key)) throw new Error(`OOXML package mixes whole and interleaved values for part ${name}`);
        if (pieces.some((piece, index) => piece.index !== index || piece.last !== (index === pieces.length - 1)))
            throw new Error(`OOXML interleaved sequence is incomplete or has a misplaced last piece: ${name}`);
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
    if (!entries.has('[Content_Types].xml')) {
        throw new Error('Invalid OOXML package: [Content_Types].xml is missing');
    }
    return entries;
}
function archiveBudget(limits) {
    const value = (name) => {
        const candidate = limits[name] ?? DEFAULT_ARCHIVE_LIMITS[name];
        if (!Number.isSafeInteger(candidate) || candidate <= 0) {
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
function assertSafeZipDirectory(entryPath) {
    const withoutSlash = entryPath.slice(0, -1);
    if (withoutSlash)
        canonicalZipPartName(`${withoutSlash}/.directory`);
}
function canonicalZipPartName(entryPath) {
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
        let decoded;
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
export function opcPartComparisonKey(partPath) {
    const decodedSegments = partPath.split('/').map((segment) => {
        let decoded;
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
export function createOoxmlPartLookup(entries) {
    let byName;
    return function resolve(partPath) {
        const normalized = normalizePartPath(partPath);
        if (!normalized) return undefined;
        if (entries.has(normalized)) return normalized;
        try {
            byName ??= new Map([...entries.keys()].map(name => [opcPartComparisonKey(name), name]));
            return byName.get(opcPartComparisonKey(normalized));
        } catch { return undefined; }
    };
}
// Sampling bounds the extra work independently of the part's size. Only
// skip match search for near-incompressible data. On text with very little
// repetition allow a bounded size tradeoff, otherwise keep normal DEFLATE.
function fastArchivePart(bytes: Uint8Array, filename: string) {
    if (bytes.length < largePart) return;
    const prior = payloadCache.get(bytes);
    if (prior?.part === filename && prior.original === sha256(bytes) && prior.packed === sha256(prior.member.payload))
        return prior.member;
    const options = {level:1, strategy:constants.Z_HUFFMAN_ONLY};
    const size = 64 * 1024;
    let store = true;
    for (const fraction of [0,0.25,0.5,0.75,1]) {
        const start = Math.floor((bytes.length - size) * fraction);
        const sample = bytes.subarray(start,start+size);
        const reference = deflateRawSync(sample,{level:6}).length;
        const simple = deflateRawSync(sample,options).length;
        if (simple > (reference > size*.68 ? 1.10 : 1.02) * reference) {
            const compressed = deflateRawSync(bytes,{level:3});
            return {size:bytes.length, crc:crc32(bytes), compression:8, payload:compressed};
        }
        if (simple < size || reference < size) store = false;
    }
    const payload = store ? bytes : deflateRawSync(bytes,options);
    return {size:bytes.length, crc:crc32(bytes), compression:store?0:8, payload};
}

export function writeOoxmlArchive(entries, {adaptive=false}={}) {
    if (adaptive) {
        const prepared = new Map();
        for (const [filename, bytes] of entries) {
            const part = fastArchivePart(bytes, filename);
            if (part) prepared.set(filename,part);
        }
        if (prepared.size) return writeArchiveWithPayloads(entries,prepared);
    }
    const archive = Object.create(null);
    for (const [entryPath, bytes] of entries) {
        archive[entryPath] = bytes;
    }
    const zipped = zipSync(archive, { level: 6, mtime: DETERMINISTIC_ARCHIVE_MTIME });
    return Buffer.from(zipped.buffer,zipped.byteOffset,zipped.byteLength);
}
export function writeOoxmlArchiveReusingParts(entries: ReadonlyMap<string, Uint8Array>, previous: Uint8Array) {
    const reusable = new Map();
    const prior = readOoxmlArchive(previous, {}, undefined, (part, record) => reusable.set(part, record));
    const reusedParts: string[] = [];
    for (const [part, record] of reusable) {
        const bytes = entries.get(part);
        if (!bytes || !Buffer.from(bytes).equals(prior.get(part))) reusable.delete(part);
        else reusedParts.push(part);
    }
    const bytes = reusedParts.length ? writeArchiveWithPayloads(entries,reusable) : writeOoxmlArchive(entries);
    return { bytes, reusedParts: reusedParts.sort() };
}
function writeArchiveWithPayloads(entries, reusable) {
    const chunks: Buffer[] = [];
    const archive = new Zip((error, chunk) => {
        if (error) throw error;
        if (chunk.length) chunks.push(Buffer.from(chunk.buffer, chunk.byteOffset, chunk.byteLength));
    });
    for (const [filename, bytes] of entries) {
        const existing = reusable.get(filename);
        if (existing) {
            const { payload, ...entry } = existing;
            const stream = { ...entry, filename, mtime: DETERMINISTIC_ARCHIVE_MTIME, ondata: undefined };
            archive.add(stream);
            stream.ondata(null, payload, true);
        } else {
            const stream = new ZipDeflate(filename, { level: 6 });
            stream.mtime = DETERMINISTIC_ARCHIVE_MTIME;
            archive.add(stream);
            stream.push(bytes, true);
        }
    }
    archive.end();
    return Buffer.concat(chunks);
}
export function readArchiveText(entries, partPath) {
    const normalized = normalizePartPath(partPath);
    const bytes = normalized ? entries.get(normalized) : undefined;
    if (!bytes)
        throw new Error(`OOXML part is missing: ${partPath}`);
    return strFromU8(bytes).replace(/^\uFEFF/, '');
}
export function writeArchiveText(entries, partPath, value) {
    const normalized = normalizePartPath(partPath);
    if (!normalized)
        throw new Error(`Invalid OOXML part path: ${partPath}`);
    entries.set(normalized, strToU8(value));
}
export function officePackageFromArchive(entries) {
    const resolvePartPath = createOoxmlPartLookup(entries);
    return {
        resolvePartPath,
        readBuffer(partPath) {
            const normalized = resolvePartPath(partPath);
            const bytes = normalized ? entries.get(normalized) : undefined;
            return bytes ? Buffer.from(bytes) : null;
        },
        readText(partPath) {
            const normalized = resolvePartPath(partPath);
            const bytes = normalized ? entries.get(normalized) : undefined;
            return bytes ? strFromU8(bytes).replace(/^\uFEFF/, '') : null;
        },
        hasPart(partPath) {
            return resolvePartPath(partPath) !== undefined;
        },
        parts() {
            return Object.freeze([...entries.keys()].sort());
        },
    };
}
