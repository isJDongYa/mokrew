// @ts-nocheck
// Ported from Echo Ink Studio echoink.document.opc/src/opc/package.mjs
import { strFromU8, strToU8, unzipSync, Zip, ZipDeflate, zipSync } from 'fflate';
import { crc32 } from 'node:zlib';
import { normalizePartPath } from '../projection/pathUtils.js';
import { zipCompressedPayload, zipDirectory } from './zipCentralDirectory.js';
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

function checkCompressedSize(input, budget) {
    if (input.byteLength > budget.maxCompressedBytes) {
        throw new Error(`OOXML compressed package size limit exceeded: ${input.byteLength} > ${budget.maxCompressedBytes}`);
    }
}

export function copyOoxmlArchiveInput(input: Uint8Array, limits = {}) {
    checkCompressedSize(input, archiveBudget(limits));
    return Buffer.from(input);
}

export function readOoxmlArchive(input, limits = {}, onPhysicalEntry?, onCompressedPart?,
    lazy?: Map<string,Uint8Array> & { accepts(path:string):boolean; defer(path:string,payload:Uint8Array,length:number,checksum:number):void },
    beforeExtract?: (part:string, size:number, logicalKey:string) => void) {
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
    const canonicalParts = new Map();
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
            const piece = /^(.*)\/\[(0|[1-9]\d*)\]\.(last\.)?piece$/u.exec(normalized);
            beforeExtract?.(piece ? piece[1] : normalized, info.originalSize, piece ? opcPartComparisonKey(piece[1]) : comparisonKey);
            const deferred = lazy && info.originalSize > 0 && info.compression === 8
                && physical?.compression === 8 && physical.compressedSize === info.size && lazy.accepts(normalized)
                ? zipCompressedPayload(input, physical) : undefined;
            canonicalParts.set(comparisonKey, { entryPath: info.name, normalized, checksum, physical, deferred, piece, length: info.originalSize,
                compression: info.compression, compressedBytes: info.size });
            return !deferred;
        },
    });
    const entries = lazy ?? new Map();
    if (physicalIndex !== directory.length) throw new Error('OOXML ZIP entry count does not match the central directory');
    const interleaved = new Map();
    const wholeParts = new Set();
    for (const { entryPath, normalized, checksum, physical, deferred, piece, length, compression, compressedBytes } of canonicalParts.values()) {
        if (deferred) {
            wholeParts.add(opcPartComparisonKey(normalized));
            onPhysicalEntry?.({name:entryPath,part:normalized,compression,compressedBytes,bytes:length,crc32:checksum});
            lazy.defer(normalized,deferred,length,checksum);
            onCompressedPart?.(normalized,{payload:deferred,size:length,compression,crc:checksum});
            continue;
        }
        const bytes = unzipped[entryPath];
        if (!bytes)
            throw new Error(`OOXML ZIP extractor omitted validated part: ${entryPath}`);
        if (bytes.length !== length || crc32(bytes) !== checksum)
            throw new Error(`OOXML ZIP checksum or length does not match for part ${entryPath}`);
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
                if (payload) onCompressedPart(normalized, { payload, size: length, compression, crc: checksum });
            }
        }
    }
    for (const [key, pieces] of interleaved) {
        pieces.sort((left, right) => left.index - right.index);
        const name = pieces[0].name;
        if (wholeParts.has(key)) throw new Error(`OOXML package mixes whole and interleaved values for part ${name}`);
        for (const [index, piece] of pieces.entries()) {
            if (piece.index !== index || piece.last && index !== pieces.length - 1) {
                const reason = piece.index < index ? 'duplicate index ' + piece.index
                    : piece.index > index ? 'missing index ' + index : 'misplaced last piece ' + index;
                throw new Error(`OOXML interleaved sequence for ${name}: ${reason}`);
            }
        }
        if (!pieces.at(-1).last) throw new Error(`OOXML interleaved sequence for ${name}: missing last piece after index ${pieces.length - 1}`);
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
export function archiveBudget(limits = {}) {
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
export function writeOoxmlArchive(entries) {
    const archive = Object.create(null);
    for (const [entryPath, bytes] of entries) {
        archive[entryPath] = bytes;
    }
    return Buffer.from(zipSync(archive, { level: 6, mtime: DETERMINISTIC_ARCHIVE_MTIME }));
}
export function writeOoxmlArchiveReusingParts(entries: ReadonlyMap<string, Uint8Array>, previous: Uint8Array) {
    const reusable = new Map();
    const prior = readOoxmlArchive(previous, {}, undefined, (part, record) => reusable.set(part, record));
    return writeOoxmlArchiveFromParts(entries, prior, reusable);
}

// Callers retaining a validated opened archive can reuse compressed payloads
// without a second inflate pass. Never mutate the caller's inventory on save.
export type OoxmlCompressedPart = { payload: Uint8Array; size: number; compression: number; crc: number };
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
    if (!reusedParts.length) return { bytes: writeOoxmlArchive(entries), reusedParts };
    const chunks: Buffer[] = [];
    const archive = new Zip((error, chunk) => {
        if (error) throw error;
        if (chunk.length) chunks.push(Buffer.from(chunk.buffer, chunk.byteOffset, chunk.byteLength));
    });
    for (const filename of entries.keys()) {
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
            stream.push(entries.get(filename)!, true);
        }
    }
    archive.end();
    return { bytes: Buffer.concat(chunks), reusedParts: reusedParts.sort() };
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
        ...(entries.peekXmlTree && { peekXmlTree: partPath => entries.peekXmlTree(resolvePartPath(partPath)) }),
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
