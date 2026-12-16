// @ts-nocheck
// Ported from Echo Ink Studio echoink.document.opc/src/opc/package.mjs
import { strFromU8, strToU8, unzipSync, inflateSync, Zip, ZipDeflate, zipSync } from 'fflate';
import { activeOoxmlBudget } from '../readBudget.js';
export { withOoxmlReadBudget, withOoxmlReadBudgetAsync, type OoxmlReadLimits } from '../readBudget.js';
import { packItemKey, packPiece, assertPackPartHierarchy } from './packIri.js';
export { packItemKey } from './packIri.js';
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

export function readOoxmlArchive(input, limits = {}, onPhysicalEntry?, onCompressedPart?): Map<any, any> {
    // The synchronous path still lets fflate extract the entire archive in one call.
    const result = readArchive(input, limits, onPhysicalEntry, onCompressedPart, false).next();
    if (!result.done) throw new Error('Unexpected pause in synchronous OOXML archive extraction');
    return result.value;
}

// Yield points do not schedule work. The caller decides when to return control
// to the event loop, or can close the iterator without decoding the next part.
export function readOoxmlArchiveSteps(input: Uint8Array, limits = {}, onPhysicalEntry?, onCompressedPart?)
    : Generator<void, Map<string, Uint8Array>, void> {
    return readArchive(input, limits, onPhysicalEntry, onCompressedPart, true);
}

function* readArchive(input, limits, onPhysicalEntry, onCompressedPart, stepped) {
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
    const keyFor = limits.packIri === true ? packItemKey : opcPartComparisonKey;
    const request = activeOoxmlBudget();
    request?.archive();
    const budget = archiveBudget(limits);
    if (input.byteLength > budget.maxCompressedBytes) {
        throw new Error(`OOXML compressed package size limit exceeded: ${input.byteLength} > ${budget.maxCompressedBytes}`);
    }
    const canonicalParts = new Map();
    const directory = zipDirectory(input);
    if (stepped) {
        yield;
        request?.checkpoint();
    }
    let physicalIndex = 0;
    let entryCount = 0;
    let totalUncompressedBytes = 0;
    const extract = {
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
            request?.expand(normalized,info.originalSize);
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
            const comparisonKey = keyFor(normalized);
            const previous = canonicalParts.get(comparisonKey);
            if (previous !== undefined) {
                throw new Error(`Duplicate OPC part after URI normalization: ${previous.entryPath} and ${info.name}`);
            }
            canonicalParts.set(comparisonKey, { entryPath: info.name, normalized, checksum, physical, length: info.originalSize,
                compression: info.compression, compressedBytes: info.size });
            return true;
        },
    };
    const unzipped = stepped
        ? yield* unzipSteps(input, directory, extract, request, budget.maxEntries)
        : unzipSync(input, extract);
    const entries = new Map();
    if (physicalIndex !== directory.length) throw new Error('OOXML ZIP entry count does not match the central directory');
    const interleaved = new Map();
    const wholeParts = new Set();
    for (const { entryPath, normalized, checksum, physical, length, compression, compressedBytes } of canonicalParts.values()) {
        if (stepped) {
            yield;
            request?.checkpoint();
        }
        const bytes = unzipped[entryPath];
        if (!bytes)
            throw new Error(`OOXML ZIP extractor omitted validated part: ${entryPath}`);
        if (bytes.length !== length || crc32(bytes) !== checksum)
            throw new Error(`OOXML ZIP checksum or length does not match for part ${entryPath}`);
        const piece = (limits.packIri === true ? packPiece : /^(.*)\/\[(0|[1-9]\d*)\]\.(last\.)?piece$/u).exec(normalized);
        if (onPhysicalEntry) onPhysicalEntry({ name: entryPath, part: piece ? piece[1] : normalized, compression, compressedBytes,
            bytes: length, crc32: checksum, ...(piece ? { piece: Number(piece[2]), last: Boolean(piece[3]) } : {}) });
        if (piece) {
            const key = keyFor(piece[1]);
            const index = Number(piece[2]);
            if (!Number.isSafeInteger(index) || index >= budget.maxEntries) throw new Error(`Invalid OOXML package piece index: ${entryPath}`);
            if (!interleaved.has(key)) interleaved.set(key, []);
            interleaved.get(key).push({ name: piece[1], index, last: Boolean(piece[3]), bytes });
        } else {
            wholeParts.add(keyFor(normalized));
            entries.set(normalized, bytes);
            if (onCompressedPart && physical?.compressedSize === compressedBytes && physical.compression === compression) {
                const payload = zipCompressedPayload(input, physical);
                if (payload) onCompressedPart(normalized, { payload, size: length, compression, crc: checksum });
            }
        }
    }
    for (const [key, pieces] of interleaved) {
        if (stepped) {
            yield;
            request?.checkpoint();
        }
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
    if (limits.packIri === true) assertPackPartHierarchy(entries.keys());
    if (!entries.has('[Content_Types].xml')) {
        throw new Error('Invalid OOXML package: [Content_Types].xml is missing');
    }
    return entries;
}

function* unzipSteps(input, directory, extract, request, maxEntries) {
    // Gather only fflate's metadata. Each part must pass the original filter
    // immediately before inflation, so a bad DEFLATE block still precedes a
    // later URI or budget error. Do not materialize an unbounded second index.
    if (directory.length > maxEntries) return unzipSync(input, extract);
    const parts = [];
    let files;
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
    for (let index = 0; index < parts.length; index++) {
        yield;
        request?.checkpoint();
        const info = parts[index];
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
        if (!extract.filter(info)) continue;
        // Match unzipSync's bounded output and copy for stored entries, including
        // zero-byte files. Complete extraction before publishing any callbacks.
        files[info.name] = info.compression === 0
            ? new Uint8Array(payload)
            : inflateSync(payload, { out: new Uint8Array(info.originalSize) });
    }
    return files;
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
export function createOoxmlPartLookup(entries, keyFor = opcPartComparisonKey) {
    let byName;
    return function resolve(partPath) {
        const normalized = normalizePartPath(partPath);
        if (!normalized) return undefined;
        if (entries.has(normalized)) return normalized;
        try {
            byName ??= new Map([...entries.keys()].map(name => [keyFor(name), name]));
            return byName.get(keyFor(normalized));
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
export function writeOoxmlArchiveReusingParts(entries: ReadonlyMap<string, Uint8Array>, previous: Uint8Array, options: { packIri?: boolean } = {}) {
    const reusable = new Map();
    const prior = readOoxmlArchive(previous, { packIri: options.packIri }, undefined, (part, record) => reusable.set(part, record));
    const reusedParts: string[] = [];
    for (const [part, record] of reusable) {
        const bytes = entries.get(part);
        if (!bytes || !Buffer.from(bytes).equals(prior.get(part))) reusable.delete(part);
        else reusedParts.push(part);
    }
    if (!reusedParts.length) return { bytes: writeOoxmlArchive(entries), reusedParts };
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
