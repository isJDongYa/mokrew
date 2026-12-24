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
import { optionalField, isList } from '@mokrew/contracts/field-values';
import type {
  PdfCryptFilterSnapshot, PdfStandardAuthenticationResult, PdfStandardCryptMethod, PdfStandardDecryptor,
} from '../pdfTypes.js';
import type { PdfDictValue, PdfStreamValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfBooleanValue, pdfNameValue, pdfNumericValue, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfDict, isPdfName, isPdfRef, isPdfStream, } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfCryptParameterName } from './pdfCryptParameters.js';
import { pdfSecurityStringBuffer } from './pdfSecurityValues.js';
import { authenticatePdfStandardAes256Security } from './pdfStandardAes256Security.js';
const STANDARD_SECURITY_PADDING = Buffer.from([
    0x28, 0xbf, 0x4e, 0x5e, 0x4e, 0x75, 0x8a, 0x41,
    0x64, 0x00, 0x4e, 0x56, 0xff, 0xfa, 0x01, 0x08,
    0x2e, 0x2e, 0x00, 0xb6, 0xd0, 0x68, 0x3e, 0x80,
    0x2f, 0x0c, 0xa9, 0xfe, 0x64, 0x53, 0x69, 0x7a,
]);
function md5(data: Buffer, cryptography: typeof import('node:crypto')): Buffer {
    return cryptography.createHash('md5').update(data).digest();
}
function rc4(key: Buffer, data: Buffer): Buffer {
    const state = Array.from({ length: 256 }, (_value, index) => index);
    let j = 0;
    for (let index = 0; index < 256; index += 1) {
        j = (j + (state[index] ?? 0) + (key[index % key.length] ?? 0)) & 0xff;
        [state[index], state[j]] = [state[j] ?? 0, state[index] ?? 0];
    }
    const output = Buffer.alloc(data.length);
    let i = 0;
    j = 0;
    for (let offset = 0; offset < data.length; offset += 1) {
        i = (i + 1) & 0xff;
        j = (j + (state[i] ?? 0)) & 0xff;
        [state[i], state[j]] = [state[j] ?? 0, state[i] ?? 0];
        const keyByte = state[((state[i] ?? 0) + (state[j] ?? 0)) & 0xff] ?? 0;
        output[offset] = (data[offset] ?? 0) ^ keyByte;
    }
    return output;
}
function paddedPassword(password: Buffer): Buffer {
    return Buffer.concat([password, STANDARD_SECURITY_PADDING]).subarray(0, 32);
}
function int32Le(value: number): Buffer {
    const buffer = Buffer.alloc(4);
    buffer.writeUInt32LE(value >>> 0, 0);
    return buffer;
}
export function pdfStandardKeyLengthBytes(encryptDict: PdfDictValue, revision: number, cryptFilters: readonly {method?: string}[] = []): number {
    if (revision >= 5) {
        return 32;
    }
    if (revision <= 2) {
        return 5;
    }
    if (revision === 4 && encryptDict.entries.V === 4 && cryptFilters.some(filter => filter.method === 'AESV2')) {
        return 16;
    }
    const keyLengthBits = pdfNumericValue(encryptDict.entries.Length) ?? 40;
    return Math.max(5, Math.min(16, Math.floor(keyLengthBits / 8)));
}
function ownerPasswordKey(password: Buffer, revision: number, keyLengthBytes: number, cryptography: typeof import('node:crypto'), fullDigest: boolean): Buffer {
    let digest = md5(paddedPassword(password), cryptography);
    if (revision >= 3) {
        for (let index = 0; index < 50; index += 1) {
            digest = md5(fullDigest ? digest : digest.subarray(0, keyLengthBytes), cryptography);
        }
    }
    return digest.subarray(0, keyLengthBytes);
}
function xorKey(key: Buffer, value: number): Buffer {
    return Buffer.from(key.map((byte) => byte ^ value));
}
function decryptOwnerEntry(ownerEntry: Buffer, ownerPassword: Buffer, revision: number, keyLengthBytes: number, cryptography: typeof import('node:crypto'), fullDigest: boolean): Buffer {
    const key = ownerPasswordKey(ownerPassword, revision, keyLengthBytes, cryptography, fullDigest);
    if (revision <= 2) {
        return rc4(key, ownerEntry.subarray(0, 32));
    }
    let data: Buffer = Buffer.alloc(32);
    ownerEntry.copy(data, 0, 0, 32);
    for (let index = 19; index >= 0; index -= 1) {
        data = rc4(xorKey(key, index), data);
    }
    return data;
}
function computeStandardFileKey(password: Buffer, ownerEntry: Buffer, permissions: number, fileId: Buffer, revision: number, keyLengthBytes: number, encryptMetadata: boolean, cryptography: typeof import('node:crypto')): Buffer {
    const pieces = [paddedPassword(password), ownerEntry.subarray(0, 32), int32Le(permissions), fileId];
    if (revision >= 4 && !encryptMetadata) {
        pieces.push(Buffer.from([0xff, 0xff, 0xff, 0xff]));
    }
    let digest = md5(Buffer.concat(pieces), cryptography);
    if (revision >= 3) {
        for (let index = 0; index < 50; index += 1) {
            digest = md5(digest.subarray(0, keyLengthBytes), cryptography);
        }
    }
    return digest.subarray(0, keyLengthBytes);
}
function computeUserEntry(fileKey: Buffer, fileId: Buffer, revision: number, cryptography: typeof import('node:crypto')): Buffer {
    if (revision <= 2) {
        return rc4(fileKey, STANDARD_SECURITY_PADDING);
    }
    let data = rc4(fileKey, md5(Buffer.concat([STANDARD_SECURITY_PADDING, fileId]), cryptography));
    for (let index = 1; index <= 19; index += 1) {
        data = rc4(xorKey(fileKey, index), data);
    }
    return Buffer.concat([data, Buffer.alloc(16)]).subarray(0, 32);
}
function userEntryMatches(computed: Buffer, actual: Buffer, revision: number): boolean {
    const byteLength = revision <= 2 ? 32 : 16;
    return computed.subarray(0, byteLength).equals(actual.subarray(0, byteLength));
}
export function authenticatePdfStandardSecurity(encryptDict: PdfDictValue, fileIds: Buffer[], password: string, cryptography: typeof import('node:crypto'), cryptFilters: readonly {method?: string}[] = []): PdfStandardAuthenticationResult | null {
    const revision = pdfNumericValue(encryptDict.entries.R) ?? 0;
    if (revision < 2 || revision > 7 || revision === 7 && pdfNumericValue(encryptDict.entries.V) !== 6) {
        return null;
    }
    const ownerEntry = pdfSecurityStringBuffer(encryptDict.entries.O);
    const userEntry = pdfSecurityStringBuffer(encryptDict.entries.U);
    const fileId = fileIds[0];
    if (!ownerEntry || !userEntry || !fileId) {
        return null;
    }
    if (revision >= 5) {
        return authenticatePdfStandardAes256Security(encryptDict, password, cryptography);
    }
    const permissions = pdfNumericValue(encryptDict.entries.P);
    if (permissions === null || !Number.isInteger(permissions) || permissions < -0x80000000 || permissions > 0xffffffff) {
        return null;
    }
    const keyLengthBytes = pdfStandardKeyLengthBytes(encryptDict, revision, cryptFilters);
    const encryptMetadata = pdfBooleanValue(encryptDict.entries.EncryptMetadata) ?? true;
    const suppliedPassword = Buffer.from(password, 'latin1');
    let recoveredUserPassword: Buffer | undefined;
    try {
        const userFileKey = computeStandardFileKey(suppliedPassword, ownerEntry, permissions, fileId, revision, keyLengthBytes, encryptMetadata, cryptography);
        if (userEntryMatches(computeUserEntry(userFileKey, fileId, revision, cryptography), userEntry, revision)) {
            return { fileKey: userFileKey, authenticatedAs: 'user' };
        }
        userFileKey.fill(0);
        const variableRc4 = revision === 3 && pdfNumericValue(encryptDict.entries.V) === 2 && keyLengthBytes < 16;
        // Algorithm 3 hashes the full digest. Some legacy writers instead reuse Algorithm 2's truncated digest loop.
        for (const fullDigest of variableRc4 ? [true,false] : [false]) {
            recoveredUserPassword = decryptOwnerEntry(ownerEntry, suppliedPassword, revision, keyLengthBytes, cryptography, fullDigest);
            const ownerFileKey = computeStandardFileKey(recoveredUserPassword, ownerEntry, permissions, fileId, revision, keyLengthBytes, encryptMetadata, cryptography);
            recoveredUserPassword.fill(0);
            if (userEntryMatches(computeUserEntry(ownerFileKey, fileId, revision, cryptography), userEntry, revision)) {
                return { fileKey: ownerFileKey, authenticatedAs: 'owner' };
            }
            ownerFileKey.fill(0);
        }
        return null;
    } finally {
        suppliedPassword.fill(0);
        recoveredUserPassword?.fill(0);
    }
}
export function pdfCryptMethodForFilter(cryptFilters: PdfCryptFilterSnapshot[], filterName: string | undefined, revision: number): PdfStandardCryptMethod {
    if (filterName === 'Identity') {
        return 'Identity';
    }
    if (revision >= 5) {
        const selectedFilter = filterName ?? 'Identity';
        if (selectedFilter === 'Identity') return 'Identity';
        const cryptFilter = cryptFilters.find((entry) => entry.name === selectedFilter);
        if (!cryptFilter) {
            return 'Unsupported';
        }
        if (cryptFilter.method === 'None') {
            return 'Identity';
        }
        if (revision === 7) return cryptFilter.method === 'AESV4' ? 'AESV4' : 'Unsupported';
        return cryptFilter.method === 'AESV3' ? 'AESV3' : 'Unsupported';
    }
    if (revision < 4) {
        return 'RC4';
    }
    const selectedFilter = filterName ?? 'Identity';
    if (selectedFilter === 'Identity') return 'Identity';
    const cryptFilter = cryptFilters.find((entry) => entry.name === selectedFilter);
    if (!cryptFilter) {
        return selectedFilter === 'StdCF' ? 'RC4' : 'Unsupported';
    }
    if (!cryptFilter.method || cryptFilter.method === 'V2') {
        return 'RC4';
    }
    if (cryptFilter.method === 'AESV2') {
        return 'AESV2';
    }
    if (revision >= 5 && cryptFilter.method === 'AESV3') {
        return 'AESV3';
    }
    if (cryptFilter.method === 'None') {
        return 'Identity';
    }
    return 'Unsupported';
}
function objectCryptKey(fileKey: Buffer, objectNumber: number, generationNumber: number, aes: boolean, cryptography: typeof import('node:crypto')): Buffer {
    const objectBytes = Buffer.from([
        objectNumber & 0xff,
        (objectNumber >> 8) & 0xff,
        (objectNumber >> 16) & 0xff,
        generationNumber & 0xff,
        (generationNumber >> 8) & 0xff,
    ]);
    const salt = aes ? Buffer.from('sAlT', 'latin1') : Buffer.alloc(0);
    return md5(Buffer.concat([fileKey, objectBytes, salt]), cryptography).subarray(0, Math.min(fileKey.length + 5, 16));
}
export function pdfAes128ObjectKey(fileKey: Buffer, objectNumber: number, generationNumber: number, cryptography: typeof import('node:crypto')) {
    return objectCryptKey(fileKey, objectNumber, generationNumber, true, cryptography);
}
function decryptBytes(data: Buffer, key: Buffer, method: PdfStandardCryptMethod, cryptography: typeof import('node:crypto')): Buffer {
    if (method === 'Identity') {
        return data;
    }
    if (method === 'RC4') {
        return rc4(key, data);
    }
    if (method === 'AESV2') {
        if (data.length < 16) {
            throw new Error('Invalid AESV2 encrypted PDF object');
        }
        const iv = data.subarray(0, 16);
        const cipherText = data.subarray(16);
        const decipher = cryptography.createDecipheriv('aes-128-cbc', key, iv);
        return Buffer.concat([decipher.update(cipherText), decipher.final()]);
    }
    if (method === 'AESV3') {
        if (data.length < 16) {
            throw new Error('Invalid AESV3 encrypted PDF object');
        }
        const iv = data.subarray(0, 16);
        const cipherText = data.subarray(16);
        const decipher = cryptography.createDecipheriv('aes-256-cbc', key, iv);
        return Buffer.concat([decipher.update(cipherText), decipher.final()]);
    }
    if (method === 'AESV4') {
        if (data.length < 28) throw new Error('Invalid AES-GCM encrypted PDF object');
        const decipher = cryptography.createDecipheriv('aes-256-gcm', key, data.subarray(0,12), {authTagLength:16});
        decipher.setAuthTag(data.subarray(-16));
        return Buffer.concat([decipher.update(data.subarray(12,-16)), decipher.final()]);
    }
    throw new Error('Unsupported PDF Standard security crypt method');
}
function isMetadataStream(value: PdfStreamValue): boolean {
    return pdfNameValue(value.dict.entries.Type) === 'Metadata';
}
function isEmbeddedFileStream(value: PdfStreamValue): boolean {
    return pdfNameValue(value.dict.entries.Type) === 'EmbeddedFile';
}
function selectPdfStreamCryptMethod(value: PdfStreamValue, decryptedDict: PdfDictValue, decryptor: PdfStandardDecryptor) {
    const sourceFilters = decryptor.resolve(value.dict.entries.Filter);
    const filters = isList(sourceFilters) ? sourceFilters : sourceFilters === undefined ? [] : [sourceFilters];
    const indices = filters.flatMap((filter,index) => pdfNameValue(decryptor.resolve(filter)) === 'Crypt' ? [index] : []);
    if (!indices.length)
        return { method:isEmbeddedFileStream(value) ? decryptor.embeddedFileMethod : decryptor.streamMethod, dict:decryptedDict };
    if (indices.length !== 1 || indices[0] !== 0) throw new Error('A PDF Crypt filter must be first and unique');
    const nativeParams = decryptor.resolve(value.dict.entries.DecodeParms);
    const params = isList(nativeParams) ? nativeParams : nativeParams === undefined ? [] : [nativeParams];
    const filter = pdfCryptParameterName(params[0], item=>decryptor.resolve(item));
    const method = decryptor.methodForFilter(filter);
    if (method === 'Unsupported') throw new Error('Unsupported PDF explicit crypt filter');
    const { Filter, DecodeParms, ...entries } = decryptedDict.entries;
    if (filters.length > 1) entries.Filter = filters.slice(1);
    if (params.length > 1) entries.DecodeParms = params.slice(1);
    return { method, explicit:true, dict:{kind:'dict' as const,entries} };
}
function objectKeyForMethod(decryptor: PdfStandardDecryptor, objectNumber: number, generationNumber: number, method: PdfStandardCryptMethod): Buffer {
    return method === 'AESV3' || method === 'AESV4'
        ? decryptor.fileKey
        : objectCryptKey(decryptor.fileKey, objectNumber, generationNumber, method === 'AESV2', decryptor.cryptography);
}
export function decryptPdfStandardValue(value: PdfDictValue, objectNumber: number, generationNumber: number, decryptor: PdfStandardDecryptor): PdfDictValue;
export function decryptPdfStandardValue(value: PdfValue, objectNumber: number, generationNumber: number, decryptor: PdfStandardDecryptor): PdfValue;
export function decryptPdfStandardValue(value: PdfValue, objectNumber: number, generationNumber: number, decryptor: PdfStandardDecryptor): PdfValue {
    if (typeof value === 'string') {
        const key = objectKeyForMethod(decryptor, objectNumber, generationNumber, decryptor.stringMethod);
        return decryptBytes(Buffer.from(value, 'latin1'), key, decryptor.stringMethod, decryptor.cryptography).toString('latin1');
    }
    if (isList(value)) {
        return value.map((entry) => decryptPdfStandardValue(entry, objectNumber, generationNumber, decryptor));
    }
    if (isPdfStream(value)) {
        const decryptedDict = decryptPdfStandardValue(value.dict, objectNumber, generationNumber, decryptor);
        const shouldDecryptStream = decryptor.encryptMetadata || !isMetadataStream(value);
        const { method, dict, explicit } = selectPdfStreamCryptMethod(value, decryptedDict, decryptor);
        const key = explicit ? decryptor.fileKey : objectKeyForMethod(decryptor, objectNumber, generationNumber, method);
        return {
            kind: 'stream' as const,
            dict: dict,
            data: shouldDecryptStream ? decryptBytes(value.data, key, method, decryptor.cryptography) : value.data,
            ...optionalField('source', value.source),
        };
    }
    if (isPdfDict(value)) {
        const entries: Record<string, PdfValue> = {};
        const type = pdfNameValue(value.entries.Type);
        const signatureContents = (type === 'Sig' || type === 'DocTimeStamp') && isList(value.entries.ByteRange);
        for (const [key, entry] of Object.entries(value.entries)) {
            // The signature Contents byte string is left in cleartext by the security handler.
            entries[key] = signatureContents && key === 'Contents'
                ? entry : decryptPdfStandardValue(entry, objectNumber, generationNumber, decryptor);
        }
        return { kind: 'dict' as const, entries };
    }
    if (isPdfName(value) || isPdfRef(value)) {
        return value;
    }
    return value;
}
