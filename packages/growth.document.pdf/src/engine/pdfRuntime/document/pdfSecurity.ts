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
import { optionalField } from '@mokrew/contracts/field-values';
import type { PdfSecurityOptions, PdfStandardDecryptor } from '../pdfTypes.js';
import type { PdfDictValue, PdfIndirectObject, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { resolvePdfValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { authenticatePdfStandardSecurity, decryptPdfStandardValue, pdfCryptMethodForFilter, pdfStandardKeyLengthBytes, } from './pdfStandardSecurity.js';
import { parsePdfCryptFilters, parsePdfFileIdBuffers, parsePdfFileIds, parsePdfStandardSecurityEntries, pdfSecurityBooleanOrUndefined, pdfSecurityEncryptObjectKey, pdfSecurityNameOrUndefined, pdfSecurityNumberOrUndefined, pdfSecurityResolvedDict, } from './pdfSecurityValues.js';
import { inspectPdfMacDeclaration, inspectPdfPublicKeyHandler } from './pdfSecurityExtensions.js';
import type { PdfMacDeclaration, PdfPublicKeyHandler } from './pdfSecurityExtensions.js';
import { verifyPdfAttachedMac, verifyPdfStandaloneMac } from './pdfStandaloneMac.js';
export interface PdfSecuritySnapshot {
    encrypted: boolean;
    filter?: string;
    subFilter?: string;
    version?: number;
    revision?: number;
    keyLengthBits?: number;
    permissions?: number;
    encryptMetadata?: boolean;
    streamFilter?: string;
    stringFilter?: string;
    embeddedFileFilter?: string;
    standardSecurity?: Record<string, string>;
    cryptFilters: { name: string; method?: string; lengthBytes?: number; authEvent?: string }[];
    publicKeyHandler?: PdfPublicKeyHandler;
    extensionAlgorithms?: string[];
    integrity?: PdfMacDeclaration;
    fileIds: string[];
    decryption: { status: 'not-encrypted' } | { status: 'unsupported'; reason: string }
        | { status: 'authenticated'; authenticatedAs: 'user' | 'owner'; method: 'AESV4' | 'AESV3' | 'AESV2' | 'RC4' | 'Identity'; keyLengthBits: number };
}
export interface PdfSecurityContext {
    snapshot: PdfSecuritySnapshot;
    encryptObjectKey?: string;
    decryptValue?(value: PdfValue, objectNumber: number, generationNumber: number): PdfValue;
    close?(): void;
}
export class InvalidPdfPassword extends Error {
    constructor() { super('Invalid PDF Standard security password'); }
}
export function createPdfSecurityContext(objects: Map<string, PdfIndirectObject>, trailer: PdfDictValue, options: PdfSecurityOptions = {}): PdfSecurityContext {
    const encryptValue = trailer.entries.Encrypt;
    const fileIds = parsePdfFileIds(trailer.entries.ID);
    const fileIdBuffers = parsePdfFileIdBuffers(trailer.entries.ID);
    const encryptDict = pdfSecurityResolvedDict(objects, encryptValue);
    if (!encryptDict) {
        // Do not hand an unresolved security envelope to the plain stream decoder.
        if (encryptValue!=null) {
            const detail={code:'pdf-container.type',field:'Encrypt',objectRef:'trailer'};
            throw Object.assign(new Error('Invalid PDF encryption dictionary'),{code:detail.code,detail});
        }
        return {
            snapshot: {
                encrypted: false,
                cryptFilters: [],
                fileIds,
                decryption: { status: 'not-encrypted' },
            },
        };
    }
    const filter = pdfSecurityNameOrUndefined(encryptDict.entries.Filter);
    const subFilter = pdfSecurityNameOrUndefined(encryptDict.entries.SubFilter);
    const publicKeyHandler = inspectPdfPublicKeyHandler(objects, encryptDict, filter, subFilter);
    const cryptFilters = parsePdfCryptFilters(objects, encryptDict, Boolean(publicKeyHandler));
    const snapshot: PdfSecuritySnapshot = {
        encrypted: true,
        cryptFilters,
        fileIds,
        decryption: {
            status: 'unsupported',
            reason: 'Password-based Standard Security Handler decryption requires a password.',
        },
    };
    const version = pdfSecurityNumberOrUndefined(encryptDict.entries.V);
    const revisionValue = pdfSecurityNumberOrUndefined(encryptDict.entries.R);
    const keyLengthBits = pdfSecurityNumberOrUndefined(encryptDict.entries.Length);
    const permissions = pdfSecurityNumberOrUndefined(encryptDict.entries.P);
    const encryptMetadataValue = pdfSecurityBooleanOrUndefined(encryptDict.entries.EncryptMetadata);
    const streamFilter = pdfSecurityNameOrUndefined(encryptDict.entries.StmF);
    const stringFilter = pdfSecurityNameOrUndefined(encryptDict.entries.StrF);
    const embeddedFileFilter = pdfSecurityNameOrUndefined(encryptDict.entries.EFF);
    if (filter)
        snapshot.filter = filter;
    if (subFilter)
        snapshot.subFilter = subFilter;
    if (typeof version === 'number')
        snapshot.version = version;
    if (typeof revisionValue === 'number')
        snapshot.revision = revisionValue;
    if (typeof keyLengthBits === 'number')
        snapshot.keyLengthBits = keyLengthBits;
    if (typeof permissions === 'number')
        snapshot.permissions = permissions;
    if (typeof encryptMetadataValue === 'boolean')
        snapshot.encryptMetadata = encryptMetadataValue;
    if (streamFilter)
        snapshot.streamFilter = streamFilter;
    if (stringFilter)
        snapshot.stringFilter = stringFilter;
    if (embeddedFileFilter)
        snapshot.embeddedFileFilter = embeddedFileFilter;
    const standardSecurity = parsePdfStandardSecurityEntries(encryptDict);
    if (standardSecurity) {
        snapshot.standardSecurity = standardSecurity;
    }
    if (publicKeyHandler) {
        snapshot.publicKeyHandler = publicKeyHandler;
        snapshot.decryption = { status: 'unsupported', reason: 'The PDF public-key security handler requires an authorized recipient certificate and private key.' };
    }
    if (cryptFilters.some(filter => filter.method === 'AESV4')) snapshot.extensionAlgorithms = ['AES-GCM'];
    const integrity = inspectPdfMacDeclaration(encryptDict, trailer);
    if (integrity) snapshot.integrity = integrity;
    if (filter === 'Standard' && integrity) snapshot.decryption = { status: 'unsupported', reason: 'The PDF declares a document integrity MAC that has not been verified.' };
    if (filter && filter !== 'Standard' && !publicKeyHandler) {
        snapshot.decryption = { status: 'unsupported', reason: `${filter} security handler decryption is not active for this parser invocation.` };
    }
    const recipient = options.recipient;
    const legacyRecipient = subFilter === 'adbe.pkcs7.s4' && version === 2 && recipient?.method === 'RC4'
        && recipient.filter === 'Encrypt' && !integrity;
    const recipientMethod = legacyRecipient ? 'RC4' : version === 5 ? 'AESV3' : version === 4 ? 'AESV2' : undefined;
    const recipientKeyLength = legacyRecipient ? (keyLengthBits ?? 40) / 8 : recipientMethod === 'AESV3' ? 32 : 16;
    const recipientUsesAttachmentFilter = recipient?.attachmentOnly === true && version === 4
        && (streamFilter ?? 'Identity') === 'Identity' && (stringFilter ?? 'Identity') === 'Identity'
        && embeddedFileFilter === recipient.filter;
    const recipientUsesDocumentFilter = recipient && !recipient.attachmentOnly && streamFilter === recipient.filter
        && stringFilter === recipient.filter && (embeddedFileFilter ?? streamFilter) === recipient.filter;
    const recipientMacRequired = recipientMethod === 'AESV3' && recipient && ((recipient.permissions & 0xfffff000) >>> 0) === 0xffffe000;
    const recipientHasVerifiableMac = recipientMethod === 'AESV3' && integrity?.status === 'declared'
        && integrity.location === 'Standalone' && options.originalBytes;
    const supportedCryptFilter = subFilter === 'adbe.pkcs7.s5' && (recipientUsesAttachmentFilter || recipientUsesDocumentFilter)
        && cryptFilters.some(entry => entry.name === recipient.filter && entry.method === recipientMethod);
    if (publicKeyHandler && filter === 'Adobe.PubSec' && recipientMethod
        && (!(integrity || recipientMacRequired) || recipientHasVerifiableMac)
        && recipient?.method === recipientMethod && recipient.fileKey?.length === recipientKeyLength
        && (legacyRecipient || supportedCryptFilter)) {
        const provider = options.environmentBonds?.requireById('mokrew.trait.environment.cryptography');
        const cryptography = provider && 'createHash' in provider ? provider : undefined;
        if (!cryptography?.createDecipheriv || !cryptography?.createHash) throw new TypeError('Certificate-encrypted PDF parsing requires Cryptography');
        if (recipientHasVerifiableMac) {
            verifyPdfStandaloneMac(options.originalBytes,encryptDict,trailer,recipient.fileKey,cryptography);
            snapshot.integrity = { ...integrity, status:'validated' };
        }
        const key = Buffer.from(recipient.fileKey);
        snapshot.permissions = recipient.permissions;
        snapshot.encryptMetadata = recipient.encryptMetadata;
        snapshot.keyLengthBits = recipientKeyLength * 8;
        snapshot.decryption = { status:'authenticated', authenticatedAs:recipient.permissions & 2 ? 'owner' : 'user',
            method:recipientMethod, keyLengthBits:recipientKeyLength * 8 };
        const decryptor: PdfStandardDecryptor = { cryptography, fileKey:key, encryptMetadata:recipient.encryptMetadata,
            streamMethod:recipientUsesAttachmentFilter ? 'Identity' : recipientMethod,
            stringMethod:recipientUsesAttachmentFilter ? 'Identity' : recipientMethod, embeddedFileMethod:recipientMethod,
            methodForFilter: (name: string) => !legacyRecipient && name === 'Identity' ? 'Identity'
                : !legacyRecipient && name === recipient.filter ? recipientMethod : 'Unsupported',
            resolve: value => resolvePdfValue(objects, value) };
        return {
            snapshot, ...optionalField('encryptObjectKey', pdfSecurityEncryptObjectKey(encryptValue)),
            close() { key.fill(0); },
            decryptValue(value, objectNumber, generationNumber) {
                return decryptPdfStandardValue(value, objectNumber, generationNumber, decryptor);
            },
        };
    }
    if (typeof options.password === 'undefined' || filter !== 'Standard') {
        return { snapshot, ...optionalField('encryptObjectKey', pdfSecurityEncryptObjectKey(encryptValue)) };
    }
    const revision = pdfSecurityNumberOrUndefined(encryptDict.entries.R) ?? 0;
    const provider = options.environmentBonds?.requireById('mokrew.trait.environment.cryptography');
    const cryptography = provider && 'createHash' in provider ? provider : undefined;
    if (!cryptography?.createHash || !cryptography?.createDecipheriv ||
        !cryptography?.createCipheriv) {
        throw new TypeError('Encrypted PDF parsing requires a Cryptography Environment Bond endpoint');
    }
    const authentication = authenticatePdfStandardSecurity(encryptDict, fileIdBuffers, options.password, cryptography, cryptFilters);
    if (!authentication) {
        throw new InvalidPdfPassword();
    }
    const encryptObjectKey = pdfSecurityEncryptObjectKey(encryptValue);
    try {
        // Older producers wrote only the low access bits, leaving all reserved high bits
        // clear. Interpret bit 13 as a MAC declaration only in a well-formed permission word.
        const macPermissionMask = 0xfffff000;
        const requiredMacPermissions = 0xffffe000;
        const macRequired = revision >= 6 && permissions !== undefined && Number.isInteger(permissions) &&
            ((permissions & macPermissionMask) >>> 0) === requiredMacPermissions;
        if (integrity || macRequired) {
            if (integrity?.status !== 'declared' || !options.originalBytes || !integrity.location) {
                snapshot.decryption = { status: 'unsupported', reason: 'Required document integrity MAC is unavailable or uses an unsupported location.' };
                authentication.fileKey.fill(0);
                return { snapshot, ...optionalField('encryptObjectKey', encryptObjectKey) };
            }
            if (integrity.location === 'Standalone') {
                verifyPdfStandaloneMac(options.originalBytes,encryptDict,trailer,authentication.fileKey,cryptography);
            } else {
                const coverage = options.attachedMacCoverage?.(integrity.signatureRef);
                verifyPdfAttachedMac(options.originalBytes,encryptDict,coverage,authentication.fileKey,cryptography);
            }
            snapshot.integrity = { ...integrity, status:'validated' };
        }
    }
    catch (error) {
        authentication.fileKey.fill(0);
        throw error;
    }
    const encryptMetadata = pdfSecurityBooleanOrUndefined(encryptDict.entries.EncryptMetadata) ?? true;
    const keyLengthBytes = pdfStandardKeyLengthBytes(encryptDict, revision, cryptFilters);
    const stringMethod = pdfCryptMethodForFilter(cryptFilters, stringFilter, revision);
    const streamMethod = pdfCryptMethodForFilter(cryptFilters, streamFilter, revision);
    const embeddedFileMethod = pdfCryptMethodForFilter(cryptFilters, embeddedFileFilter ?? streamFilter, revision);
    if (stringMethod === 'Unsupported' || streamMethod === 'Unsupported' || embeddedFileMethod === 'Unsupported') {
        snapshot.decryption = { status: 'unsupported', reason: 'The selected PDF crypt filter is not implemented by the native PDF parser.' };
        authentication.fileKey.fill(0);
        return { snapshot, ...optionalField('encryptObjectKey', encryptObjectKey) };
    }
    const primaryMethod = [streamMethod, stringMethod, embeddedFileMethod].includes('AESV4') ? 'AESV4'
        : [streamMethod, stringMethod, embeddedFileMethod].includes('AESV3')
        ? 'AESV3'
        : [streamMethod, stringMethod, embeddedFileMethod].includes('AESV2') ? 'AESV2'
        : [streamMethod, stringMethod, embeddedFileMethod].includes('RC4') ? 'RC4' : 'Identity';
    snapshot.decryption = {
        status: 'authenticated',
        authenticatedAs: authentication.authenticatedAs,
        method: primaryMethod,
        keyLengthBits: keyLengthBytes * 8,
    };
    const decryptor: PdfStandardDecryptor = {
        cryptography,
        fileKey: authentication.fileKey,
        encryptMetadata,
        stringMethod,
        streamMethod,
        embeddedFileMethod,
        methodForFilter: (name: string) => pdfCryptMethodForFilter(cryptFilters,name,revision),
        resolve: value => resolvePdfValue(objects,value),
    };
    return {
        snapshot,
        ...optionalField('encryptObjectKey', encryptObjectKey),
        close() { authentication.fileKey.fill(0); },
        decryptValue(value, objectNumber, generationNumber) {
            return decryptPdfStandardValue(value, objectNumber, generationNumber, decryptor);
        },
    };
}
