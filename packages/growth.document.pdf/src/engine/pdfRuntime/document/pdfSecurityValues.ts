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
import type { PdfCryptFilterSnapshot, PdfSecuritySnapshot } from '../pdfTypes.js';
import type { PdfDictValue, PdfIndirectObject, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfArrayValue, pdfBooleanValue, pdfDictFromValue, pdfDictValue, pdfNameValue, pdfNumericValue, resolvePdfValue, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfRef, objectKey, } from '@mokrew/document/pdf/syntax/pdfValues';
export function pdfSecurityStringToHex(value: string): string {
    return Buffer.from(value, 'latin1').toString('hex');
}
export function pdfSecurityHexStringValue(value: unknown): string | undefined {
    return typeof value === 'string' ? pdfSecurityStringToHex(value) : undefined;
}
export function pdfSecurityNumberOrUndefined(value: unknown): number | undefined {
    return pdfNumericValue(value) ?? undefined;
}
export function pdfSecurityBooleanOrUndefined(value: unknown): boolean | undefined {
    return pdfBooleanValue(value) ?? undefined;
}
export function pdfSecurityNameOrUndefined(value: unknown): string | undefined {
    return pdfNameValue(value) ?? undefined;
}
export function pdfSecurityResolvedDict(objects: Map<string, PdfIndirectObject>, value: PdfValue | undefined): PdfDictValue | null {
    return pdfDictFromValue(resolvePdfValue(objects, value));
}
export function parsePdfFileIds(value: PdfValue | undefined): string[] {
    return pdfArrayValue(value).flatMap((entry) => (typeof entry === 'string' ? [pdfSecurityStringToHex(entry)] : []));
}
export function parsePdfFileIdBuffers(value: PdfValue | undefined): Buffer[] {
    return pdfArrayValue(value).flatMap((entry) => (typeof entry === 'string' ? [Buffer.from(entry, 'latin1')] : []));
}
export function pdfSecurityStringBuffer(value: unknown): Buffer | null {
    return typeof value === 'string' ? Buffer.from(value, 'latin1') : null;
}
export function parsePdfCryptFilters(objects: Map<string, PdfIndirectObject>, encryptDict: PdfDictValue, publicKey = false): PdfCryptFilterSnapshot[] {
    const cryptFilterDict = pdfDictFromValue(pdfDictValue(objects, encryptDict, 'CF'));
    if (!cryptFilterDict) {
        return [];
    }
    return Object.entries(cryptFilterDict.entries).flatMap(([name, value]) => {
        const dict = pdfSecurityResolvedDict(objects, value);
        if (!dict) {
            return [];
        }
        const snapshot: PdfCryptFilterSnapshot = { name };
        const method = pdfSecurityNameOrUndefined(dict.entries.CFM);
        const length = pdfSecurityNumberOrUndefined(dict.entries.Length);
        const authEvent = pdfSecurityNameOrUndefined(dict.entries.AuthEvent);
        if (method) {
            snapshot.method = method;
        }
        if (typeof length === 'number') {
            snapshot.lengthBytes = publicKey ? length / 8 : length;
        }
        if (authEvent) {
            snapshot.authEvent = authEvent;
        }
        return [snapshot];
    });
}
export function parsePdfStandardSecurityEntries(encryptDict: PdfDictValue): PdfSecuritySnapshot['standardSecurity'] {
    const standardSecurity: NonNullable<PdfSecuritySnapshot['standardSecurity']> = {};
    const owner = pdfSecurityHexStringValue(encryptDict.entries.O);
    const user = pdfSecurityHexStringValue(encryptDict.entries.U);
    const ownerEncryption = pdfSecurityHexStringValue(encryptDict.entries.OE);
    const userEncryption = pdfSecurityHexStringValue(encryptDict.entries.UE);
    const perms = pdfSecurityHexStringValue(encryptDict.entries.Perms);
    if (owner) {
        standardSecurity.owner = owner;
    }
    if (user) {
        standardSecurity.user = user;
    }
    if (ownerEncryption) {
        standardSecurity.ownerEncryption = ownerEncryption;
    }
    if (userEncryption) {
        standardSecurity.userEncryption = userEncryption;
    }
    if (perms) {
        standardSecurity.perms = perms;
    }
    return Object.keys(standardSecurity).length > 0 ? standardSecurity : undefined;
}
export function pdfSecurityEncryptObjectKey(value: PdfValue | undefined): string | undefined {
    return isPdfRef(value) ? objectKey(value.objectNumber, value.generationNumber) : undefined;
}
