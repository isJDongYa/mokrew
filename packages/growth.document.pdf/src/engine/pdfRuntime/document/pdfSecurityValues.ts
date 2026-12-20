// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/document/pdfSecurityValues.mjs
import { pdfArrayValue, pdfBooleanValue, pdfDictFromValue, pdfDictValue, pdfNameValue, pdfNumericValue, resolvePdfValue, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfRef, objectKey, } from '@mokrew/document/pdf/syntax/pdfValues';
export function pdfSecurityStringToHex(value) {
    return Buffer.from(value, 'latin1').toString('hex');
}
export function pdfSecurityHexStringValue(value) {
    return typeof value === 'string' ? pdfSecurityStringToHex(value) : undefined;
}
export function pdfSecurityNumberOrUndefined(value) {
    return pdfNumericValue(value) ?? undefined;
}
export function pdfSecurityBooleanOrUndefined(value) {
    return pdfBooleanValue(value) ?? undefined;
}
export function pdfSecurityNameOrUndefined(value) {
    return pdfNameValue(value) ?? undefined;
}
export function pdfSecurityResolvedDict(objects, value) {
    return pdfDictFromValue(resolvePdfValue(objects, value));
}
export function parsePdfFileIds(value) {
    return pdfArrayValue(value).flatMap((entry) => (typeof entry === 'string' ? [pdfSecurityStringToHex(entry)] : []));
}
export function parsePdfFileIdBuffers(value) {
    return pdfArrayValue(value).flatMap((entry) => (typeof entry === 'string' ? [Buffer.from(entry, 'latin1')] : []));
}
export function pdfSecurityStringBuffer(value) {
    return typeof value === 'string' ? Buffer.from(value, 'latin1') : null;
}
export function parsePdfCryptFilters(objects, encryptDict, publicKey = false) {
    const cryptFilterDict = pdfDictFromValue(pdfDictValue(objects, encryptDict, 'CF'));
    if (!cryptFilterDict) {
        return [];
    }
    return Object.entries(cryptFilterDict.entries).flatMap(([name, value]) => {
        const dict = pdfSecurityResolvedDict(objects, value);
        if (!dict) {
            return [];
        }
        const snapshot = { name };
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
export function parsePdfStandardSecurityEntries(encryptDict) {
    const standardSecurity = {};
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
export function pdfSecurityEncryptObjectKey(value) {
    return isPdfRef(value) ? objectKey(value.objectNumber, value.generationNumber) : undefined;
}
