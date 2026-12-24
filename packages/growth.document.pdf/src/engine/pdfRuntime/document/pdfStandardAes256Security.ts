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
import type { PdfStandardAes256AuthenticationResult } from '../pdfTypes.js';
import type { PdfDictValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfBooleanValue, pdfNumericValue, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { pdfSecurityStringBuffer } from './pdfSecurityValues.js';
import { preparePdfPassword } from './pdfPasswordPreparation.js';
function sha256(data: Buffer, cryptography: typeof import('node:crypto')): Buffer {
    return cryptography.createHash('sha256').update(data).digest();
}
function sha384(data: Buffer, cryptography: typeof import('node:crypto')): Buffer {
    return cryptography.createHash('sha384').update(data).digest();
}
function sha512(data: Buffer, cryptography: typeof import('node:crypto')): Buffer {
    return cryptography.createHash('sha512').update(data).digest();
}
function aesCbcNoPadding(algorithm: 'aes-128-cbc' | 'aes-256-cbc', key: Buffer, data: Buffer, encrypt: boolean, cryptography: typeof import('node:crypto'), iv: Buffer = Buffer.alloc(16)): Buffer {
    const cipher = encrypt
        ? cryptography.createCipheriv(algorithm, key, iv)
        : cryptography.createDecipheriv(algorithm, key, iv);
    cipher.setAutoPadding(false);
    return Buffer.concat([cipher.update(data), cipher.final()]);
}
function aes256EcbNoPadding(key: Buffer, data: Buffer, encrypt: boolean, cryptography: typeof import('node:crypto')): Buffer {
    const cipher = encrypt
        ? cryptography.createCipheriv('aes-256-ecb', key, null)
        : cryptography.createDecipheriv('aes-256-ecb', key, null);
    cipher.setAutoPadding(false);
    return Buffer.concat([cipher.update(data), cipher.final()]);
}
function aes256PasswordHash(revision: number, password: Buffer, salt: Buffer, userKey: Buffer | null, cryptography: typeof import('node:crypto')): Buffer {
    const userBytes = userKey ? userKey.subarray(0, 48) : Buffer.alloc(0);
    let key = sha256(Buffer.concat([password.subarray(0, 127), salt, userBytes]), cryptography);
    if (revision === 5) {
        return key;
    }
    let encrypted: Buffer = Buffer.from([0]);
    let round = 0;
    while (round < 64 || round < (encrypted[encrypted.length - 1] ?? 0) + 32) {
        const sequence = Buffer.concat([password.subarray(0, 127), key, userBytes]);
        const repeated = Buffer.alloc(sequence.length * 64);
        for (let index = 0; index < 64; index += 1) {
            sequence.copy(repeated, index * sequence.length);
        }
        encrypted = aesCbcNoPadding('aes-128-cbc', key.subarray(0, 16), repeated, true, cryptography, key.subarray(16,32));
        const remainder = encrypted.subarray(0, 16).reduce((sum, byte) => sum + byte, 0) % 3;
        key = remainder === 0 ? sha256(encrypted, cryptography) : remainder === 1 ? sha384(encrypted, cryptography) : sha512(encrypted, cryptography);
        round += 1;
    }
    return key.subarray(0, 32);
}
function validateAes256Perms(fileKey: Buffer, permsEntry: Buffer, permissions: number, encryptMetadata: boolean, cryptography: typeof import('node:crypto')): void {
    if (permsEntry.length < 16) {
        throw new Error('PDF Standard security Perms entry must be 16 bytes for AES-256 revisions');
    }
    const clearPerms = aes256EcbNoPadding(fileKey, permsEntry.subarray(0, 16), false, cryptography);
    if (clearPerms.readUInt32LE(0) !== (permissions >>> 0)) {
        throw new Error('PDF Standard security Perms permissions do not match the encryption dictionary');
    }
    if (!clearPerms.subarray(4, 8).equals(Buffer.from([0xff, 0xff, 0xff, 0xff]))) {
        throw new Error('PDF Standard security Perms reserved bytes are invalid');
    }
    if (clearPerms[8] !== (encryptMetadata ? 0x54 : 0x46)) {
        throw new Error('PDF Standard security Perms EncryptMetadata flag does not match the encryption dictionary');
    }
    if (clearPerms.toString('latin1', 9, 12) !== 'adb') {
        throw new Error('PDF Standard security Perms validation marker is invalid');
    }
}
function authenticateAes256Password(revision: number, password: Buffer, ownerEntry: Buffer, userEntry: Buffer, ownerEncryptionEntry: Buffer, userEncryptionEntry: Buffer, permsEntry: Buffer, permissions: number, encryptMetadata: boolean, cryptography: typeof import('node:crypto')): PdfStandardAes256AuthenticationResult | null {
    const user = userEntry.subarray(0, 48);
    const userValidationHash = aes256PasswordHash(revision, password, user.subarray(32, 40), null, cryptography);
    if (userValidationHash.subarray(0, 32).equals(user.subarray(0, 32))) {
        const fileKey = aesCbcNoPadding('aes-256-cbc', aes256PasswordHash(revision, password, user.subarray(40, 48), null, cryptography), userEncryptionEntry.subarray(0, 32), false, cryptography);
        validateAes256Perms(fileKey, permsEntry, permissions, encryptMetadata, cryptography);
        return { fileKey, authenticatedAs: 'user' };
    }
    const owner = ownerEntry.subarray(0, 48);
    const ownerValidationHash = aes256PasswordHash(revision, password, owner.subarray(32, 40), user, cryptography);
    if (ownerValidationHash.subarray(0, 32).equals(owner.subarray(0, 32))) {
        const fileKey = aesCbcNoPadding('aes-256-cbc', aes256PasswordHash(revision, password, owner.subarray(40, 48), user, cryptography), ownerEncryptionEntry.subarray(0, 32), false, cryptography);
        validateAes256Perms(fileKey, permsEntry, permissions, encryptMetadata, cryptography);
        return { fileKey, authenticatedAs: 'owner' };
    }
    return null;
}
export function authenticatePdfStandardAes256Security(encryptDict: PdfDictValue, password: string, cryptography: typeof import('node:crypto')): PdfStandardAes256AuthenticationResult | null {
    const revision = pdfNumericValue(encryptDict.entries.R) ?? 0;
    const ownerEntry = pdfSecurityStringBuffer(encryptDict.entries.O);
    const userEntry = pdfSecurityStringBuffer(encryptDict.entries.U);
    const ownerEncryptionEntry = pdfSecurityStringBuffer(encryptDict.entries.OE);
    const userEncryptionEntry = pdfSecurityStringBuffer(encryptDict.entries.UE);
    const permsEntry = pdfSecurityStringBuffer(encryptDict.entries.Perms);
    const permissions = pdfNumericValue(encryptDict.entries.P);
    if (!ownerEntry
        || ownerEntry.length < 48
        || !userEntry
        || userEntry.length < 48
        || !ownerEncryptionEntry
        || ownerEncryptionEntry.length < 32
        || !userEncryptionEntry
        || userEncryptionEntry.length < 32
        || !permsEntry
        || permsEntry.length < 16
        || permissions === null || !Number.isInteger(permissions) || permissions < -0x80000000 || permissions > 0xffffffff) {
        throw new Error('PDF Standard security AES-256 revisions require O, U, OE, UE, and Perms entries');
    }
    const raw = Buffer.from(password, 'utf8');
    let prepared: Buffer;
    try { prepared = preparePdfPassword(password) } catch { prepared = raw }
    try {
        const attempts = prepared.equals(raw) ? [raw] : [raw,prepared];
        for (const attempt of attempts) {
            const result = authenticateAes256Password(revision, attempt.subarray(0,127), ownerEntry, userEntry, ownerEncryptionEntry,
                userEncryptionEntry, permsEntry, permissions, pdfBooleanValue(encryptDict.entries.EncryptMetadata) ?? true, cryptography);
            if (result) return result;
        }
        return null;
    } finally { prepared.fill(0); raw.fill(0) }
}

export function buildPdfStandardAes256Entries(fileKey: Buffer, userPassword: string, ownerPassword: string, permissions: number, encryptMetadata: boolean, cryptography: typeof import('node:crypto')) {
    const credential = (password: string, existingUserKey: Buffer<ArrayBuffer> | undefined) => {
        const salt = cryptography.randomBytes(16);
        const prepared = preparePdfPassword(password);
        const hash = aes256PasswordHash(6, prepared, salt.subarray(0, 8), existingUserKey ?? null, cryptography);
        const wrappingKey = aes256PasswordHash(6, prepared, salt.subarray(8), existingUserKey ?? null, cryptography);
        try {
            return { hash: Buffer.concat([hash, salt]), key: aesCbcNoPadding('aes-256-cbc', wrappingKey, fileKey, true, cryptography) };
        } finally { wrappingKey.fill(0); prepared.fill(0); hash.fill(0) }
    };
    const user = credential(userPassword, undefined);
    const owner = credential(ownerPassword, user.hash);
    const clear = cryptography.randomBytes(16);
    clear.writeInt32LE(permissions);
    clear.fill(0xff, 4, 8);
    clear[8] = encryptMetadata ? 0x54 : 0x46;
    clear.write('adb', 9, 3, 'latin1');
    const perms = aes256EcbNoPadding(fileKey, clear, true, cryptography);
    clear.fill(0);
    return { U: user.hash, UE: user.key, O: owner.hash, OE: owner.key, Perms: perms };
}
