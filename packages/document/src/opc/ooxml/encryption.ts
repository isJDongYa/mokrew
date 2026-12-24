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
import type { OoxmlXmlElement } from './types.js';
import CFB from 'cfb';
import { readOoxmlArchive } from '../opc/package.js';
import { childOoxmlElements, getOoxmlAttribute, parseOoxmlXml } from './xmlAst.js';

const CFB_MAGIC = Uint8Array.from([0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1]);
const AGILE_VERSION = Uint8Array.from([0x04, 0x00, 0x04, 0x00, 0x40, 0x00, 0x00, 0x00]);
const ENCRYPTION_NAMESPACE = 'http://schemas.microsoft.com/office/2006/encryption';
const PASSWORD_NAMESPACE = 'http://schemas.microsoft.com/office/2006/keyEncryptor/password';
const PACKAGE_CHUNK_SIZE = 4096;
const DEFAULT_MAX_ENCRYPTED_BYTES = 512 * 1024 * 1024;
const DEFAULT_MAX_DECRYPTED_BYTES = 1024 * 1024 * 1024;
const DEFAULT_MAX_SPIN_COUNT = 1_000_000;
const BLOCK_KEY = Buffer.from([0x14, 0x6e, 0x0b, 0xe7, 0xab, 0xac, 0xd0, 0xd6]);
const VERIFIER_INPUT_BLOCK_KEY = Buffer.from([0xfe, 0xa7, 0xd2, 0x76, 0x3b, 0x4b, 0x9e, 0x79]);
const VERIFIER_HASH_BLOCK_KEY = Buffer.from([0xd7, 0xaa, 0x0f, 0x6d, 0x30, 0x61, 0x34, 0x4e]);
const HMAC_KEY_BLOCK_KEY = Buffer.from([0x5f, 0xb2, 0xad, 0x01, 0x0c, 0xb9, 0xe1, 0xf6]);
const HMAC_VALUE_BLOCK_KEY = Buffer.from([0xa0, 0x67, 0x7f, 0x02, 0xb2, 0x2c, 0x84, 0x33]);

type OfficeCrypto = Pick<typeof import('node:crypto'),
    'createCipheriv' | 'createDecipheriv' | 'createHash' | 'createHmac' | 'timingSafeEqual'>;
interface EntropySource { bytes(size: number): Uint8Array }
interface OfficeEncryptionOptions {
    cryptography?: OfficeCrypto;
    entropy?: EntropySource;
    password?: string;
    packIri?: boolean;
    maxEncryptedBytes?: number;
    maxDecryptedBytes?: number;
    spinCount?: number;
    maxSpinCount?: number;
}
type AgileInfo = ReturnType<typeof parseAgileEncryptionInfo>;
type CipherParameters = ReturnType<typeof encryptionParameters>;
type EncryptedContainer = { encryptionInfo: Buffer; encryptedPackage: Buffer };
type EncryptionMetadata = AgileInfo['dataIntegrity'] & Pick<AgileInfo['key'],
    'encryptedVerifierHashInput' | 'encryptedVerifierHashValue' | 'encryptedKeyValue'> & {
    package: CipherParameters;
    key: CipherParameters;
};

export class OfficeEncryptionError extends Error {
    readonly code: string;
    constructor(code: string, message: string, options?: ErrorOptions) {
        super(message, options);
        this.name = 'OfficeEncryptionError';
        this.code = code;
    }
}

export function inspectOfficeCompoundContainer(input: Uint8Array, maximumBytes = DEFAULT_MAX_ENCRYPTED_BYTES) {
    if (!isOfficeCompoundContainer(input)) return undefined;
    if (input.byteLength > maximumBytes)
        throw encryptionError('OFFICE_ENCRYPTION_RESOURCE_LIMIT', `Office compound package size limit exceeded: ${input.byteLength} > ${maximumBytes}`);
    const compound = readCompoundContainer(input);
    const encryptionInfo = CFB.find(compound, '/EncryptionInfo')?.content;
    const encryptedPackage = CFB.find(compound, '/EncryptedPackage')?.content;
    if (encryptionInfo || encryptedPackage) {
        if (!encryptionInfo || !encryptedPackage || encryptionInfo.length < 8)
            throw encryptionError('CORRUPT_OFFICE_ENCRYPTED_PACKAGE', 'Encrypted Office package has an incomplete encryption directory');
        const info = Buffer.from(encryptionInfo);
        const major = info.readUInt16LE(0);
        const minor = info.readUInt16LE(2);
        const version = `${major}.${minor}`;
        const method = major === 4 && minor === 4 ? 'agile' : minor === 2 && [2, 3, 4].includes(major) ? 'standard' : 'unknown';
        return Object.freeze({ kind: 'encrypted', method, version, encryptionInfo: info, encryptedPackage: Buffer.from(encryptedPackage) });
    }
    const wordDocument = CFB.find(compound, '/WordDocument')?.content;
    if (wordDocument?.[0] === 0xec && wordDocument[1] === 0xa5) return Object.freeze({ kind: 'legacy-word' });
    const presentation = CFB.find(compound, '/PowerPoint Document')?.content;
    const currentUser = CFB.find(compound, '/Current User')?.content;
    if (presentation && presentation.length >= 8 && currentUser && currentUser.length >= 8
        && (itemAt(currentUser, 2) | itemAt(currentUser, 3) << 8) === 0x0ff6) {
        return Object.freeze({ kind: 'legacy-presentation' });
    }
    const workbook = CFB.find(compound, '/Workbook')?.content ?? CFB.find(compound, '/Book')?.content;
    return Object.freeze({ kind: 'other-compound', ...(hasLegacySpreadsheetBof(workbook) ? { legacySpreadsheet: true } : {}) });
}

export function hasLegacySpreadsheetBof(input: Uint8Array | readonly number[] | undefined) {
    if (!input || input.length < 8) return false;
    const record = itemAt(input, 0) | itemAt(input, 1) << 8;
    if (![0x0009, 0x0209, 0x0409, 0x0809].includes(record)) return false;
    const bytes = itemAt(input, 2) | itemAt(input, 3) << 8;
    const role = itemAt(input, 6) | itemAt(input, 7) << 8;
    return bytes >= 4 && bytes + 4 <= input.length && [0x0005, 0x0010, 0x0020, 0x0040].includes(role);
}

export function isOfficeCompoundContainer(input: Uint8Array) {
    return input.byteLength >= CFB_MAGIC.length
        && CFB_MAGIC.every((byte, index) => input[index] === byte);
}

export function decryptOfficeOpenXmlPackage(input: Uint8Array, options: OfficeEncryptionOptions = {}) {
    const maxEncryptedBytes = positiveLimit(options.maxEncryptedBytes, DEFAULT_MAX_ENCRYPTED_BYTES, 'maxEncryptedBytes');
    const container = inspectOfficeCompoundContainer(input, maxEncryptedBytes);
    if (container?.kind !== 'encrypted')
        throw encryptionError('NOT_ENCRYPTED_OFFICE_PACKAGE', 'The Office input is not an encrypted CFB package');
    if (container.method === 'unknown')
        throw encryptionError('UNSUPPORTED_OFFICE_ENCRYPTION', `Unsupported Office encryption version ${container.version}`);
    const password = validatedPassword(options.password);
    const runtime = requireEncryptionRuntime(options);
    const maxDecryptedBytes = positiveLimit(options.maxDecryptedBytes, DEFAULT_MAX_DECRYPTED_BYTES, 'maxDecryptedBytes');
    const output = container.method === 'standard'
        ? decryptStandardPackage(container, password, maxDecryptedBytes, runtime.cryptography)
        : decryptAgilePackage(container, password, options, maxDecryptedBytes, runtime.cryptography);
    try {
        readOoxmlArchive(output, { ...optionalField('packIri', options.packIri) });
    }
    catch (cause) {
        throw encryptionError('CORRUPT_OFFICE_ENCRYPTED_PACKAGE', 'Decrypted Office payload is not a valid OOXML package', cause);
    }
    return output;
}

function decryptAgilePackage(container: EncryptedContainer, password: string, options: OfficeEncryptionOptions, maxDecryptedBytes: number, cryptography: OfficeCrypto) {
    const parameters = parseAgileEncryptionInfo(container.encryptionInfo, options, cryptography);
    const passwordHash = derivePasswordHash(password, parameters.key, cryptography);
    const passwordKey = derivePasswordKey(passwordHash, parameters.key, BLOCK_KEY, cryptography);
    assertPassword(passwordHash, parameters, cryptography);
    const packageKey = crypt(false, passwordKey, parameters.key.salt, parameters.key.encryptedKeyValue, cryptography)
        .subarray(0, parameters.package.keyBits / 8);
    assertDataIntegrity(container.encryptedPackage, packageKey, parameters, cryptography);
    return decryptPackage(container.encryptedPackage, packageKey, parameters.package, maxDecryptedBytes, cryptography);
}

function decryptStandardPackage(container: { encryptionInfo: Buffer; encryptedPackage: Buffer }, password: string, maxDecryptedBytes: number, cryptography: OfficeCrypto) {
    const { encryptionInfo: info, encryptedPackage: stream } = container;
    if (info.byteLength < 12) throw encryptionError('CORRUPT_OFFICE_ENCRYPTED_PACKAGE', 'Standard Office encryption header is truncated');
    const headerSize = info.readUInt32LE(8);
    const verifier = 12 + headerSize;
    if (headerSize < 32 || verifier + 72 > info.byteLength || info.readUInt32LE(verifier) !== 16 || info.readUInt32LE(verifier + 36) !== 20)
        throw encryptionError('CORRUPT_OFFICE_ENCRYPTED_PACKAGE', 'Standard Office encryption verifier is malformed');
    const flags = info.readUInt32LE(4);
    const algorithm = info.readUInt32LE(20);
    const keyBits = info.readUInt32LE(28);
    const aes = new Map([[0x660e, 128], [0x660f, 192], [0x6610, 256]]);
    if (!aes.has(algorithm) || aes.get(algorithm) !== keyBits || info.readUInt32LE(24) !== 0x8004
        || flags !== info.readUInt32LE(12) || (flags & 0x34) !== 0x24)
        throw encryptionError('UNSUPPORTED_OFFICE_ENCRYPTION', 'Standard Office encryption requires AES and SHA-1');
    const parameters = { salt: info.subarray(verifier + 4, verifier + 20), spinCount: 50_000, hashAlgorithm: 'sha1' };
    const initial = derivePasswordHash(password, parameters, cryptography);
    const final = hash(cryptography, 'sha1', initial, uint32(0));
    const expanded = [0x36, 0x5c].map(pad => {
        const block = Buffer.alloc(64, pad);
        for (let index = 0; index < final.length; index++) block[index] = itemAt(block, index) ^ itemAt(final, index);
        return hash(cryptography, 'sha1', block);
    });
    const key = Buffer.concat(expanded).subarray(0, keyBits / 8);
    const decipher = (bytes: Uint8Array) => {
        const operation = cryptography.createDecipheriv(`aes-${keyBits}-ecb`, key, null);
        operation.setAutoPadding(false);
        return Buffer.concat([operation.update(bytes), operation.final()]);
    };
    const check = decipher(info.subarray(verifier + 20, verifier + 36));
    const expected = decipher(info.subarray(verifier + 40, verifier + 72)).subarray(0, 20);
    if (!cryptography.timingSafeEqual(expected, hash(cryptography, 'sha1', check)))
        throw encryptionError('INVALID_OFFICE_PASSWORD', 'The Office document password is incorrect');
    if (stream.byteLength < 8) throw encryptionError('CORRUPT_OFFICE_ENCRYPTED_PACKAGE', 'Standard Office package is truncated');
    const length = Number(stream.readBigUInt64LE(0));
    if (!Number.isSafeInteger(length) || length > maxDecryptedBytes)
        throw encryptionError('OFFICE_ENCRYPTION_RESOURCE_LIMIT', `Decrypted Office package size limit exceeded: ${length} > ${maxDecryptedBytes}`);
    if (stream.byteLength !== 8 + Math.ceil(length / 16) * 16)
        throw encryptionError('CORRUPT_OFFICE_ENCRYPTED_PACKAGE', 'Standard Office package ciphertext length does not match its header');
    return decipher(stream.subarray(8)).subarray(0, length);
}

export function encryptOfficeOpenXmlPackage(input: Uint8Array, options: OfficeEncryptionOptions = {}) {
    const password = validatedPassword(options.password);
    const runtime = requireEncryptionRuntime(options, { entropy: true });
    const spinCount = boundedSpinCount(options.spinCount ?? 100_000, options.maxSpinCount);
    const plaintext = Buffer.from(input);
    readOoxmlArchive(plaintext, { ...optionalField('packIri', options.packIri) });
    const packageParameters = encryptionParameters(entropyBytes(runtime.entropy, 16), 0);
    const keyParameters = encryptionParameters(entropyBytes(runtime.entropy, 16), spinCount);
    const packageKey = entropyBytes(runtime.entropy, 32);
    const encryptedPackage = encryptPackage(plaintext, packageKey, packageParameters, runtime.cryptography);
    const hmacKey = entropyBytes(runtime.entropy, packageParameters.hashSize);
    const hmacValue = runtime.cryptography.createHmac(packageParameters.hashAlgorithm, hmacKey).update(encryptedPackage).digest();
    const encryptedHmacKey = crypt(true, packageKey, deriveIv(packageParameters, HMAC_KEY_BLOCK_KEY, runtime.cryptography), hmacKey, runtime.cryptography);
    const encryptedHmacValue = crypt(true, packageKey, deriveIv(packageParameters, HMAC_VALUE_BLOCK_KEY, runtime.cryptography), hmacValue, runtime.cryptography);
    const passwordParameters = { ...keyParameters, keyBits: 256 };
    const passwordHash = derivePasswordHash(password, passwordParameters, runtime.cryptography);
    const passwordKey = derivePasswordKey(passwordHash, passwordParameters, BLOCK_KEY, runtime.cryptography);
    const verifierInput = entropyBytes(runtime.entropy, 16);
    const verifierHash = hash(runtime.cryptography, passwordParameters.hashAlgorithm, verifierInput);
    const encryptedVerifierHashInput = crypt(
        true,
        derivePasswordKey(passwordHash, passwordParameters, VERIFIER_INPUT_BLOCK_KEY, runtime.cryptography),
        passwordParameters.salt,
        verifierInput,
        runtime.cryptography,
    );
    const encryptedVerifierHashValue = crypt(
        true,
        derivePasswordKey(passwordHash, passwordParameters, VERIFIER_HASH_BLOCK_KEY, runtime.cryptography),
        passwordParameters.salt,
        verifierHash,
        runtime.cryptography,
    );
    const encryptedKeyValue = crypt(true, passwordKey, passwordParameters.salt, packageKey, runtime.cryptography);
    const encryptionInfo = Buffer.concat([
        Buffer.from(AGILE_VERSION),
        Buffer.from(buildAgileEncryptionXml({
            encryptedHmacKey,
            encryptedHmacValue,
            encryptedKeyValue,
            encryptedVerifierHashInput,
            encryptedVerifierHashValue,
            key: passwordParameters,
            package: packageParameters,
        }), 'utf8'),
    ]);
    const container = CFB.utils.cfb_new();
    CFB.utils.cfb_add(container, 'EncryptionInfo', encryptionInfo);
    CFB.utils.cfb_add(container, 'EncryptedPackage', encryptedPackage);
    CFB.utils.cfb_del(container, '\u0001Sh33tJ5');
    const output: unknown = CFB.write(container, { type: 'buffer' });
    if (!(output instanceof Uint8Array)) throw new TypeError('Compound file writer did not return bytes');
    return Buffer.from(output);
}

function readCompoundContainer(input: Uint8Array) {
    try {
        return CFB.read(Buffer.from(input.buffer, input.byteOffset, input.byteLength), { type: 'buffer' });
    }
    catch (cause) {
        throw encryptionError('CORRUPT_OFFICE_ENCRYPTED_PACKAGE', 'Encrypted Office CFB container is malformed', cause);
    }
}

function parseAgileEncryptionInfo(buffer: Buffer, options: OfficeEncryptionOptions, cryptography: OfficeCrypto) {
    if (buffer.byteLength < AGILE_VERSION.length)
        throw encryptionError('CORRUPT_OFFICE_ENCRYPTED_PACKAGE', 'Office EncryptionInfo stream is truncated');
    if (!AGILE_VERSION.slice(0, 4).every((byte, index) => buffer[index] === byte)) {
        const major = buffer.readUInt16LE(0);
        const minor = buffer.readUInt16LE(2);
        throw encryptionError('UNSUPPORTED_OFFICE_ENCRYPTION', `Unsupported Office encryption version ${major}.${minor}; Agile 4.4 is required`);
    }
    const xml = buffer.subarray(8).toString('utf8').replace(/^\uFEFF/u, '').replace(/\0+$/u, '');
    if (xml.length > 2 * 1024 * 1024 || /<!DOCTYPE/iu.test(xml))
        throw encryptionError('CORRUPT_OFFICE_ENCRYPTED_PACKAGE', 'Office EncryptionInfo XML is unsafe or exceeds its size limit');
    let document: ReturnType<typeof parseOoxmlXml>;
    try {
        document = parseOoxmlXml(xml, 'EncryptionInfo');
    }
    catch (cause) {
        throw encryptionError('CORRUPT_OFFICE_ENCRYPTED_PACKAGE', 'Office EncryptionInfo XML is malformed', cause);
    }
    const root = childOoxmlElements(document, ENCRYPTION_NAMESPACE, 'encryption')[0];
    const keyData = childOoxmlElements(root ?? document, ENCRYPTION_NAMESPACE, 'keyData')[0];
    const dataIntegrity = childOoxmlElements(root ?? document, ENCRYPTION_NAMESPACE, 'dataIntegrity')[0];
    const keyEncryptors = childOoxmlElements(root ?? document, ENCRYPTION_NAMESPACE, 'keyEncryptors')[0];
    const passwordEncryptor = childOoxmlElements(keyEncryptors ?? document, ENCRYPTION_NAMESPACE, 'keyEncryptor')
        .find((element) => getOoxmlAttribute(element, undefined, 'uri') === PASSWORD_NAMESPACE);
    const encryptedKey = childOoxmlElements(passwordEncryptor ?? document, PASSWORD_NAMESPACE, 'encryptedKey')[0];
    if (!root || !keyData || !dataIntegrity || !encryptedKey)
        throw encryptionError('UNSUPPORTED_OFFICE_ENCRYPTION', 'Office Agile EncryptionInfo does not contain a password key encryptor and data integrity record');
    const packageParameters = parsedParameters(keyData, false, options, cryptography);
    const keyParameters = parsedParameters(encryptedKey, true, options, cryptography);
    return {
        package: packageParameters,
        key: {
            ...keyParameters,
            encryptedKeyValue: base64Attribute(encryptedKey, 'encryptedKeyValue'),
            encryptedVerifierHashInput: base64Attribute(encryptedKey, 'encryptedVerifierHashInput'),
            encryptedVerifierHashValue: base64Attribute(encryptedKey, 'encryptedVerifierHashValue'),
        },
        dataIntegrity: {
            encryptedHmacKey: base64Attribute(dataIntegrity, 'encryptedHmacKey'),
            encryptedHmacValue: base64Attribute(dataIntegrity, 'encryptedHmacValue'),
        },
    };
}

function parsedParameters(element: OoxmlXmlElement, passwordKey: boolean, options: OfficeEncryptionOptions, cryptography: OfficeCrypto) {
    const cipherAlgorithm = requiredAttribute(element, 'cipherAlgorithm');
    const cipherChaining = requiredAttribute(element, 'cipherChaining');
    const hashAlgorithm = requiredAttribute(element, 'hashAlgorithm').toLowerCase();
    if (cipherAlgorithm !== 'AES' || cipherChaining !== 'ChainingModeCBC')
        throw encryptionError('UNSUPPORTED_OFFICE_ENCRYPTION', `Unsupported Office cipher ${cipherAlgorithm}/${cipherChaining}`);
    if (!['sha1', 'sha256', 'sha384', 'sha512'].includes(hashAlgorithm))
        throw encryptionError('UNSUPPORTED_OFFICE_ENCRYPTION', `Unsupported Office hash algorithm ${hashAlgorithm}`);
    const blockSize = integerAttribute(element, 'blockSize', 16, 16);
    const keyBits = integerAttribute(element, 'keyBits', 128, 256);
    if (![128, 192, 256].includes(keyBits))
        throw encryptionError('UNSUPPORTED_OFFICE_ENCRYPTION', `Unsupported Office AES key size ${keyBits}`);
    const salt = base64Attribute(element, 'saltValue');
    const saltSize = integerAttribute(element, 'saltSize', 1, 65536);
    if (salt.length !== saltSize || salt.length !== blockSize)
        throw encryptionError('CORRUPT_OFFICE_ENCRYPTED_PACKAGE', 'Office encryption salt size does not match blockSize and saltSize');
    const hashSize = integerAttribute(element, 'hashSize', 1, 1024);
    if (hash(cryptography, hashAlgorithm, Buffer.alloc(0)).length !== hashSize)
        throw encryptionError('CORRUPT_OFFICE_ENCRYPTED_PACKAGE', 'Office encryption hashSize does not match hashAlgorithm');
    return {
        blockSize,
        cipherAlgorithm,
        cipherChaining,
        hashAlgorithm,
        hashSize,
        keyBits,
        salt,
        spinCount: passwordKey ? boundedSpinCount(integerAttribute(element, 'spinCount', 1, 10_000_000), options.maxSpinCount) : 0,
    };
}

function encryptionParameters(salt: Buffer, spinCount: number) {
    return {
        blockSize: 16,
        cipherAlgorithm: 'AES',
        cipherChaining: 'ChainingModeCBC',
        hashAlgorithm: 'sha512',
        hashSize: 64,
        keyBits: 256,
        salt,
        spinCount,
    };
}

function assertPassword(passwordHash: Buffer, parameters: AgileInfo, cryptography: OfficeCrypto) {
    const inputKey = derivePasswordKey(passwordHash, parameters.key, VERIFIER_INPUT_BLOCK_KEY, cryptography);
    const hashKey = derivePasswordKey(passwordHash, parameters.key, VERIFIER_HASH_BLOCK_KEY, cryptography);
    const verifierInput = crypt(false, inputKey, parameters.key.salt, parameters.key.encryptedVerifierHashInput, cryptography).subarray(0, parameters.key.salt.length);
    const verifierHash = crypt(false, hashKey, parameters.key.salt, parameters.key.encryptedVerifierHashValue, cryptography).subarray(0, parameters.key.hashSize);
    const actual = hash(cryptography, parameters.key.hashAlgorithm, verifierInput);
    if (actual.length !== verifierHash.length || !cryptography.timingSafeEqual(actual, verifierHash))
        throw encryptionError('INVALID_OFFICE_PASSWORD', 'The Office document password is incorrect');
}

function assertDataIntegrity(encryptedPackage: Uint8Array, packageKey: Buffer, parameters: AgileInfo, cryptography: OfficeCrypto) {
    const hmacKey = crypt(
        false,
        packageKey,
        deriveIv(parameters.package, HMAC_KEY_BLOCK_KEY, cryptography),
        parameters.dataIntegrity.encryptedHmacKey,
        cryptography,
    ).subarray(0, parameters.package.hashSize);
    const expected = crypt(
        false,
        packageKey,
        deriveIv(parameters.package, HMAC_VALUE_BLOCK_KEY, cryptography),
        parameters.dataIntegrity.encryptedHmacValue,
        cryptography,
    );
    const actualHash = cryptography.createHmac(parameters.package.hashAlgorithm, hmacKey).update(encryptedPackage).digest();
    const expectedHash = expected.subarray(0, parameters.package.hashSize);
    if (actualHash.length !== expectedHash.length || !cryptography.timingSafeEqual(actualHash, expectedHash))
        throw encryptionError('OFFICE_ENCRYPTION_INTEGRITY_FAILURE', 'Encrypted Office package failed its data-integrity check');
}

function derivePasswordHash(password: string, parameters: Pick<CipherParameters, 'hashAlgorithm' | 'spinCount' | 'salt'>, cryptography: OfficeCrypto) {
    let value = hash(cryptography, parameters.hashAlgorithm, parameters.salt, Buffer.from(password, 'utf16le'));
    const iteration = Buffer.alloc(4);
    for (let index = 0; index < parameters.spinCount; index += 1) {
        iteration.writeUInt32LE(index);
        value = hash(cryptography, parameters.hashAlgorithm, iteration, value);
    }
    return value;
}

function derivePasswordKey(passwordHash: Buffer, parameters: CipherParameters, blockKey: Buffer<ArrayBuffer>, cryptography: OfficeCrypto) {
    return fitKey(hash(cryptography, parameters.hashAlgorithm, passwordHash, blockKey), parameters.keyBits / 8);
}

function deriveIv(parameters: CipherParameters, blockKey: Buffer | number, cryptography: OfficeCrypto) {
    return fitKey(hash(cryptography, parameters.hashAlgorithm, parameters.salt, Buffer.isBuffer(blockKey) ? blockKey : uint32(blockKey)), parameters.blockSize);
}

function encryptPackage(input: Buffer, key: Buffer, parameters: CipherParameters, cryptography: OfficeCrypto) {
    const chunks: Buffer[] = [];
    for (let offset = 0, index = 0; offset < input.length; offset += PACKAGE_CHUNK_SIZE, index += 1) {
        const chunk = padBlock(input.subarray(offset, Math.min(input.length, offset + PACKAGE_CHUNK_SIZE)), parameters.blockSize);
        chunks.push(crypt(true, key, deriveIv(parameters, index, cryptography), chunk, cryptography));
    }
    const length = Buffer.alloc(8);
    length.writeBigUInt64LE(BigInt(input.length));
    return Buffer.concat([length, ...chunks]);
}

function decryptPackage(input: Buffer, key: Buffer, parameters: CipherParameters, maxDecryptedBytes: number, cryptography: OfficeCrypto) {
    if (input.length < 8)
        throw encryptionError('CORRUPT_OFFICE_ENCRYPTED_PACKAGE', 'EncryptedPackage stream is truncated');
    const length = input.readBigUInt64LE(0);
    if (length > BigInt(Number.MAX_SAFE_INTEGER) || length > BigInt(maxDecryptedBytes))
        throw encryptionError('OFFICE_ENCRYPTION_RESOURCE_LIMIT', `Decrypted Office package size limit exceeded: ${length} > ${maxDecryptedBytes}`);
    const outputLength = Number(length);
    const chunks: Buffer[] = [];
    let encryptedOffset = 8;
    for (let plainOffset = 0, index = 0; plainOffset < outputLength; plainOffset += PACKAGE_CHUNK_SIZE, index += 1) {
        const plainLength = Math.min(PACKAGE_CHUNK_SIZE, outputLength - plainOffset);
        const encryptedLength = Math.ceil(plainLength / parameters.blockSize) * parameters.blockSize;
        const chunk = input.subarray(encryptedOffset, encryptedOffset + encryptedLength);
        if (chunk.length !== encryptedLength)
            throw encryptionError('CORRUPT_OFFICE_ENCRYPTED_PACKAGE', 'EncryptedPackage stream ends before the declared plaintext length');
        chunks.push(crypt(false, key, deriveIv(parameters, index, cryptography), chunk, cryptography).subarray(0, plainLength));
        encryptedOffset += encryptedLength;
    }
    if (encryptedOffset !== input.length)
        throw encryptionError('CORRUPT_OFFICE_ENCRYPTED_PACKAGE', 'EncryptedPackage stream has trailing ciphertext');
    return Buffer.concat(chunks, outputLength);
}

function crypt(encrypt: boolean, key: Buffer, iv: Buffer, input: Uint8Array, cryptography: OfficeCrypto) {
    if (input.length % 16 !== 0)
        throw encryptionError('CORRUPT_OFFICE_ENCRYPTED_PACKAGE', 'Office AES input is not block aligned');
    try {
        const transform = encrypt
            ? cryptography.createCipheriv(`aes-${key.length * 8}-cbc`, key, iv)
            : cryptography.createDecipheriv(`aes-${key.length * 8}-cbc`, key, iv);
        transform.setAutoPadding(false);
        return Buffer.concat([transform.update(input), transform.final()]);
    }
    catch (cause) {
        throw encryptionError('CORRUPT_OFFICE_ENCRYPTED_PACKAGE', 'Office AES operation failed', cause);
    }
}

function buildAgileEncryptionXml(value: EncryptionMetadata) {
    const parameters = (item: CipherParameters) => `saltSize="${item.salt.length}" blockSize="${item.blockSize}" keyBits="${item.keyBits}" hashSize="${item.hashSize}" cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="${item.hashAlgorithm.toUpperCase()}" saltValue="${item.salt.toString('base64')}"`;
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><encryption xmlns="${ENCRYPTION_NAMESPACE}" xmlns:p="${PASSWORD_NAMESPACE}"><keyData ${parameters(value.package)}/><dataIntegrity encryptedHmacKey="${value.encryptedHmacKey.toString('base64')}" encryptedHmacValue="${value.encryptedHmacValue.toString('base64')}"/><keyEncryptors><keyEncryptor uri="${PASSWORD_NAMESPACE}"><p:encryptedKey spinCount="${value.key.spinCount}" ${parameters(value.key)} encryptedVerifierHashInput="${value.encryptedVerifierHashInput.toString('base64')}" encryptedVerifierHashValue="${value.encryptedVerifierHashValue.toString('base64')}" encryptedKeyValue="${value.encryptedKeyValue.toString('base64')}"/></keyEncryptor></keyEncryptors></encryption>`;
}

function hash(cryptography: OfficeCrypto, algorithm: string, ...values: Uint8Array[]) {
    const digest = cryptography.createHash(algorithm);
    for (const value of values)
        digest.update(value);
    return digest.digest();
}

function fitKey(value: Buffer, size: number) {
    if (value.length === size)
        return Buffer.from(value);
    if (value.length > size)
        return value.subarray(0, size);
    const output = Buffer.alloc(size, 0x36);
    (value).copy(output);
    return output;
}

function padBlock(value: Buffer, blockSize: number) {
    if (value.length % blockSize === 0)
        return Buffer.from(value);
    const output = Buffer.alloc(Math.ceil(value.length / blockSize) * blockSize);
    value.copy(output);
    return output;
}

function uint32(value: number) {
    const output = Buffer.alloc(4);
    output.writeUInt32LE(value);
    return output;
}

function requireEncryptionRuntime(options: OfficeEncryptionOptions, requirements: { entropy?: boolean } = {}) {
    const cryptography = options.cryptography;
    const operations: (keyof OfficeCrypto)[] = [
        'createCipheriv',
        'createDecipheriv',
        'createHash',
        'createHmac',
        'timingSafeEqual',
    ];
    const missing = operations.filter((operation) => typeof cryptography?.[operation] !== 'function');
    if (!cryptography || missing.length > 0) {
        throw encryptionError(
            'OFFICE_ENCRYPTION_CAPABILITY_REQUIRED',
            `Office encryption requires explicit Soil cryptography operations: ${missing.join(', ')}`,
        );
    }
    const entropy = options.entropy;
    if (requirements.entropy === true && typeof entropy?.bytes !== 'function') {
        throw encryptionError(
            'OFFICE_ENCRYPTION_CAPABILITY_REQUIRED',
            'Office encryption requires an explicit Soil entropy bytes operation',
        );
    }
    return Object.freeze({ cryptography, entropy });
}

function entropyBytes(entropy: EntropySource | undefined, size: number) {
    if (!entropy) throw encryptionError('OFFICE_ENCRYPTION_CAPABILITY_REQUIRED', 'Missing entropy source');
    let value: Uint8Array;
    try {
        value = entropy.bytes(size);
    }
    catch (cause) {
        throw encryptionError('OFFICE_ENCRYPTION_CAPABILITY_FAILURE', 'Office encryption entropy provider failed', cause);
    }
    if (!(value instanceof Uint8Array) || value.byteLength !== size) {
        throw encryptionError(
            'OFFICE_ENCRYPTION_CAPABILITY_FAILURE',
            `Office encryption entropy provider must return exactly ${size} bytes`,
        );
    }
    return Buffer.from(value);
}

function requiredAttribute(element: OoxmlXmlElement | undefined, name: string): string {
    const value = element && getOoxmlAttribute(element, undefined, name)?.trim();
    if (!value)
        throw encryptionError('CORRUPT_OFFICE_ENCRYPTED_PACKAGE', `Office EncryptionInfo attribute is missing: ${name}`);
    return value;
}

function integerAttribute(element: OoxmlXmlElement | undefined, name: string, minimum: number, maximum: number): number {
    const raw = requiredAttribute(element, name);
    if (!/^\d+$/u.test(raw))
        throw encryptionError('CORRUPT_OFFICE_ENCRYPTED_PACKAGE', `Office EncryptionInfo integer is invalid: ${name}`);
    const value = Number(raw);
    if (!Number.isSafeInteger(value) || value < minimum || value > maximum)
        throw encryptionError('CORRUPT_OFFICE_ENCRYPTED_PACKAGE', `Office EncryptionInfo integer is out of range: ${name}`);
    return value;
}

function base64Attribute(element: OoxmlXmlElement, name: string) {
    const raw = requiredAttribute(element, name);
    const value = Buffer.from(raw, 'base64');
    if (value.length === 0 || value.toString('base64') !== raw)
        throw encryptionError('CORRUPT_OFFICE_ENCRYPTED_PACKAGE', `Office EncryptionInfo base64 is invalid: ${name}`);
    return value;
}

function validatedPassword(password: string | undefined) {
    if (typeof password !== 'string' || password.length === 0)
        throw encryptionError('OFFICE_PASSWORD_REQUIRED', 'A password is required to open or encrypt this Office document');
    if (Array.from(password).length > 255)
        throw new TypeError('Office document passwords cannot exceed 255 Unicode characters');
    return password;
}

function boundedSpinCount(value: number | undefined, configuredMaximum = DEFAULT_MAX_SPIN_COUNT) {
    const maximum = positiveLimit(configuredMaximum, DEFAULT_MAX_SPIN_COUNT, 'maxSpinCount');
    if (value === undefined || !Number.isSafeInteger(value) || value <= 0 || value > 10_000_000)
        throw new TypeError('Office Agile spinCount must be an integer from 1 through 10000000');
    if (value > maximum)
        throw encryptionError('OFFICE_ENCRYPTION_RESOURCE_LIMIT', `Office Agile spinCount limit exceeded: ${value} > ${maximum}`);
    return value;
}

function positiveLimit(value: number | undefined, fallback: number, label: string) {
    const candidate = value ?? fallback;
    if (!Number.isSafeInteger(candidate) || candidate <= 0)
        throw new TypeError(`Office encryption ${label} must be a positive safe integer`);
    return candidate;
}

function encryptionError(code: string, message: string, cause?: unknown) {
    return new OfficeEncryptionError(code, message, cause ? { cause } : undefined);
}
