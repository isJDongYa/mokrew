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
import { childOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import type { PptxModificationVerifier } from '../ast/modifyVerifier.js';

const portableAlgorithms = new Map([
  ['MD2', 'md2'], ['MD4', 'md4'], ['MD5', 'md5'], ['RIPEMD-128', 'ripemd128'], ['RIPEMD-160', 'ripemd160'],
  ['SHA-1', 'sha1'], ['SHA-256', 'sha256'], ['SHA-384', 'sha384'], ['SHA-512', 'sha512'], ['WHIRLPOOL', 'whirlpool'],
]);
const legacyAlgorithms = new Map([
  [1, 'md2'], [2, 'md4'], [3, 'md5'], [4, 'sha1'], [7, 'ripemd160'],
  [12, 'sha256'], [13, 'sha384'], [14, 'sha512'],
]);
const microsoftProviders = new Set([
  'Microsoft Base Cryptographic Provider v1.0',
  'Microsoft Enhanced Cryptographic Provider v1.0',
  'Microsoft Strong Cryptographic Provider',
  'Microsoft Enhanced RSA and AES Cryptographic Provider',
  'Microsoft Enhanced RSA and AES Cryptographic Provider (Prototype)',
]);
const hashRegistry = 'urn:mokrew:pptx:modify-verifier:hashes:1';
const providerRegistry = 'urn:mokrew:pptx:modify-verifier:providers:1';
const unsupported = Object.freeze({ kind: 'unsupported' } as const);
const passwordless = Object.freeze({ kind: 'passwordless' } as const);
const base64 = /^(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/]{2}==|[A-Za-z0-9+/]{3}=)?$/u;
const maxSpinCount = 1_000_000;
type ReadAttribute = (name: string) => string | undefined;

function unsigned(value: string | undefined): number | undefined {
  const lexical = value?.trim();
  if (lexical === undefined || !/^\+?\d+$/u.test(lexical)) return undefined;
  const number = Number(lexical);
  return number <= 0xffffffff ? number : undefined;
}

function encodedData(value: string): string | undefined {
  const clean = value.replace(/[ \t\r\n]/gu, '');
  return base64.test(clean) ? clean : undefined;
}

function hashVerifier(algorithm: string | undefined, read: ReadAttribute,
  fields: { hash: string; salt: string; spins: string }): PptxModificationVerifier {
  const encodedHash = read(fields.hash);
  if (!algorithm || encodedHash === undefined || encodedHash.length > 512) return unsupported;
  const hash = encodedData(encodedHash);
  const salt = encodedData(read(fields.salt) ?? '');
  const spins = unsigned(read(fields.spins) ?? '0');
  if (!hash || salt === undefined || spins === undefined || spins > maxSpinCount) return unsupported;
  return Object.freeze({ kind: 'hash', algorithm, hash, salt, spins });
}

function legacyAlgorithm(read: ReadAttribute): string | undefined {
  const namedProvider = read('cryptProvider');
  const extensionProvider = read('cryptProviderTypeExt');
  const extensionProviderSource = read('cryptProviderTypeExtSource');
  const registeredProvider = extensionProviderSource === providerRegistry && unsigned(extensionProvider) === 1;
  const defaultProvider = read('cryptProviderType');
  if (extensionProvider !== undefined || extensionProviderSource !== undefined) {
    if (!registeredProvider || namedProvider !== undefined) return undefined;
  } else if ((defaultProvider !== undefined && defaultProvider !== 'rsaAES' && defaultProvider !== 'rsaFull')
    || (namedProvider !== undefined && !microsoftProviders.has(namedProvider))) {
    return undefined;
  }

  const extensionAlgorithm = read('algIdExt');
  const extensionAlgorithmSource = read('algIdExtSource');
  if (extensionAlgorithm !== undefined || extensionAlgorithmSource !== undefined) {
    return registeredProvider && extensionAlgorithmSource === hashRegistry && unsigned(extensionAlgorithm) === 1
      ? 'sha3-256' : undefined;
  }
  const algorithmClass = read('cryptAlgorithmClass');
  const algorithmType = read('cryptAlgorithmType');
  if ((algorithmClass !== undefined && algorithmClass !== 'hash')
    || (algorithmType !== undefined && algorithmType !== 'typeAny')) return undefined;
  const sid = unsigned(read('cryptAlgorithmSid'));
  return sid === undefined ? undefined : legacyAlgorithms.get(sid);
}

export function parsePptxModificationVerifier(presentation: Parameters<typeof childOoxmlElements>[0],
  namespace: string, transitional: boolean): PptxModificationVerifier | undefined {
  const matches = childOoxmlElements(presentation, namespace, 'modifyVerifier');
  if (!matches.length) return undefined;
  if (matches.length !== 1) return unsupported;
  const read: ReadAttribute = name => getOoxmlAttribute(matches[0], '', name);
  const portableFields = { hash: 'hashValue', salt: 'saltValue', spins: 'spinValue' };
  if (!transitional || ['algorithmName', ...Object.values(portableFields)].some(name => read(name) !== undefined)) {
    // An authored portable verifier takes precedence. Malformed portable data
    // must not permit entry through a secondary Transitional verifier.
    return hashVerifier(portableAlgorithms.get(read('algorithmName') ?? ''), read, portableFields);
  }
  if (read('hashData') === undefined) return passwordless;
  return hashVerifier(legacyAlgorithm(read), read, { hash: 'hashData', salt: 'saltData', spins: 'spinCount' });
}
