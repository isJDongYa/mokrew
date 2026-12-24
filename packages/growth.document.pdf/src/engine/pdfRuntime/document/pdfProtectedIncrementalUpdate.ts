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
import type { PdfHexBytes, PdfOutputDict, PdfOutputValue } from '@mokrew/document/pdf/document/pdfIncrementalUpdate';
import type { PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { isList } from '@mokrew/contracts/field-values';
import type { PdfDictValue } from '@mokrew/document/pdf/syntax/pdfValues';
import * as cryptography from 'node:crypto';
import { isPdfDict, isPdfRef, isPdfStream, objectKey } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfCryptParameterName } from './pdfCryptParameters.js';
import { pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { encodePdfTextStringHex } from '@mokrew/document/pdf/syntax/pdfTextString';
import type { PdfDocumentModel } from './pdfDocumentModel.js';
import type { PdfRecipientKey } from './pdfPublicKeyProtection.js';
import { effectivePdfVersion } from '@mokrew/document/pdf/document/pdfVersion';
import { authenticatePdfStandardSecurity, pdfAes128ObjectKey, pdfCryptMethodForFilter } from './pdfStandardSecurity.js';
import { parsePdfFileIdBuffers } from './pdfSecurityValues.js';
import { sealPdfStandaloneMac, verifyPdfStandaloneMac } from './pdfStandaloneMac.js';
import { visitSupersededPdfObjects } from '@mokrew/document/pdf/document/pdfObjectGraph';

type Reference = { objectNumber: number; generationNumber: number };
type CryptSelection = { name: string; method: 'AESV2' | 'AESV3' | 'AESV4' | 'Identity' };
type ExplicitCryptProtection = CryptSelection & { key: Buffer };

function filterNames(model: PdfDocumentModel, dictionary: PdfDictValue['entries']) {
  const filter = model.resolve(dictionary.Filter);
  return isList(filter) ? filter : filter == null ? [] : [filter];
}

function existingCryptFilter(model: PdfDocumentModel, dictionary: PdfDictValue['entries'],
  select: (name?: string) => string): CryptSelection | undefined {
  const filters = filterNames(model, dictionary);
  if (!filters.some(filter => pdfNameValue(model.resolve(filter)) === 'Crypt')) return;
  const raw = model.resolve(dictionary.DecodeParms);
  const name = pdfCryptParameterName(isList(raw) ? raw[0] : raw, value=>model.resolve(value));
  const method = select(name);
  if (method !== 'Identity' && method !== 'AESV2' && method !== 'AESV3' && method !== 'AESV4') {
    throw new Error('Unsupported explicit crypt filter in a protected PDF');
  }
  return { name, method };
}

function streamWithExplicitCrypt(
  model: PdfDocumentModel, entries: PdfDictValue['entries'], selection: CryptSelection,
): PdfDictValue['entries'] {
  const filters = filterNames(model, entries);
  const raw = model.resolve(entries.DecodeParms);
  const params = isList(raw) ? raw : filters.length ? [raw ?? null] : [];
  const aligned = filters.map((_, index) => params[index] ?? null);
  return {
    ...entries,
    Filter: [{ kind:'name', value:'Crypt' }, ...filters],
    DecodeParms: [{ kind:'dict', entries:{ Type:{ kind:'name', value:'CryptFilterDecodeParms' },
      Name:{ kind:'name', value:selection.name } } }, ...aligned],
  };
}

function existingGcmNonces(document: PdfDocumentModel) {
  const nonces = new Set<string>();
  const remember = (data: Buffer) => {
    if (data.length >= 28) nonces.add(data.toString('hex',0,12));
  };
  const visit = (value: unknown) => {
    if (typeof value === 'string') remember(Buffer.from(value.slice(0,28),'latin1'));
    else if (isList(value)) value.forEach(visit);
    else if (isPdfStream(value)) {
      const { data, dict } = value;
      remember(data);
      visit(dict);
    } else if (isPdfDict(value)) Object.values((value).entries).forEach(visit);
  };
  // The locked model contains ciphertext. Its object streams account for all compressed objects.
  for (const { value } of document.objects.values()) visit(value);
  visitSupersededPdfObjects(document.originalBytes,document.xref,visit);
  return nonces;
}

/** Holds an authenticated owner key for a single protected editing session. */
export function createPdfProtectedIncrementalUpdate(
  locked: PdfDocumentModel, authenticated: PdfDocumentModel, credential: string | PdfRecipientKey,
) {
  const security = authenticated.security;
  const reference = locked.trailer.entries.Encrypt;
  const encryption = locked.resolve(reference);
  const ids = locked.resolve(locked.trailer.entries.ID);
  const publicKey = security.filter === 'Adobe.PubSec' && security.subFilter === 'adbe.pkcs7.s5';
  const standard = security.filter === 'Standard';
  const method = security.version === 5 && (publicKey || security.revision === 6) ? 'AESV3'
    : security.version === 4 && (publicKey || standard && security.revision === 4) ? 'AESV2'
      : !publicKey && security.version === 6 && security.revision === 7 ? 'AESV4' : undefined;
  const keyLength = method === 'AESV2' ? 16 : 32;
  if (locked.originalBytes !== authenticated.originalBytes && !locked.originalBytes.equals(authenticated.originalBytes)
    || !publicKey && !standard || method === undefined
    || security.decryption.status !== 'authenticated' || security.decryption.authenticatedAs !== 'owner'
    || security.decryption.method !== method || security.decryption.keyLengthBits !== keyLength * 8
    || security.integrity && (security.integrity.location !== 'Standalone' || security.integrity.status !== 'validated')
    || (!isPdfRef(reference) && !isPdfDict(reference)) || !isPdfDict(encryption)
    || !isList(ids) || ids.length!==2 || ids.some(id=>typeof id!=='string')) return;
  const firstId=ids[0];
  if (typeof firstId !== 'string') return;
  const { stringFilter, streamFilter, embeddedFileFilter } = security;
  const revision = publicKey ? method === 'AESV2' ? 4 : 6 : security.revision;
  if(revision===undefined)return;
  const selected = (filter?: string) => pdfCryptMethodForFilter(security.cryptFilters, filter, revision);
  const stringMethod = selected(stringFilter);
  const streamMethod = selected(streamFilter);
  const embeddedFileMethod = selected(embeddedFileFilter ?? streamFilter);
  if (![stringMethod,streamMethod,embeddedFileMethod].every(selected=>selected===method || selected==='Identity')) return;
  if (standard && method === 'AESV2') {
    const version = effectivePdfVersion(authenticated);
    const standardFilter = security.cryptFilters.find(filter => filter.name === 'StdCF');
    if (!['1.6','1.7','2.0'].includes(version ?? '') || standardFilter?.method !== 'AESV2'
      || (standardFilter.authEvent ?? 'DocOpen') !== 'DocOpen') return;
  }

  let fileKey: Buffer | undefined;
  if (publicKey && typeof credential !== 'string') {
    const credentialFilter = credential.attachmentOnly ? embeddedFileFilter : streamFilter;
    if (!(credential.permissions & 2) || credential.fileKey.length !== keyLength || credential.method !== method
      || credential.filter !== credentialFilter) return;
    fileKey = Buffer.from(credential.fileKey);
  } else if (!publicKey && typeof credential === 'string') {
    const authentication = authenticatePdfStandardSecurity(encryption, parsePdfFileIdBuffers(ids), credential, cryptography, security.cryptFilters);
    if (authentication?.authenticatedAs === 'owner' && authentication.fileKey.length === keyLength) fileKey = authentication.fileKey;
    else authentication?.fileKey.fill(0);
  }
  if (!fileKey) return;
  let nonces: Set<string> | undefined;
  const salt = encryption.entries.KDFSalt;
  let integrityDigest: string | undefined;
  try {
    if (method === 'AESV4') nonces = existingGcmNonces(locked);
    if (security.integrity) {
      if (typeof salt !== 'string' || salt.length !== 32) throw new Error('Missing PDF MAC salt');
      integrityDigest = verifyPdfStandaloneMac(locked.originalBytes,encryption,locked.trailer,fileKey,cryptography);
    }
  } catch {
    fileKey.fill(0);
    return;
  }
  const encryptionKey = isPdfRef(reference) ? objectKey(reference.objectNumber, reference.generationNumber) : undefined;
  function protectBytes(clear: Buffer, key: Buffer) {
    if (nonces) {
      let nonce: Buffer, id: string;
      do {
        nonce = cryptography.randomBytes(12);
        id = nonce.toString('hex');
      } while (nonces.has(id));
      nonces.add(id);
      const cipher = cryptography.createCipheriv('aes-256-gcm',key,nonce,{authTagLength:16});
      return Buffer.concat([nonce,cipher.update(clear),cipher.final(),cipher.getAuthTag()]);
    }
    const iv = cryptography.randomBytes(16);
    const cipher = cryptography.createCipheriv(method === 'AESV2' ? 'aes-128-cbc' : 'aes-256-cbc', key, iv);
    return Buffer.concat([iv, cipher.update(clear), cipher.final()]);
  }
  function protectDictionary(entries: PdfDictValue['entries'], model: PdfDocumentModel, key: Buffer): PdfOutputDict {
    return { kind:'dict', entries:Object.fromEntries(Object.entries(entries)
      .map(([name, entry]) => [name, protectValue(entry, model, key)])) };
  }
  function protectValue(value: PdfValue | PdfHexBytes, model: PdfDocumentModel, key: Buffer, explicit?: ExplicitCryptProtection): PdfOutputValue {
    if (typeof value === 'string') {
      if (stringMethod==='Identity') return value;
      const clear = /[^\u0000-\u00ff]/u.test(value)
        ? Buffer.from(encodePdfTextStringHex(value), 'hex')
        : Buffer.from(value, 'latin1');
      try { return { kind:'hex-bytes', data:protectBytes(clear, key) } }
      finally { clear.fill(0) }
    }
    if (value && typeof value === 'object' && 'kind' in value && value.kind === 'hex-bytes') {
      return stringMethod === 'Identity' ? value : { kind:'hex-bytes', data:protectBytes(value.data, key) };
    }
    if (isList(value)) return value.map(entry => protectValue(entry, model, key));
    if (isPdfDict(value)) return protectDictionary(value.entries, model, key);
    if (isPdfStream(value)) {
      const { dict, data } = value;
      const type = pdfNameValue(model.resolve(dict.entries.Type));
      if (type === 'XRef' || type === 'ObjStm' || dict.entries.F !== undefined
        || filterNames(model, dict.entries).some(filter => pdfNameValue(model.resolve(filter)) === 'Crypt')) {
        throw new Error('The PDF edit attempted to write an unsupported protected stream');
      }
      const entries = explicit ? streamWithExplicitCrypt(model, dict.entries, explicit) : dict.entries;
      const streamCrypto = explicit?.method ?? (type==='EmbeddedFile' ? embeddedFileMethod : streamMethod);
      const shouldEncrypt = (security.encryptMetadata !== false || type !== 'Metadata') && streamCrypto===method;
      return {
        kind:'stream', dict:protectDictionary(entries, model, key),
        data:shouldEncrypt ? protectBytes(data, explicit?.key ?? key) : data,
      };
    }
    return value;
  }
  return {
    matches(model: PdfDocumentModel) { return model === authenticated },
    protectObject(model: PdfDocumentModel, { objectNumber, generationNumber }: Reference, value: PdfValue | PdfHexBytes) {
      if (!fileKey) throw new Error('The protected PDF editing session has ended');
      const key = objectKey(objectNumber, generationNumber);
      if (key === encryptionKey) throw new Error('An ordinary PDF edit cannot replace the protection dictionary');
      const previous = locked.objects.get(key)?.value;
      const explicit = isPdfStream(previous) ? existingCryptFilter(locked, previous.dict.entries, selected) : undefined;
      const objectEncryptionKey = method === 'AESV2'
        ? pdfAes128ObjectKey(fileKey, objectNumber, generationNumber, cryptography) : fileKey;
      try { return protectValue(value, model, objectEncryptionKey, explicit && {...explicit,key:fileKey}); }
      finally { if (objectEncryptionKey !== fileKey) objectEncryptionKey.fill(0); }
    },
    trailer(): Record<string, PdfOutputValue> {
      return {
        Encrypt:reference,
        ID:[{ kind:'hex-bytes', data:Buffer.from(firstId,'latin1') },{ kind:'hex-bytes', data:cryptography.randomBytes(16) }],
      };
    },
    seal: typeof salt === 'string' && integrityDigest ? (prefix: Buffer[], suffix: Buffer) => {
      if (!fileKey) throw new Error('The protected PDF editing session has ended');
      return sealPdfStandaloneMac(prefix,suffix,fileKey,Buffer.from(salt,'latin1'),integrityDigest,cryptography);
    } : undefined,
    close() {
      fileKey?.fill(0);
      fileKey = undefined;
      nonces?.clear();
    },
  };
}
