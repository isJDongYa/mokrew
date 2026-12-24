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
import { isBox } from '@mokrew/contracts/pdf-values';
import { cmsContent } from './pdfSignatureAsn1.js';
import { fromBER } from 'asn1js';
import { ContentInfo, EnvelopedData } from 'pkijs';
import { type PdfValue, isPdfDict, isPdfRef } from '@mokrew/document/pdf/syntax/pdfValues';
import { resolvePdfValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { pdfSecurityNameOrUndefined, pdfSecurityResolvedDict } from './pdfSecurityValues.js';

const PUBLIC_KEY_FILTERS = new Set(['Adobe.PubSec', 'Adobe.PPKLite', 'Entrust.PPKEF']);
const PUBLIC_KEY_PROTOCOLS = new Set(['adbe.pkcs7.s3', 'adbe.pkcs7.s4', 'adbe.pkcs7.s5']);
const ENVELOPED_DATA = '1.2.840.113549.1.7.3';
const AUTHENTICATED_DATA = '1.2.840.113549.1.9.16.1.2';
const MAX_ENVELOPES = 256;
const MAX_CONTAINER_BYTES = 2 * 1024 * 1024;

function readCms(value: string) {
  if (value.length === 0 || value.length > MAX_CONTAINER_BYTES) return undefined;
  try {
    const bytes = Uint8Array.from(Buffer.from(value,'latin1'));
    const decoded = fromBER(bytes,{ maxDepth:32, maxNodes:16_384 });
    return decoded.offset === bytes.length ? new ContentInfo({ schema: decoded.result }) : undefined;
  } catch { return undefined; }
}

export type PdfPublicKeyHandler = {
  recipientEnvelopes: { location: string; byteLength: number; format: 'CMS EnvelopedData' | 'unrecognized'; recipientCount?: number }[];
  truncated: boolean;
};

export function inspectPdfPublicKeyHandler(objects: Map<string, import('@mokrew/document/pdf/syntax/pdfValues').PdfIndirectObject>, encryption: import('@mokrew/document/pdf/syntax/pdfValues').PdfDictValue, filter?: string, protocol?: string): PdfPublicKeyHandler | undefined {
  if (!PUBLIC_KEY_FILTERS.has(filter ?? '') && (filter === 'Standard' || !PUBLIC_KEY_PROTOCOLS.has(protocol ?? ''))) return undefined;
  const candidates: [string, PdfValue | undefined][] = [['Encrypt', encryption.entries.Recipients]];
  const cryptFilters = pdfSecurityResolvedDict(objects,encryption.entries.CF);
  for (const [name, reference] of Object.entries(cryptFilters?.entries ?? {})) {
    const dict = pdfSecurityResolvedDict(objects,reference);
    if (dict?.entries.Recipients !== undefined) candidates.push([name,dict.entries.Recipients]);
  }
  const recipientEnvelopes: PdfPublicKeyHandler['recipientEnvelopes'] = [];
  for (const [location, reference] of candidates) {
    const envelopes = resolvePdfValue(objects,reference);
    for (const entry of Array.isArray(envelopes) ? envelopes : [envelopes]) {
      const body = resolvePdfValue(objects,entry);
      if (typeof body !== 'string') continue;
      if (recipientEnvelopes.length === MAX_ENVELOPES) return {recipientEnvelopes,truncated:true};
      const cms = readCms(body);
      let format: 'CMS EnvelopedData' | 'unrecognized' = 'unrecognized';
      let recipientCount: number | undefined;
      if (cms?.contentType === ENVELOPED_DATA) {
        try {
          recipientCount = new EnvelopedData({schema:cmsContent(cms)}).recipientInfos.length;
          format = 'CMS EnvelopedData';
        } catch {}
      }
      recipientEnvelopes.push({ location, byteLength:body.length, format, ...(recipientCount === undefined ? {} : {recipientCount}) });
    }
  }
  return {recipientEnvelopes,truncated:false};
}

export type PdfMacDeclaration = {
  location?: 'Standalone' | 'AttachedToSig';
  signatureRef?: string;
  byteRange?: number[];
  kdfSaltBytes?: number;
  tokenBytes?: number;
  tokenType?: string;
  status: 'declared' | 'malformed' | 'validated';
};

export function inspectPdfMacDeclaration(encryption: import('@mokrew/document/pdf/syntax/pdfValues').PdfDictValue, trailer: import('@mokrew/document/pdf/syntax/pdfValues').PdfDictValue): PdfMacDeclaration | undefined {
  const salt = encryption.entries.KDFSalt;
  const authCode = trailer.entries.AuthCode;
  if (salt === undefined && authCode === undefined) return undefined;
  const result: PdfMacDeclaration = {status:'malformed'};
  if (typeof salt === 'string') result.kdfSaltBytes = salt.length;
  if (!isPdfDict(authCode) || typeof salt !== 'string' || salt.length !== 32) return result;
  const location = pdfSecurityNameOrUndefined(authCode.entries.MACLocation);
  if (location === 'AttachedToSig') {
    result.location = location;
    if (isPdfRef(authCode.entries.SigObjRef)) {
      const {objectNumber,generationNumber} = authCode.entries.SigObjRef;
      return {...result,signatureRef:objectNumber+':'+generationNumber,status:'declared'};
    }
  } else if (location === 'Standalone') {
    result.location = location;
    const {ByteRange, MAC} = authCode.entries;
    if (isBox(ByteRange) && ByteRange.every(number=>Number.isSafeInteger(number) && number>=0)
      && ByteRange[0] === 0 && ByteRange[1] > 0 && ByteRange[1] < ByteRange[2]) result.byteRange = ByteRange;
    if (typeof MAC === 'string') {
      result.tokenBytes = MAC.length;
      const cms = readCms(MAC);
      if (cms) result.tokenType = cms.contentType === AUTHENTICATED_DATA ? 'CMS AuthenticatedData' : cms.contentType;
    }
    if (result.byteRange && result.tokenType === 'CMS AuthenticatedData') result.status = 'declared';
  }
  return result;
}
