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
import { isList } from '@mokrew/contracts/field-values';
import { cmsContent } from './pdfSignatureAsn1.js';
import { describePdfDate } from '../syntax/pdfDate.js';
import { createHash } from 'node:crypto';
import { fromBER } from 'asn1js';
import { BasicOCSPResponse, Certificate, CertificateRevocationList, ContentInfo, OCSPResponse, SignedData, TSTInfo } from 'pkijs';
import { canonicalPdfStreamFilterName, decodePdfStreamData, getPdfStreamFilters } from '../filters/pdfFilters.js';
import { isPdfDict, isPdfRef, isPdfStream, objectKey } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from './pdfDocumentModel.js';
import { pdfStructureStringValue } from './pdfDocumentStructureHelpers.js';

const maxEntries = 256;
const maxItemBytes = 2 * 1024 * 1024;
const maxStoreBytes = 16 * 1024 * 1024;
const byteFilters = new Set(['FlateDecode', 'BrotliDecode', 'ASCIIHexDecode', 'ASCII85Decode', 'RunLengthDecode', 'LZWDecode', 'Crypt']);
const basicOcspOid = '1.3.6.1.5.5.7.48.1.1';
const metadataKeys = ['certificates', 'crls', 'ocsp'] as const;
type MaterialKind = typeof metadataKeys[number] | 'timestamp';
type Material = { reference: string; sha256: string; bytes: number; ocspStatus?: number };
type Evidence = Record<typeof metadataKeys[number], Material[]>;
export type PdfDssNativeEvidence = { certificates: Certificate[]; crls: CertificateRevocationList[]; ocsp: BasicOCSPResponse[];
  timestamps?: Map<string, ContentInfo> };


function parseMaterial(kind: MaterialKind, input: Buffer) {
  const bytes = Uint8Array.from(input);
  if (fromBER(bytes).offset !== bytes.length) throw new Error('Invalid DSS evidence DER');
  if (kind === 'certificates') return { certificate: Certificate.fromBER(bytes) };
  if (kind === 'crls') return { crl: CertificateRevocationList.fromBER(bytes) };
  else if (kind === 'ocsp') {
    const ocsp = OCSPResponse.fromBER(bytes);
    const status = ocsp.responseStatus.valueBlock.valueDec;
    if (status === 0) {
      const payload = ocsp.responseBytes;
      if (!payload || payload.responseType !== basicOcspOid) throw new Error('Unsupported DSS OCSP payload');
      const body = payload.response.getValue();
      if (fromBER(body).offset !== body.byteLength) throw new Error('Invalid DSS OCSP payload DER');
      return { ocspStatus: status, ocspResponse: BasicOCSPResponse.fromBER(body) };
    } else if (ocsp.responseBytes) throw new Error('Invalid DSS unsuccessful OCSP payload');
    return { ocspStatus: status };
  }
  const timestamp = ContentInfo.fromBER(bytes);
  if (timestamp.contentType !== ContentInfo.SIGNED_DATA) throw new Error('Invalid DSS timestamp');
  const cms=new SignedData({schema:cmsContent(timestamp)});
  const token=cms.encapContentInfo;
  if (cms.signerInfos.length!==1 || token.eContentType!=='1.2.840.113549.1.9.16.1.4' || !token.eContent)
    throw new Error('Missing timestamp information in DSS');
  const encoded=token.eContent.getValue();
  if (fromBER(encoded).offset!==encoded.byteLength) throw new Error('Invalid timestamp information in DSS');
  TSTInfo.fromBER(encoded);
  return { timestamp };
}

export function readPdfValidationStore(document: PdfDocumentModel, signal?: Pick<AbortSignal,'throwIfAborted'>, native?: PdfDssNativeEvidence) {
  if (document.catalog.entries.DSS === undefined) return undefined;
  const faults = { malformed: 0, limited: false };
  const dss = document.resolve(document.catalog.entries.DSS);
  const read = new Map<string, Material | undefined>();
  const material = new Map<MaterialKind, Map<string, Material>>();
  let decodedBytes = 0;

  const readItem = (kind: MaterialKind, ref: unknown) => {
    signal?.throwIfAborted();
    if (!isPdfRef(ref)) { faults.malformed++; return undefined }
    const { objectNumber, generationNumber } = ref;
    const reference = objectKey(objectNumber, generationNumber);
    const key = `${kind}:${reference}`;
    if (read.has(key)) return read.get(key);
    if (read.size >= maxEntries || decodedBytes >= maxStoreBytes) { faults.limited = true; return undefined }
    read.set(key, undefined);
    try {
      const stream = document.resolve(ref);
      if (!isPdfStream(stream) || getPdfStreamFilters(stream.dict).some(filter => !byteFilters.has(canonicalPdfStreamFilterName(filter))))
        throw new Error('Invalid DSS stream');
      const limit = Math.min(maxItemBytes, maxStoreBytes - decodedBytes);
      const bytes: Buffer = decodePdfStreamData(stream.data, stream.dict, { limits: { maxDecodedBytes: limit } });
      decodedBytes += bytes.length;
      const sha256 = createHash('sha256').update(bytes).digest('hex');
      const { certificate, crl, ocspResponse, ocspStatus, timestamp } = parseMaterial(kind, bytes);
      if (native && !material.get(kind)?.has(sha256)) {
        if (certificate) native.certificates.push(certificate);
        if (crl) native.crls.push(crl);
        if (ocspResponse) native.ocsp.push(ocspResponse);
      }
      const values = { reference, sha256, bytes: bytes.length, ...(ocspStatus !== undefined ? { ocspStatus } : {}) };
      if (timestamp) native?.timestamps?.set(reference, timestamp);
      const entries = material.get(kind) ?? new Map<string, Material>();
      entries.set(values.sha256, values);
      material.set(kind, entries);
      read.set(key, values);
      return values;
    } catch (error) {
      if (error instanceof RangeError) faults.limited = true;
      else faults.malformed++;
      return undefined;
    }
  };
  const list = (kind: MaterialKind, value: unknown) => {
    if (value === undefined) return [];
    const entries = document.resolve(value);
    if (!isList(entries)) { faults.malformed++; return [] }
    if (entries.length > maxEntries) faults.limited = true;
    const values = new Map<string, Material>();
    for (const entry of entries.slice(0, maxEntries)) {
      const item = readItem(kind, entry);
      if (item) values.set(item.sha256, item);
    }
    return [...values.values()];
  };
  const entries = (value: Record<string, unknown>, indexed: boolean): Evidence => ({
    certificates: list('certificates', value[indexed ? 'Cert' : 'Certs']),
    crls: list('crls', value[indexed ? 'CRL' : 'CRLs']),
    ocsp: list('ocsp', value[indexed ? 'OCSP' : 'OCSPs']),
  });

  if (!isPdfDict(dss)) faults.malformed++;
  const global = entries(isPdfDict(dss) ? dss.entries : {}, false);
  const index = document.resolve(isPdfDict(dss) ? dss.entries.VRI : undefined);
  if (isPdfDict(dss) && dss.entries.VRI !== undefined && !isPdfDict(index)) faults.malformed++;
  const indexes = isPdfDict(index) ? Object.entries(index.entries) : [];
  if (indexes.length > maxEntries) faults.limited = true;
  const vri = indexes.slice(0, maxEntries).flatMap(([key, value]) => {
    signal?.throwIfAborted();
    const entry = document.resolve(value);
    if (!/^[0-9a-f]{40}$/iu.test(key) || !isPdfDict(entry)) { faults.malformed++; return [] }
    const { TU, TS } = entry.entries;
    const timestamp = TS === undefined ? undefined : readItem('timestamp', TS);
    const date = pdfStructureStringValue(document.resolve(TU));
    const updated = describePdfDate(date).state==='valid' ? date : undefined;
    if (TU !== undefined && updated===undefined) faults.malformed++;
    return [{ key, ...entries(entry.entries, true), ...(updated ? { updated } : {}), ...(timestamp ? { timestamp } : {}),
      ...(TS !== undefined && TU !== undefined ? { timeConflict: true } : {}) }];
  });
  const counts = Object.fromEntries(metadataKeys.map(kind => [kind, material.get(kind)?.size ?? 0]));
  return { global, vri, ...faults, counts };
}
