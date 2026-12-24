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
import { isPdfName, isPdfRef } from '@mokrew/document/pdf/syntax/pdfValues';

const timestampIgnored = new Set([
  'Name', 'M', 'Location', 'Reason', 'ContactInfo', 'Prop_AuthTime', 'Prop_AuthType', 'Changes', 'Reference',
]);
const certIgnored = new Set(['adbe.pkcs7.detached', 'adbe.pkcs7.sha1', 'ETSI.CAdES.detached', 'ETSI.RFC3161']);
const name = (v: unknown) => isPdfName(v) ? (v).value : undefined;

export function isPdfDocumentTimestamp(entries: Record<string, unknown>) {
  return name(entries.Type) === 'DocTimeStamp' || name(entries.SubFilter) === 'ETSI.RFC3161';
}

// A timestamp token supplies its own identity. Preserve ignored entries in
// the lossless AST, without treating them as assertions by a document signer.
export function pdfSignatureMember(entries: Record<string, unknown>, key: string) {
  const subFilter = name(entries.SubFilter);
  const timestamp = isPdfDocumentTimestamp(entries);
  return {
    direct: entries.ByteRange != null,
    required: key === 'Cert' && subFilter === 'adbe.x509.rsa_sha1' && !timestamp,
    ignored: key === 'R' || timestamp && timestampIgnored.has(key) ||
      key === 'Cert' && (timestamp || certIgnored.has(subFilter ?? '')),
  };
}

export function validPdfSignatureMember(entries: Record<string, unknown>, key: string, value: unknown) {
  if (key === 'ByteRange') return isList(value) && value.length >= 2 && value.length % 2 === 0 &&
    value.every(component => typeof component==='number' && Number.isSafeInteger(component) && component >= 0);
  if (key === 'V' && isPdfDocumentTimestamp(entries)) return value === 0;
  if (key === 'Prop_AuthTime') return typeof value === 'number' && Number.isSafeInteger(value) && value >= 0;
  return true;
}

export function hasIndirectPdfSignatureMember(entries: Record<string, unknown>) {
  return entries.ByteRange != null && Object.values(entries).some(value => isPdfRef(value));
}
