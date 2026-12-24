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
import { itemAt } from '@mokrew/contracts/field-values';
import { algorithmParameters, extensionValue } from './pdfSignatureAsn1.js';
import { createHash, X509Certificate } from 'node:crypto';
import { BaseBlock, BitString, Constructed, Enumerated, GeneralizedTime, Null, OctetString, fromBER } from 'asn1js';
import { CertID, Certificate, CertificateChainValidationEngine, ExtKeyUsage, RelativeDistinguishedNames, getCrypto } from 'pkijs';
import type { BasicOCSPResponse, CertificateRevocationList, Extension, SingleResponse } from 'pkijs';
import type { PdfDssNativeEvidence } from './pdfSignatureValidationStore.js';

type EvidenceStatus = 'good' | 'revoked' | 'unauthenticated' | 'unsupported' | 'unknown' | 'unavailable-date' | 'missing';
type EvidenceCheck = { subject: string; fingerprint: string; status: EvidenceStatus };
type PathEvidence = { status: EvidenceStatus | 'untrusted-path'; certificates: EvidenceCheck[] };

const crlSign = '2.5.29.15';
const onlyFullList = new Set(['2.5.29.20', '2.5.29.35', '2.5.29.46']);
const entryTypes = new Set(['2.5.29.21', '2.5.29.24']);
const invalidityDate = '2.5.29.24';
const digestNames = new Map([
  ['1.3.14.3.2.26', 'SHA-1'], ['2.16.840.1.101.3.4.2.1', 'SHA-256'],
  ['2.16.840.1.101.3.4.2.2', 'SHA-384'], ['2.16.840.1.101.3.4.2.3', 'SHA-512'],
]);
const info = (cert: Certificate) => new X509Certificate(Buffer.from(cert.toSchema().toBER(false)));
const validInterval = (first: Date | undefined, last: Date | undefined) =>
  first !== undefined && last !== undefined && Number.isFinite(first.valueOf()) && Number.isFinite(last.valueOf()) && first <= last;
const within = (first: Date | undefined, last: Date | undefined, at: Date) => first !== undefined && last !== undefined && validInterval(first, last) && first <= at && at <= last;
const allowedExtensions = (extensions: Extension[] | undefined, supported: Set<string>) => {
  const all = extensions ?? [];
  return new Set(all.map(item => item.extnID)).size === all.length && all.every(item => supported.has(item.extnID));
};

async function crlStatus(list: CertificateRevocationList, leaf: Certificate, issuer: Certificate, at: Date, observed: Date): Promise<EvidenceStatus | undefined> {
  if (!list.issuer.isEqual(issuer.subject)) return undefined;
  const usage = issuer.extensions?.find(extension => extension.extnID === crlSign);
  const bits = extensionValue(usage);
  if (usage && (!(bits instanceof BitString) || !((bits.valueBlock.valueHexView[0] ?? 0) & 2))) return 'unauthenticated';
  // Distribution-point and delta lists need their scope and base CRL interpreted before use.
  if (!allowedExtensions(list.crlExtensions?.extensions, onlyFullList)
    || !list.signature.isEqual(list.signatureAlgorithm)) return 'unsupported';
  if (!await list.verify({issuerCertificate:issuer}).catch(() => false)) return 'unauthenticated';
  const start = list.thisUpdate.value, stop = list.nextUpdate?.value;
  if (!validInterval(start, stop) || start > observed) return 'unavailable-date';
  const found = (list.revokedCertificates ?? []).filter(row => row.userCertificate.isEqual(leaf.serialNumber));
  if (found.length > 1) return 'unauthenticated';
  if (found.length) {
    const row = itemAt(found, 0);
    const extensions = row.crlEntryExtensions?.extensions ?? [];
    if (!allowedExtensions(extensions,entryTypes) || !Number.isFinite(row.revocationDate.value.valueOf())) return 'unsupported';
    const claimed = extensions.find(extension => extension.extnID === invalidityDate);
    const date = claimed ? fromBER(claimed.extnValue.getValue()).result : undefined;
    if (claimed && !(date instanceof GeneralizedTime)) return 'unsupported';
    const reason = extensions.find(extension => extension.extnID === '2.5.29.21');
    const reasonValue = reason && fromBER(reason.extnValue.getValue()).result;
    if (reason && (!(reasonValue instanceof Enumerated) || reasonValue.valueBlock.valueDec === 8)) return 'unsupported';
    const first = date instanceof GeneralizedTime ? Math.min(date.toDate().valueOf(),row.revocationDate.value.valueOf()) : row.revocationDate.value.valueOf();
    if (first <= at.valueOf()) return 'revoked';
    if (within(start,stop,at)) return 'good';
  }
  return within(start,stop,at) ? 'good' : 'unavailable-date';
}

async function matchingOcsp(response: BasicOCSPResponse, leaf: Certificate, issuer: Certificate) {
  const identifiers = new Map<string, CertID>();
  const matches: SingleResponse[] = [];
  for (const single of response.tbsResponseData.responses) {
    const oid = single.certID.hashAlgorithm.algorithmId;
    const hashAlgorithm = digestNames.get(oid);
    if (!hashAlgorithm || (algorithmParameters(single.certID.hashAlgorithm) !== undefined && !(algorithmParameters(single.certID.hashAlgorithm) instanceof Null))) continue;
    const identifier = identifiers.get(oid) ?? await CertID.create(leaf,{issuerCertificate:issuer,hashAlgorithm});
    identifiers.set(oid,identifier);
    if (single.certID.isEqual(identifier)) matches.push(single);
  }
  return matches;
}

function isOcspResponderIdentity(response: BasicOCSPResponse, certificate: Certificate) {
  const identity: unknown = response.tbsResponseData.responderID;
  if (identity instanceof RelativeDistinguishedNames) return certificate.subject.isEqual(identity);
  if (!(identity instanceof OctetString) || identity.idBlock.isConstructed) return false;
  const key = certificate.subjectPublicKeyInfo.subjectPublicKey.valueBlock.valueHexView;
  return createHash('sha1').update(key).digest().equals(Buffer.from(identity.getValue()));
}

async function authorizedOcspResponder(candidate: Certificate, issuer: Certificate, responseTime: Date, seen: Date,
  revocationLists: CertificateRevocationList[]) {
  const relevant = candidate.extensions ?? [];
  if (!within(candidate.notBefore.value, candidate.notAfter.value, responseTime)
    || new Set(relevant.map(extension => extension.extnID)).size !== relevant.length) return false;
  if (info(candidate).fingerprint256 === info(issuer).fingerprint256) return true;
  const usage = extensionValue(relevant.find(extension => extension.extnID === '2.5.29.15'));
  const purposes = extensionValue(relevant.find(extension => extension.extnID === '2.5.29.37'));
  const isAuthorized = candidate.issuer.isEqual(issuer.subject) && purposes instanceof ExtKeyUsage
    && purposes.keyPurposes.includes('1.3.6.1.5.5.7.3.9')
    && (usage === undefined || usage instanceof BitString && Boolean((usage.valueBlock.valueHexView[0] ?? 0) & 128))
    && relevant.every(extension => {
      if (!extension.critical) return true;
      const parsed = extensionValue(extension);
      return parsed && !('parsingError' in parsed);
    });
  if (!isAuthorized || !await candidate.verify(issuer).catch(() => false)) return false;
  const noCheck = relevant.find(extension => extension.extnID === '1.3.6.1.5.5.7.48.1.5');
  if (noCheck && fromBER(noCheck.extnValue.getValue()).result instanceof Null) return true;
  const statuses = await Promise.all(revocationLists.map(list => crlStatus(list, candidate, issuer, responseTime, seen)));
  return statuses.includes('good') && !statuses.includes('revoked');
}

async function verifyOcspSigner(response: BasicOCSPResponse, issuer: Certificate, time: Date, observed: Date,
  crls: CertificateRevocationList[]) {
  const candidates = [issuer, ...response.certs ?? []];
  for (const candidate of candidates) {
    if (!isOcspResponderIdentity(response, candidate) || !await authorizedOcspResponder(candidate, issuer, time, observed, crls)) continue;
    if (await getCrypto(true).verifyWithPublicKey(Uint8Array.from(response.tbsResponseData.tbsView),
      response.signature, candidate.subjectPublicKeyInfo, response.signatureAlgorithm).catch(() => false)) return true;
  }
  return false;
}

async function ocspStatus(response: BasicOCSPResponse, leaf: Certificate, issuer: Certificate, crls: CertificateRevocationList[],
  at: Date, observed: Date): Promise<EvidenceStatus | undefined> {
  const matches = await matchingOcsp(response,leaf,issuer);
  if (!matches.length) return undefined;
  if (matches.length !== 1) return 'unauthenticated';
  const row = itemAt(matches, 0);
  if (row.singleExtensions?.some(item => item.critical) || response.tbsResponseData.responseExtensions?.some(item => item.critical)) return 'unsupported';
  const produced = response.tbsResponseData.producedAt;
  if (!Number.isFinite(produced?.valueOf()) || produced > observed || produced < row.thisUpdate
    || !within(issuer.notBefore.value, issuer.notAfter.value, produced)) return 'unavailable-date';
  if (!await verifyOcspSigner(response, issuer, produced, observed, crls)) return 'unauthenticated';
  const status: unknown = row.certStatus;
  if (!(status instanceof BaseBlock)) return 'unsupported';
  const tag = status.idBlock;
  if (tag?.tagClass !== 3) return 'unsupported';
  if (tag.isConstructed && tag.tagNumber === 1) {
    if (!(status instanceof Constructed)) return 'unsupported';
    const [date] = status.valueBlock.value;
    if (!(date instanceof GeneralizedTime)) return 'unsupported';
    if (date.toDate() <= at) return 'revoked';
    return within(row.thisUpdate,row.nextUpdate,at) ? 'good' : 'unavailable-date';
  }
  if (tag.isConstructed || tag.tagNumber !== 0) return tag.tagNumber === 2 ? 'unknown' : 'unsupported';
  return within(row.thisUpdate,row.nextUpdate,at) ? 'good' : 'unavailable-date';
}

const summarize = (reports: EvidenceStatus[]): EvidenceStatus => {
  const labels = new Set(reports);
  if (labels.has('revoked')) return 'revoked';
  for (const candidate of ['unauthenticated', 'unavailable-date','unknown','unsupported','missing'] as const)
    if (labels.has(candidate)) return candidate;
  return reports.length ? 'good' : 'missing';
};

export async function certificateEvidence(leaf: Certificate, evidence: PdfDssNativeEvidence, anchors: readonly string[], at: Date,
  observed = new Date(), additional: Certificate[] = [], permitsCa: (cert: Certificate) => boolean = () => true): Promise<PathEvidence> {
  if (!Number.isFinite(at.valueOf()) || at > observed) return { status:'unavailable-date', certificates:[] };
  const roots = anchors.flatMap(pem => {
    try {
      const certificate = Certificate.fromBER(Uint8Array.from(new X509Certificate(pem).raw));
      return permitsCa(certificate) ? [certificate] : [];
    } catch { return [] }
  });
  const leafFingerprint = info(leaf).fingerprint256;
  const candidates = new Map<string, Certificate>();
  for (const certificate of [...evidence.certificates, ...additional]) {
    try {
      const parsed = info(certificate);
      if (parsed.ca && parsed.fingerprint256 !== leafFingerprint && permitsCa(certificate)) candidates.set(parsed.fingerprint256, certificate);
    } catch { continue }
  }
  const validation = await new CertificateChainValidationEngine({ certs: [...candidates.values(), leaf], trustedCerts: roots, checkDate: at })
    .verify({ passedWhenNotRevValues: true }).catch(() => undefined);
  if (!validation?.result || !validation.certificatePath?.length) return { status: 'untrusted-path', certificates: [] };
  const path = validation.certificatePath;
  const reports: EvidenceCheck[] = [];
  for (let index = 0; index < path.length-1; index++) {
    const cert = itemAt(path, index), issuer = itemAt(path, index+1);
    const [crl, ocsp] = await Promise.all([
      Promise.all(evidence.crls.map(item => crlStatus(item, cert, issuer, at, observed).catch(() => 'unauthenticated' as const))),
      Promise.all(evidence.ocsp.map(item => ocspStatus(item, cert, issuer, evidence.crls, at, observed).catch(() => 'unauthenticated' as const))),
    ]);
    const outcomes = [...crl,...ocsp].filter((status): status is EvidenceStatus => status !== undefined);
    const status = outcomes.includes('revoked') ? 'revoked' : outcomes.includes('good') ? 'good' : summarize(outcomes);
    const certificate = info(cert);
    reports.push({ subject: certificate.subject, fingerprint: certificate.fingerprint256, status });
  }
  return {status:reports.length ? summarize(reports.map(item => item.status)) : 'good', certificates:reports};
}
