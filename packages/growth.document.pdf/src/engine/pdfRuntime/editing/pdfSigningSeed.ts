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
import { setOptionalField, isList } from '@mokrew/contracts/field-values';
import { extensionValue } from '../document/pdfSignatureAsn1.js';
import { createHash, X509Certificate } from 'node:crypto';
import { BitString } from 'asn1js';
import { CertificatePolicies, id_CertificatePolicies } from 'pkijs';
import type { Certificate } from 'pkijs';
import type { PdfSigningRequest } from '@mokrew/contracts/document-engine';
import { extractPdfSyntax } from '../document/pdfDocumentHeader.js';
import { effectivePdfVersion } from '@mokrew/document/pdf/document/pdfVersion';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { decodePdfTextString } from '@mokrew/document/pdf/syntax/pdfTextString';
import { isPdfDict } from '@mokrew/document/pdf/syntax/pdfValues';

export const pdfSigningFilter = 'Adobe.PPKLite';
export const pdfSigningSubFilter = 'ETSI.CAdES.detached';
export const pdfSigningDigestName = 'SHA256';

const fieldFlags = { filter:1, subFilter:2, version:4, reasons:8, legal:16, revocation:32, digest:64, lock:128, appearance:256 } as const;
const certificateFlags = { subject:1, issuer:2, oid:4, dn:8, usage:32, url:64 } as const;
const dnNames: Readonly<Record<string,string>> = {
  cn:'2.5.4.3', sn:'2.5.4.4', serialnumber:'2.5.4.5', c:'2.5.4.6', l:'2.5.4.7',
  st:'2.5.4.8', street:'2.5.4.9', o:'2.5.4.10', ou:'2.5.4.11', title:'2.5.4.12', givenname:'2.5.4.42',
  dc:'0.9.2342.19200300.100.1.25', uid:'0.9.2342.19200300.100.1.1', emailaddress:'1.2.840.113549.1.9.1',
};

type SubjectAttribute = { oid: string; value: string };
type CertificateConstraints = { subjects?: ReadonlySet<string>; attributes?: SubjectAttribute[]; usages?: string[];
  issuers?: X509Certificate[]; policyOids?: string[]; credentialEnrollment?: string };
const policyDigests = {
  SHA256: { oid: '2.16.840.1.101.3.4.2.1', bytes: 32 },
  SHA384: { oid: '2.16.840.1.101.3.4.2.2', bytes: 48 },
  SHA512: { oid: '2.16.840.1.101.3.4.2.3', bytes: 64 },
} as const;
type PolicyDigestAlgorithm = keyof typeof policyDigests;
export type PdfExplicitSigningPolicy = {
  oid: string;
  confirmation: string;
  digest: { algorithm: PolicyDigestAlgorithm; oid: string; value: Buffer; provided: boolean };
  commitments: string[];
  unrestrictedCommitments: boolean;
};
export type PdfSigningSeed = {
  reasons?: string[];
  policy?: 0 | 1 | 2 | 3;
  timestamp?: string;
  certificate?: CertificateConstraints;
  signaturePolicy?: PdfExplicitSigningPolicy;
};

const unsupported = (key: string): never => { throw new Error(`当前无法满足 PDF 签名域的 ${key} 要求。`); };

function flags(value: unknown, supported: number, key: string): number {
  if (value == null) return 0;
  if (typeof value !== 'number' || !Number.isSafeInteger(value) || value < 0 || value > supported || (value & ~supported))
    return unsupported(key);
  return value;
}

function entries(model: PdfDocumentModel, value: unknown, key: string): Record<string, unknown> {
  const result: unknown = model.resolve(value);
  return isPdfDict(result) ? (result).entries : unsupported(key);
}

function list<T>(model: PdfDocumentModel, raw: unknown, key: string, parse: (value: unknown) => T | undefined): T[] {
  const value: unknown = model.resolve(raw);
  if (!isList(value) || value.length > 32) return unsupported(key);
  return value.map(item => parse(model.resolve(item)) ?? unsupported(key));
}

function text(value: unknown): string | undefined {
  if (typeof value === 'string' && value.length <= 4096) return decodePdfTextString(value);
  return undefined;
}

function certificateValue(value: unknown): X509Certificate | undefined {
  if (typeof value !== 'string' || value.length < 16 || value.length > 64 * 1024) return;
  try {
    const bytes = Buffer.from(value,'latin1');
    const certificate = new X509Certificate(bytes);
    if (certificate.raw.equals(bytes)) return certificate;
  } catch { /* An unparseable certificate does not match a signing identity. */ }
  return undefined;
}

function certificatePolicyOid(value: unknown): string | undefined {
  if (typeof value !== 'string' || value.length > 128 || !/^(?:(?:0|1)\.(?:[0-9]|[1-3][0-9])|2\.(?:0|[1-9]\d*))(?:\.(?:0|[1-9]\d*))*$/u.test(value)) return;
  return value;
}

function explicitSigningPolicy(model: PdfDocumentModel, cert: Record<string, unknown>, pdfVersion: string): PdfExplicitSigningPolicy | undefined {
  const value = model.resolve(cert.SignaturePolicyOID);
  if (value == null) return;
  const oid = certificatePolicyOid(value);
  if (!oid || pdfVersion !== '2.0') return unsupported('Cert.SignaturePolicyOID');
  const rawDigest: unknown = model.resolve(cert.SignaturePolicyHashValue);
  const rawAlgorithm: unknown = model.resolve(cert.SignaturePolicyHashAlgorithm);
  const algorithm = rawAlgorithm == null && rawDigest == null ? 'SHA256' : pdfNameValue(rawAlgorithm);
  if (algorithm!=='SHA256' && algorithm!=='SHA384' && algorithm!=='SHA512') return unsupported('Cert.SignaturePolicyHashAlgorithm');
  const format = policyDigests[algorithm];
  if (rawDigest != null && (typeof rawDigest !== 'string' || rawDigest.length !== format.bytes))
    return unsupported('Cert.SignaturePolicyHashValue');
  const digest = { algorithm, oid: format.oid,
    value: typeof rawDigest === 'string' ? Buffer.from(rawDigest, 'latin1') : Buffer.alloc(format.bytes), provided: rawDigest != null } as const;
  const rawCommitments: unknown = model.resolve(cert.SignaturePolicyCommitmentType);
  const supplied = rawCommitments == null ? [''] : list(model, rawCommitments, 'Cert.SignaturePolicyCommitmentType', value =>
    value === '' ? '' : certificatePolicyOid(value));
  if (!supplied.length) return unsupported('Cert.SignaturePolicyCommitmentType');
  const commitments = [...new Set(supplied.filter(Boolean))];
  const unrestrictedCommitments = supplied.includes('');
  const confirmation = createHash('sha256').update(JSON.stringify([oid, algorithm,
    digest.provided ? digest.value.toString('hex') : null, commitments, unrestrictedCommitments])).digest('hex');
  return { oid, confirmation, digest, commitments, unrestrictedCommitments };
}

function subjectDn(model: PdfDocumentModel, value: unknown): SubjectAttribute[] {
  const fields = Object.entries(entries(model,value,'Cert.SubjectDN'));
  if (!fields.length || fields.length > 32) return unsupported('Cert.SubjectDN');
  return fields.map(([name,raw]) => {
    const oid = Object.hasOwn(dnNames,name.toLowerCase()) ? dnNames[name.toLowerCase()]
      : /^(?:0|1|2)(?:\.(?:0|[1-9]\d*))+$/u.test(name) && name.length<=96 ? name : undefined;
    const value = text(model.resolve(raw));
    if (!oid || !value) return unsupported('Cert.SubjectDN');
    return {oid,value};
  });
}

function certificateConstraints(model: PdfDocumentModel, value: unknown): CertificateConstraints {
  const cert = entries(model,value,'Cert');
  const type = model.resolve(cert.Type);
  if (type != null && pdfNameValue(type) !== 'SVCert') return unsupported('Cert.Type');
  const required = flags(model.resolve(cert.Ff),111,'Cert.Ff');
  const constraints: CertificateConstraints = {};
  const urlType = model.resolve(cert.URLType);
  if (cert.URL != null) {
    if (urlType == null || pdfNameValue(urlType) === 'Browser') {
      setOptionalField(constraints, 'credentialEnrollment', httpsEndpoint(model.resolve(cert.URL)));
    } else if (required & certificateFlags.url) return unsupported('Cert.URLType');
  }
  const requireIssuer = Boolean(required & certificateFlags.issuer) && cert.Issuer != null;
  const requireOids = Boolean(required & certificateFlags.oid) && cert.OID != null;
  if (requireIssuer || requireOids) {
    const issuers = list(model,cert.Issuer,'Cert.Issuer',certificateValue);
    if (!issuers.length) return unsupported('Cert.Issuer');
    if (requireIssuer) constraints.issuers = issuers;
    if (requireOids) {
      const policies = list(model,cert.OID,'Cert.OID',certificatePolicyOid);
      if (!policies.length) return unsupported('Cert.OID');
      constraints.policyOids = policies;
    }
  }
  if (required & certificateFlags.subject && cert.Subject != null) {
    const subjects = list(model,cert.Subject,'Cert.Subject',value=>certificateValue(value)?.fingerprint256);
    if (!subjects.length) return unsupported('Cert.Subject');
    constraints.subjects = new Set(subjects);
  }
  if (required & certificateFlags.dn && cert.SubjectDN != null) {
    constraints.attributes = list(model,cert.SubjectDN,'Cert.SubjectDN',value=>subjectDn(model,value)).flat();
    if (!constraints.attributes.length) return unsupported('Cert.SubjectDN');
  }
  if (required & certificateFlags.usage && cert.KeyUsage != null) {
    constraints.usages = list(model,cert.KeyUsage,'Cert.KeyUsage',value=>
      typeof value === 'string' && value.length <= 4096 ? value.slice(0,9) : undefined);
    if (!constraints.usages.length) return unsupported('Cert.KeyUsage');
  }
  return constraints;
}

function httpsEndpoint(value: unknown): string | undefined {
  if (typeof value !== 'string' || !/^[\x21-\x7e]{1,2048}$/u.test(value)) return;
  const url = URL.parse(value);
  if (url?.protocol === 'https:' && !url.username && !url.password && !url.hash) return url.href;
  return undefined;
}

export function parsePdfSigningSeed(model: PdfDocumentModel, raw: unknown): PdfSigningSeed {
  const seed = entries(model,raw,'SV');
  const type = model.resolve(seed.Type);
  if (type != null && pdfNameValue(type) !== 'SV') return unsupported('SV.Type');
  const pdfVersion = effectivePdfVersion(model);
  const pades = pdfVersion==='1.7' && extractPdfSyntax(model).extensions.some(extension =>
    extension.prefix==='ESIC' && extension.baseVersion==='1.7' && extension.level===2 && extension.versionMatches);
  if (pdfVersion!=='2.0' && !pades) return unsupported('SV PDF 版本');
  const required = flags(model.resolve(seed.Ff),pdfVersion==='2.0' ? 511 : 127,'SV.Ff');
  const capability = model.resolve(seed.V);
  if (required & fieldFlags.version && capability != null && (typeof capability!=='number' || ![1,2,...(pdfVersion==='2.0' ? [3] : [])].includes(capability)))
    return unsupported('SV.V');
  if (required & fieldFlags.filter && seed.Filter != null && pdfNameValue(model.resolve(seed.Filter)) !== pdfSigningFilter)
    return unsupported('SV.Filter');
  for (const [key, flag, supported] of [
    ['SubFilter',fieldFlags.subFilter,pdfSigningSubFilter], ['DigestMethod',fieldFlags.digest,pdfSigningDigestName],
  ] as const) {
    if (required & flag && seed[key] != null && !list(model,seed[key],`SV.${key}`,pdfNameValue).includes(supported))
      return unsupported(`SV.${key}`);
  }
  for (const [key, flag] of [['LegalAttestation',fieldFlags.legal],['AppearanceFilter',fieldFlags.appearance],['LockDocument',fieldFlags.lock]] as const) {
    if (required & flag && seed[key] != null) return unsupported(`SV.${key}`);
  }
  if (required & fieldFlags.revocation && seed.AddRevInfo != null && model.resolve(seed.AddRevInfo) !== false)
    return unsupported('SV.AddRevInfo');

  const constraints: PdfSigningSeed = {};
  if (required & fieldFlags.reasons) {
    const reasons = seed.Reasons == null ? ['.'] : list(model,seed.Reasons,'SV.Reasons',text);
    if (!reasons.length || reasons.includes('.') && reasons.length !== 1) return unsupported('SV.Reasons');
    if (reasons[0] === '.') constraints.reasons = [];
    else {
      constraints.reasons = [...new Set(reasons.filter(reason=>reason.trim() && reason.length<=240))];
      if (!constraints.reasons.length) return unsupported('SV.Reasons');
    }
  }
  if (seed.MDP != null) {
    const permission: unknown = model.resolve(entries(model,seed.MDP,'SV.MDP').P);
    if (permission === 0 || permission === 1 || permission === 2 || permission === 3) constraints.policy = permission;
    else if (permission != null) return unsupported('SV.MDP.P');
  }
  if (seed.TimeStamp != null) {
    const timestamp = entries(model,seed.TimeStamp,'SV.TimeStamp');
    if (flags(model.resolve(timestamp.Ff),1,'SV.TimeStamp.Ff')) {
      constraints.timestamp = httpsEndpoint(model.resolve(timestamp.URL)) ?? unsupported('SV.TimeStamp.URL');
    }
  }
  if (seed.Cert != null) {
    constraints.certificate = certificateConstraints(model,seed.Cert);
    setOptionalField(constraints, 'signaturePolicy', explicitSigningPolicy(model, entries(model, seed.Cert, 'Cert'), pdfVersion));
    if (constraints.signaturePolicy) {
      if (constraints.reasons?.length) return unsupported('Cert.SignaturePolicy and SV.Reasons');
      constraints.reasons = [];
    }
  }
  return constraints;
}

export function requirePdfSigningSeedRequest(seed: PdfSigningSeed, request: PdfSigningRequest): void {
  const reason = request.reason ?? '';
  const signaturePolicy = seed.signaturePolicy;
  if (signaturePolicy?.confirmation !== request.approvedSignaturePolicy) throw new Error('请确认当前签名域指定的签名策略。');
  const commitment = request.signatureCommitment;
  if (commitment === undefined ? signaturePolicy && !signaturePolicy.unrestrictedCommitments
    : !signaturePolicy?.commitments.includes(commitment))
    throw new Error('请选择签名策略允许的承诺类型。');
  if (seed.reasons && (seed.reasons.length ? !seed.reasons.includes(reason) : reason !== ''))
    throw new Error(seed.reasons.length ? '请选择签名域指定的签名理由。' : '此签名域要求省略签名理由。');
  if (seed.policy === 0 && request.kind !== 'approval') throw new Error('此签名域要求使用批准签名。');
  if (seed.policy && (request.kind !== 'certification' || seed.policy !== (request.permission ?? 2)))
    throw new Error('此签名域要求使用其指定权限级别的认证签名。');
  if (seed.timestamp && httpsEndpoint(request.timestampAuthority) !== seed.timestamp)
    throw new Error('请明确选择签名域指定的 HTTPS 时间戳服务。');
}

export function requirePdfSigningSeedCertificate(seed: PdfSigningSeed, fingerprint: string, certificate: Certificate,
  chain: readonly Certificate[]): void {
  const constraints = seed.certificate;
  if (!constraints) return;
  if (constraints.subjects && !constraints.subjects.has(fingerprint)) throw new Error('所选证书不在签名域的许可列表中。');
  if (constraints.issuers) {
    // The PKCS #12 loader has already linked these certificates to the selected signer by verifying each issuing edge.
    const connected = chain.map(item=>new X509Certificate(Buffer.from(item.toSchema().toBER(false))));
    const matches = constraints.issuers.some(issuer=>connected.some(child=>
      (issuer.ca || child.fingerprint256===fingerprint && issuer.fingerprint256===fingerprint)
      && child.checkIssued(issuer) && child.verify(issuer.publicKey)));
    if (!matches) throw new Error('所选证书的签发链不符合签名域要求。');
  }
  if (constraints.policyOids) {
    const extensions = certificate.extensions?.filter(extension=>extension.extnID===id_CertificatePolicies) ?? [];
    const policies = extensionValue(extensions[0]);
    if (extensions.length !== 1 || !(policies instanceof CertificatePolicies) ||
      constraints.policyOids.some(oid=>!policies.certificatePolicies.some(policy=>policy.policyIdentifier===oid)))
      throw new Error('所选证书的证书策略不符合签名域要求。');
  }
  if (constraints.attributes?.some(({oid,value}) => !certificate.subject.typesAndValues.some(attribute => {
    const actual: unknown = attribute.value.valueBlock.value;
    return attribute.type === oid && typeof actual === 'string' && actual.normalize('NFC') === value.normalize('NFC');
  }))) throw new Error('所选证书的主题名称不符合签名域要求。');
  if (constraints.usages) {
    const extensions = certificate.extensions?.filter(extension=>extension.extnID==='2.5.29.15') ?? [];
    const usage = extensionValue(extensions[0]);
    if (extensions.length !== 1 || !(usage instanceof BitString) || usage.idBlock.isConstructed)
      throw new Error('所选证书缺少签名域要求的密钥用途。');
    const bytes = usage.valueBlock.valueHexView;
    if (!constraints.usages.some(pattern => [...pattern].every((expected,index) => expected!=='0' && expected!=='1'
      || Boolean((bytes[Math.floor(index/8)] ?? 0) & (128 >> (index%8))) === (expected==='1'))))
      throw new Error('所选证书的密钥用途不符合签名域要求。');
  }
}
