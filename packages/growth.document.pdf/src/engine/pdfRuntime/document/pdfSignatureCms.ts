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
import { isList, itemAt } from '@mokrew/contracts/field-values';
import { algorithmParameters, cmsContent, extensionValue } from './pdfSignatureAsn1.js';
import { constants, createHash, publicDecrypt, X509Certificate } from 'node:crypto';
import { BitString, fromBER, Null, ObjectIdentifier, OctetString, Sequence } from 'asn1js';
import {
  AlgorithmIdentifier, Certificate, CertificateChainValidationEngine, ContentInfo, ExtKeyUsage, RSASSAPSSParams,
  SignedData, SignedDataVerifyError, checkCA, id_BasicConstraints, id_CertificatePolicies, id_ExtKeyUsage,
  id_InhibitAnyPolicy, id_KeyUsage, id_NameConstraints, id_PolicyConstraints, id_PolicyMappings, id_SubjectAltName,
} from 'pkijs';
import type { SignerInfo } from 'pkijs';
import { certificateBinding, derContents, digestNames, detachedPdfSignatureContents, oneAttribute, platformTrustAnchors, signerCertificates } from './pdfSignatureAsn1.js';
import { signatureTimestampOid, verifyTimestampToken } from './pdfSignatureTimestamp.js';
import type { PdfTimestampReport, PdfTimestampValidationIdentity } from './pdfSignatureTimestamp.js';

const dataOid = '1.2.840.113549.1.7.1';
const signedDataOid = '1.2.840.113549.1.7.2';
const rsa = '1.2.840.113549.1.1.';
const signatureDigests = new Map([
  [rsa + '5', 'sha1'], [rsa + '11', 'sha256'], [rsa + '12', 'sha384'], [rsa + '13', 'sha512'],
  ['1.2.840.10045.4.1', 'sha1'], ['1.2.840.10045.4.3.2', 'sha256'],
  ['1.2.840.10045.4.3.3', 'sha384'], ['1.2.840.10045.4.3.4', 'sha512'],
]);
const recognized = new Set(['adbe.pkcs7.detached', 'ETSI.CAdES.detached', 'adbe.pkcs7.sha1', 'adbe.x509.rsa_sha1', 'ETSI.RFC3161']);
const signingPurposes = new Set([
  '2.5.29.37.0',             // anyExtendedKeyUsage
  '1.3.6.1.5.5.7.3.36',     // RFC 9336 documentSigning
  '1.3.6.1.4.1.311.10.3.12', // Microsoft document signing
]);
const supportedCriticalExtensions = new Set<string>([
  id_BasicConstraints, id_CertificatePolicies, id_ExtKeyUsage, id_InhibitAnyPolicy, id_KeyUsage,
  id_NameConstraints, id_PolicyConstraints, id_PolicyMappings, id_SubjectAltName,
]);

export type PdfCertificateTrust = 'trusted' | 'untrusted' | 'expired' | 'not-yet-valid' | 'unavailable';
export type PdfCmsStatus = 'valid' | 'invalid' | 'unsupported' | 'unverifiable';
type CertificateDetails = {
  subject: string;
  issuer: string;
  fingerprint: string;
  validFrom: string;
  validUntil: string;
};
export type PdfCadesAttributes = {
  binding: 'missing' | 'invalid' | 'matched';
  signedTime: boolean;
  policy: boolean;
  commitment: boolean;
  duplicate: boolean;
};
type Report = { integrity: PdfCmsStatus; cadesAttributes?: PdfCadesAttributes; trust?: PdfCertificateTrust; digest?: string; certificate?: CertificateDetails; timestamp?: PdfTimestampReport };

export function pdfSignatureScheme(subFilter: string | undefined): 'cms-detached' | 'cades' | 'legacy' | 'timestamp' | 'unknown' {
  if (subFilter === 'adbe.pkcs7.detached') return 'cms-detached';
  if (subFilter === 'ETSI.CAdES.detached') return 'cades';
  if (subFilter === 'ETSI.RFC3161') return 'timestamp';
  return subFilter && recognized.has(subFilter) ? 'legacy' : 'unknown';
}

function signatureAlgorithm(signer: SignerInfo, digest: string): 'ok' | 'invalid' | 'unsupported' {
  const algorithm = signer.signatureAlgorithm;
  const parameters = algorithmParameters(algorithm);
  if (algorithm.algorithmId === rsa + '1') return parameters === undefined || parameters instanceof Null ? 'ok' : 'invalid';
  if (algorithm.algorithmId === rsa + '10') {
    if (!(parameters instanceof Sequence)) return 'invalid';
    const params = new RSASSAPSSParams({ schema: parameters });
    if (params.maskGenAlgorithm.algorithmId !== rsa + '8' || params.trailerField !== 1
      || !Number.isSafeInteger(params.saltLength) || params.saltLength < 0) return 'unsupported';
    const maskHash = new AlgorithmIdentifier({ schema: algorithmParameters(params.maskGenAlgorithm) });
    return digestNames.get(params.hashAlgorithm.algorithmId) === digest && maskHash.algorithmId === params.hashAlgorithm.algorithmId ? 'ok' : 'unsupported';
  }
  const algorithmDigest = signatureDigests.get(algorithm.algorithmId);
  if (!algorithmDigest) return 'unsupported';
  if (parameters !== undefined && (!(parameters instanceof Null) || !algorithm.algorithmId.startsWith(rsa)))
    return 'invalid';
  return algorithmDigest === digest ? 'ok' : 'invalid';
}

function trustDetails(certificate: X509Certificate): CertificateDetails {
  return {
    subject: certificate.subject, issuer: certificate.issuer, fingerprint: certificate.fingerprint256,
    validFrom: new Date(certificate.validFrom).toISOString(), validUntil: new Date(certificate.validTo).toISOString(),
  };
}

export function certificateAllowsDocumentSigning(certificate: Certificate, signer = false): boolean {
  const seen = new Set<string>();
  for (const extension of certificate.extensions ?? []) {
    if (seen.has(extension.extnID)) return false;
    seen.add(extension.extnID);
    if (extension.critical) {
      const parsed = extensionValue(extension);
      if (!supportedCriticalExtensions.has(extension.extnID) || !parsed || 'parsingError' in parsed) return false;
    }
    if (signer && extension.extnID === id_KeyUsage) {
      const usage = extensionValue(extension);
      if (!(usage instanceof BitString) || usage.idBlock.isConstructed
        || !((usage.valueBlock.valueHexView[0] ?? 0) & 0xc0)) return false;
    }
    if (extension.extnID === id_ExtKeyUsage) {
      const usage = extensionValue(extension);
      if (!(usage instanceof ExtKeyUsage) || !usage.keyPurposes.some(purpose => signingPurposes.has(purpose))) return false;
    }
  }
  return true;
}

async function verifyTrust(candidates: readonly unknown[], signer: Certificate, details: CertificateDetails,
  anchors?: readonly string[]): Promise<PdfCertificateTrust> {
  const now = new Date();
  if (now < new Date(details.validFrom)) return 'not-yet-valid';
  if (now > new Date(details.validUntil)) return 'expired';
  if (!certificateAllowsDocumentSigning(signer, true)) return 'untrusted';
  const roots = anchors ?? platformTrustAnchors();
  if (roots === undefined) return 'unavailable';
  const seen = new Set<string>();
  const trustedCerts = roots.flatMap(root => {
    try {
      const anchor = new X509Certificate(root);
      if (seen.has(anchor.fingerprint256)) return [];
      seen.add(anchor.fingerprint256);
      const certificate = Certificate.fromBER(Uint8Array.from(anchor.raw));
      return certificateAllowsDocumentSigning(certificate) ? [certificate] : [];
    } catch { return [] }
  });
  if (!trustedCerts.length) return 'untrusted';
  const certs = candidates.filter((candidate): candidate is Certificate =>
    candidate instanceof Certificate && Boolean(checkCA(candidate, signer)) && certificateAllowsDocumentSigning(candidate));
  try {
    // CMS-supplied revocation data requires a separate authenticity and freshness check.
    const chain = new CertificateChainValidationEngine({ certs: [...certs, signer], trustedCerts, checkDate: now });
    const checked = await chain.verify({ passedWhenNotRevValues: true });
    return checked.result ? 'trusted' : 'untrusted';
  } catch { return 'untrusted' }
}

export function mergePdfSignatureParts(parts: readonly Buffer[]) {
  const bytes = new Uint8Array(parts.reduce((size, part) => size + part.length, 0));
  let offset = 0;
  for (const part of parts) { bytes.set(part, offset); offset += part.length }
  return bytes;
}

function invalidTimestamp(): { status: 'invalid' } { return { status: 'invalid' } }

export interface ValidationSigners {
  signature?: PdfTimestampValidationIdentity;
  timestamp?: PdfTimestampValidationIdentity;
}

function byteRangeDigest(algorithm: string, parts: readonly Buffer[]) {
  const hash = createHash(algorithm);
  for (const part of parts) hash.update(part);
  return hash.digest();
}

async function verifyLegacyRsaSignature(contents: Buffer, parts: readonly Buffer[], certificates: unknown,
  anchors?: readonly string[], signers?: ValidationSigners): Promise<Report> {
  const chain: unknown[] = isList(certificates) ? certificates : [certificates];
  if (!chain.length || chain.length > 24 || !chain.every((item): item is string =>
    typeof item === 'string' && item.length > 0 && item.length <= 64 * 1024))
    return { integrity: 'invalid' };
  const [signer, ...issuers] = chain.map(item => {
    const input = Buffer.from(item, 'latin1');
    const der = derContents(input);
    if (!der || der.length !== input.length) throw new Error('Invalid PDF signing certificate.');
    return Certificate.fromBER(der);
  });
  if (!signer) return { integrity: 'invalid' };
  const material = new X509Certificate(Buffer.from(signer.toSchema().toBER(false)));
  if (material.publicKey.asymmetricKeyType !== 'rsa') return { integrity: 'invalid' };
  const encoded = derContents(contents, 0x04);
  if (!encoded || encoded.length > 1024) return { integrity: 'invalid' };
  const parsed = fromBER(encoded, { maxDepth: 2, maxNodes: 2 });
  if (parsed.offset !== encoded.length || !(parsed.result instanceof OctetString) || parsed.result.idBlock.isConstructed)
    return { integrity: 'invalid' };
  const signature = Buffer.from(parsed.result.getValue());
  const keyBits = material.publicKey.asymmetricKeyDetails?.modulusLength ?? 0;
  if (signature.length !== Math.ceil(keyBits / 8)) return { integrity: 'invalid' };
  const recovered = publicDecrypt({ key: material.publicKey, padding: constants.RSA_PKCS1_PADDING }, signature);
  const { offset, result } = fromBER(recovered, { maxDepth: 4, maxNodes: 8 });
  if (offset !== recovered.length || !(result instanceof Sequence)) return { integrity: 'invalid' };
  const [algorithm, value] = result.valueBlock.value;
  if (result.valueBlock.value.length !== 2 || !(algorithm instanceof Sequence) || !(value instanceof OctetString)
    || value.idBlock.isConstructed) return { integrity: 'invalid' };
  const identifier = new AlgorithmIdentifier({ schema: algorithm });
  const parameters = algorithmParameters(identifier);
  if (parameters !== undefined && !(parameters instanceof Null)) return { integrity: 'invalid' };
  const expected = new Sequence({ value: [identifier.toSchema(), new OctetString({ valueHex: value.getValue() })] });
  if (!recovered.equals(Buffer.from(expected.toBER(false)))) return { integrity: 'invalid' };
  const digest = identifier.algorithmId === '1.3.36.3.2.1' ? 'ripemd160' : digestNames.get(identifier.algorithmId);
  if (!digest) return { integrity: 'unsupported' };
  if (!byteRangeDigest(digest, parts).equals(Buffer.from(value.getValue()))) return { integrity: 'invalid', digest };
  if (signers) signers.signature = { signer, candidates: [signer, ...issuers] };
  const certificate = trustDetails(material);
  return { integrity: 'valid', digest, certificate, trust: await verifyTrust(issuers, signer, certificate, anchors) };
}

async function signatureTimestamp(signer: SignerInfo, trustAnchors?: readonly string[], signers?: ValidationSigners): Promise<PdfTimestampReport | undefined> {
  const attributes = signer.unsignedAttrs?.attributes ?? [];
  if (!attributes.some(attribute => attribute.type === signatureTimestampOid)) return undefined;
  const token = oneAttribute(attributes, signatureTimestampOid);
  if (!token) return invalidTimestamp();
  try {
    return await verifyTimestampToken(new ContentInfo({ schema: token }), new Uint8Array(signer.signature.getValue()), trustAnchors, undefined,
      signers ? identity => { signers.timestamp = identity } : undefined);
  } catch { return invalidTimestamp() }
}

export async function verifyPdfSignatureCms(
  contents: Buffer, parts: readonly Buffer[], subFilter: string | undefined, trustAnchors?: readonly string[], signers?: ValidationSigners,
  options: { legacyCertificates?: unknown } = {},
): Promise<Report> {
  const scheme = pdfSignatureScheme(subFilter);
  if (scheme === 'unknown') return { integrity: 'unsupported' };
  try {
    if (subFilter === 'adbe.x509.rsa_sha1')
      return await verifyLegacyRsaSignature(contents, parts, options.legacyCertificates, trustAnchors, signers);
    const encoded = scheme === 'cms-detached' ? detachedPdfSignatureContents(contents) : derContents(contents);
    if (!encoded) return { integrity: 'invalid' };
    const envelope = ContentInfo.fromBER(encoded);
    if (scheme === 'timestamp') {
      const timestamp = await verifyTimestampToken(envelope, mergePdfSignatureParts(parts), trustAnchors, undefined,
        signers ? identity => { signers.timestamp = identity } : undefined).catch(invalidTimestamp);
      return timestamp.status === 'invalid' ? { integrity: 'invalid', timestamp }
        : { integrity: 'valid', digest: timestamp.digest, timestamp };
    }
    if (envelope.contentType !== signedDataOid) return { integrity: 'invalid' };
    const signed = new SignedData({ schema: cmsContent(envelope) });
    if (signed.encapContentInfo.eContentType !== dataOid) return { integrity: 'invalid' };
    const encapsulated = signed.encapContentInfo.eContent;
    if (subFilter === 'adbe.pkcs7.sha1') {
      if (!(encapsulated instanceof OctetString) || !byteRangeDigest('sha1', parts).equals(Buffer.from(encapsulated.getValue())))
        return { integrity: 'invalid' };
    } else if (encapsulated !== undefined) return { integrity: 'invalid' };
    if (signed.signerInfos.length !== 1) return { integrity: signed.signerInfos.length ? 'unsupported' : 'invalid' };
    const signer = itemAt(signed.signerInfos, 0);
    const digest = digestNames.get(signer.digestAlgorithm.algorithmId);
    if (!digest) return { integrity: 'unsupported' };
    const algorithm = signatureAlgorithm(signer, digest);
    if (algorithm !== 'ok') return { integrity: algorithm, digest };
    if (!signed.digestAlgorithms.some(item => item.algorithmId === signer.digestAlgorithm.algorithmId))
      return { integrity: 'invalid', digest };
    const attributes = signer.signedAttrs?.attributes;
    if (attributes) {
      const contentType = oneAttribute(attributes, '1.2.840.113549.1.9.3');
      const messageDigest = oneAttribute(attributes, '1.2.840.113549.1.9.4');
      if (!(contentType instanceof ObjectIdentifier) || contentType.valueBlock.toString() !== dataOid
        || !(messageDigest instanceof OctetString) || messageDigest.idBlock.isConstructed) return { integrity: 'invalid', digest };
    } else if (scheme === 'cades') return { integrity: 'invalid', digest };
    const result = await signed.verify({ signer: 0, data: mergePdfSignatureParts(parts).buffer, extendedMode: true });
    if (!result.signatureVerified) return { integrity: 'invalid', digest };
    if (!result.signerCertificate) return { integrity: 'unverifiable', digest };
    const signerDer = Buffer.from(result.signerCertificate.toSchema().toBER(false));
    const bindings = attributes?.filter(attribute => signerCertificates.includes(attribute.type)) ?? [];
    const invalidBinding = new Set(bindings.map(attribute => attribute.type)).size !== bindings.length
      || bindings.some(binding => !certificateBinding(binding, signerDer));
    const count = (oid:string) => attributes?.filter(attr => attr.type === oid).length ?? 0;
    const policy = '1.2.840.113549.1.9.16.2.15';
    const commitment = '1.2.840.113549.1.9.16.2.16';
    const cadesAttributes: PdfCadesAttributes | undefined = scheme === 'cades' ? {
      binding: !bindings.length ? 'missing' : invalidBinding ? 'invalid' : 'matched',
      signedTime: count('1.2.840.113549.1.9.5') > 0, policy: count(policy) > 0, commitment: count(commitment) > 0,
      duplicate: [policy, commitment, '1.2.840.113549.1.9.16.2.54'].some(oid => count(oid) > 1),
    } : undefined;
    if (invalidBinding || cadesAttributes?.binding === 'missing')
      return { integrity: 'invalid', digest, ...(cadesAttributes && {cadesAttributes}) };
    const certificate = trustDetails(new X509Certificate(signerDer));
    if (signers) signers.signature = { signer: result.signerCertificate,
      candidates: (signed.certificates ?? []).filter((item): item is Certificate => item instanceof Certificate) };
    const timestamp = await signatureTimestamp(signer, trustAnchors, signers);
    return { integrity: 'valid', digest, certificate, trust: await verifyTrust(signed.certificates ?? [], result.signerCertificate, certificate, trustAnchors),
      ...(cadesAttributes && { cadesAttributes }), ...(timestamp ? { timestamp } : {}) };
  } catch (error) {
    if (error instanceof SignedDataVerifyError && (error.code === 2 || error.code === 3))
      return { integrity: 'unverifiable' };
    if (error instanceof SignedDataVerifyError && error.code === 7) return { integrity: 'unsupported' };
    return { integrity: 'invalid' };
  }
}
