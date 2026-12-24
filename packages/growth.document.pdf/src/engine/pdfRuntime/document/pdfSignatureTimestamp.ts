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
import { algorithmParameters, cmsContent, extensionValue } from './pdfSignatureAsn1.js';
import { createHash, randomBytes, X509Certificate } from 'node:crypto';
import { BitString, fromBER, Integer, Null, ObjectIdentifier, OctetString } from 'asn1js';
import {
  AlgorithmIdentifier, Certificate, CertificateChainValidationEngine, ContentInfo, ExtKeyUsage, MessageImprint,
  SignedData, TimeStampReq, TimeStampResp, TSTInfo, checkCA,
} from 'pkijs';
import { certificateBinding, digestNames, oneAttribute, platformTrustAnchors, signerCertificates } from './pdfSignatureAsn1.js';

const tstInfoOid = '1.2.840.113549.1.9.16.1.4';
const sha256Oid = '2.16.840.1.101.3.4.2.1';
const ekuOid = '2.5.29.37';
const timestampPurpose = '1.3.6.1.5.5.7.3.8';
export const signatureTimestampOid = '1.2.840.113549.1.9.16.2.14';
export const maxTimestampReply = 64 * 1024;
export type PdfTimestampReport = { status: 'invalid' } | {
  status: 'trusted' | 'untrusted'; date: string; policy: string; subject: string; fingerprint: string; digest: string;
};

const invalid = () => new Error('时间戳回执与 PDF 签名不匹配，或回执无效。');

export function createTimestampQuery(signature: Uint8Array) {
  const nonce = randomBytes(16);
  nonce[0] = (itemAt(nonce, 0) & 127) || 1;
  const request = new TimeStampReq({
    version: 1, certReq: true, nonce: new Integer({ valueHex: Uint8Array.from(nonce) }),
    messageImprint: new MessageImprint({
      hashAlgorithm: new AlgorithmIdentifier({ algorithmId: sha256Oid }),
      hashedMessage: new OctetString({ valueHex: Uint8Array.from(createHash('sha256').update(signature).digest()) }),
    }),
  });
  return { request, bytes: new Uint8Array(request.toSchema().toBER(false)) };
}

export function certificateAllowsTimestamp(certificate: Certificate, signer = false) {
  const seen = new Set<string>();
  for (const extension of certificate.extensions ?? []) {
    if (seen.has(extension.extnID)) return false;
    seen.add(extension.extnID);
    const parsed = extensionValue(extension);
    if (extension.critical && (!parsed || 'parsingError' in parsed)) return false;
    if (extension.extnID === ekuOid) {
      if (!(parsed instanceof ExtKeyUsage) || !parsed.keyPurposes.includes(timestampPurpose)) return false;
      if (signer && (!extension.critical || parsed.keyPurposes.length !== 1)) return false;
    }
    if (signer && extension.extnID === '2.5.29.15' && (!(parsed instanceof BitString)
      || !((parsed.valueBlock.valueHexView[0] ?? 0) & 0xc0))) return false;
  }
  return !signer || seen.has(ekuOid);
}

export interface PdfTimestampValidationIdentity { signer: Certificate; candidates: Certificate[] }
export async function verifyTimestampToken(token: ContentInfo, data: Uint8Array<ArrayBuffer>, roots?: readonly string[], expected?: TimeStampReq,
  identityForValidation?: (value: PdfTimestampValidationIdentity) => void) {
  if (token.contentType !== ContentInfo.SIGNED_DATA) throw invalid();
  const cms = new SignedData({ schema: cmsContent(token) });
  if (cms.signerInfos.length !== 1 || cms.encapContentInfo.eContentType !== tstInfoOid
    || !cms.encapContentInfo.eContent) throw invalid();
  const encoded = cms.encapContentInfo.eContent.getValue();
  if (fromBER(encoded).offset !== encoded.byteLength) throw invalid();
  const stamp = TSTInfo.fromBER(encoded);
  const imprint = stamp.messageImprint;
  const imprintHash = imprint.hashAlgorithm.algorithmId;
  const digest = digestNames.get(imprintHash);
  if (stamp.version !== 1 || !digest || !stamp.policy || !Number.isFinite(stamp.genTime.valueOf())
    || (algorithmParameters(imprint.hashAlgorithm) !== undefined && !(algorithmParameters(imprint.hashAlgorithm) instanceof Null))
    || !createHash(digest).update(data).digest().equals(Buffer.from(imprint.hashedMessage.getValue()))
    || stamp.extensions?.some(extension => extension.critical)) throw invalid();
  const expectedNonce = expected?.nonce;
  if (expected && (!stamp.nonce || !expectedNonce?.isEqual(stamp.nonce)
    || (expected.reqPolicy && stamp.policy !== expected.reqPolicy)
    || expected.messageImprint.hashAlgorithm.algorithmId !== imprintHash)) throw invalid();

  const signer = itemAt(cms.signerInfos, 0);
  const attributes = signer.signedAttrs?.attributes ?? [];
  const type = oneAttribute(attributes, '1.2.840.113549.1.9.3');
  const messageDigest = oneAttribute(attributes, '1.2.840.113549.1.9.4');
  if (!(type instanceof ObjectIdentifier) || type.valueBlock.toString() !== tstInfoOid
    || !(messageDigest instanceof OctetString) || messageDigest.idBlock.isConstructed) throw invalid();
  const verified = await cms.verify({ signer: 0, data: data.buffer, checkChain: false, extendedMode: true });
  const leaf = verified.signerCertificate;
  if (!verified.signatureVerified || !leaf || !certificateAllowsTimestamp(leaf, true)) throw invalid();
  const identity = new X509Certificate(Buffer.from(leaf.toSchema().toBER(false)));
  const bindings = attributes.filter(attribute => signerCertificates.includes(attribute.type));
  if (!bindings.length || new Set(bindings.map(attribute => attribute.type)).size !== bindings.length
    || bindings.some(attribute => !certificateBinding(attribute, identity.raw))) throw invalid();

  const trustedCerts = (roots ?? platformTrustAnchors() ?? []).flatMap(root => {
    try {
      const certificate = Certificate.fromBER(Uint8Array.from(new X509Certificate(root).raw));
      return certificateAllowsTimestamp(certificate, false) ? [certificate] : [];
    } catch { return [] }
  });
  const certs = (cms.certificates ?? []).filter((candidate): candidate is Certificate => candidate instanceof Certificate
    && Boolean(checkCA(candidate, leaf)) && certificateAllowsTimestamp(candidate, false));
  let trusted = false;
  if (trustedCerts.length) {
    const path = new CertificateChainValidationEngine({ checkDate: stamp.genTime, certs: [...certs, leaf], trustedCerts });
    // Revocation evidence is evaluated separately from the authenticity of the timestamp.
    const chain = await path.verify({ passedWhenNotRevValues: true });
    trusted = chain.result === true;
  }
  identityForValidation?.({ signer: leaf, candidates: certs });
  return {
    status: trusted ? 'trusted' as const : 'untrusted' as const, date: stamp.genTime.toISOString(),
    policy: stamp.policy, subject: identity.subject, fingerprint: identity.fingerprint256, digest,
  };
}

export async function verifyTimestampReceipt(bytes: Uint8Array<ArrayBuffer>, signature: Uint8Array<ArrayBuffer>, expected: TimeStampReq) {
  if (!bytes.length || bytes.length > maxTimestampReply || fromBER(bytes).offset !== bytes.length) throw invalid();
  const reply = TimeStampResp.fromBER(bytes);
  if ((reply.status.status !== 0 && reply.status.status !== 1) || !reply.timeStampToken) throw invalid();
  const token = reply.timeStampToken;
  const result = await verifyTimestampToken(token, signature, undefined, expected);
  if (result.status !== 'trusted') throw new Error('时间戳服务的证书链未获本机信任。');
  return token;
}
