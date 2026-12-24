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
import { type PdfOutputDict } from '@mokrew/document/pdf/document/pdfIncrementalUpdate';
import { isList } from '@mokrew/contracts/field-values';
import { algorithmParameters, cmsContent, extensionValue } from './pdfSignatureAsn1.js';
import { constants, createDecipheriv, createHash, privateDecrypt, randomFillSync, X509Certificate } from 'node:crypto';
import { BitString, fromBER, Null, OctetString, Sequence } from 'asn1js';
import { AlgorithmIdentifier, Certificate, ContentInfo, EnvelopedData, IssuerAndSerialNumber, KeyTransRecipientInfo, RSAESOAEPParams } from 'pkijs';
import type { PdfCertificateProtectionSettings } from '@mokrew/contracts/document-engine';
import type { PdfRecipientMaterial } from '../editing/pdfSigningIdentity.js';
import { pdfName } from '@mokrew/document/pdf/syntax/pdfObjectValues';
import { pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfDict } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from './pdfDocumentModel.js';
import { effectivePdfVersion } from '@mokrew/document/pdf/document/pdfVersion';
import { parsePdfDocumentModel } from './pdfDocumentModel.js';
import type { ProtectionSource } from './pdfPasswordProtection.js';
import { pdfCryptographyOptions, pdfPermissionBits, pdfProtectionSource, writePdfAes256ProtectedCopy } from './pdfPasswordProtection.js';

const cipher = 'AESV3';
const cryptFilterName = 'DefaultCryptFilter';
const handler = 'Adobe.PubSec';
const subFilter = 'adbe.pkcs7.s5';
const envelopeOid = '1.2.840.113549.1.7.3';
const rsaOid = '1.2.840.113549.1.1.1';
const oaepOid = '1.2.840.113549.1.1.7';
const mgf1Oid = '1.2.840.113549.1.1.8';
const pSpecifiedOid = '1.2.840.113549.1.1.9';
const hashes = new Map([
  ['1.3.14.3.2.26', 'sha1'], ['2.16.840.1.101.3.4.2.1', 'sha256'],
  ['2.16.840.1.101.3.4.2.2', 'sha384'], ['2.16.840.1.101.3.4.2.3', 'sha512'],
]);
const ciphers = new Map([
  ['2.16.840.1.101.3.4.1.2', 'aes-128-cbc'], ['2.16.840.1.101.3.4.1.22', 'aes-192-cbc'], ['2.16.840.1.101.3.4.1.42', 'aes-256-cbc'],
]);

export type PdfRecipientKey = {
  fileKey: Buffer;
  filter: string;
  method: 'AESV2' | 'AESV3' | 'RC4';
  permissions: number;
  encryptMetadata: boolean;
  attachmentOnly?: true;
};

function contentKey(seed: Buffer, envelopes: readonly Buffer[], encryptMetadata: boolean, method: PdfRecipientKey['method'], keyBytes = 16) {
  const hash = createHash(method === 'AESV3' ? 'sha256' : 'sha1').update(seed);
  for (const envelope of envelopes) hash.update(envelope);
  if (!encryptMetadata) hash.update(Buffer.alloc(4, 0xff));
  const digest = hash.digest();
  if (method === 'AESV3') return digest;
  const key = Buffer.from(digest.subarray(0, keyBytes));
  digest.fill(0);
  return key;
}

function recipientCertificate(bytes: Uint8Array) {
  const material = new X509Certificate(bytes);
  const { publicKey } = material;
  const current = Date.now();
  if (publicKey.asymmetricKeyType !== 'rsa' || (publicKey.asymmetricKeyDetails?.modulusLength ?? 0) < 2048
    || current < material.validFromDate.getTime() || current > material.validToDate.getTime())
    throw new Error('Choose a current RSA recipient certificate with at least 2048 bits.');
  const certificate = Certificate.fromBER(material.raw);
  const keyUsage = certificate.extensions?.filter(extension => extension.extnID === '2.5.29.15') ?? [];
  if (keyUsage.length) {
    const usage = extensionValue(keyUsage[0]);
    if (keyUsage.length !== 1 || !(usage instanceof BitString) || usage.idBlock.isConstructed || !((usage.valueBlock.valueHexView[0] ?? 0) & 0x20))
      throw new Error('The recipient certificate does not allow key encipherment.');
  }
  return { certificate, fingerprint: material.fingerprint256 };
}

export async function protectPdfCertificates(input: ProtectionSource, plan: PdfCertificateProtectionSettings) {
  const source = pdfProtectionSource(input, plan.currentPassword);
  if (!plan.certificates.length || plan.certificates.length > 32) throw new Error('Select one to 32 recipient certificates.');
  const certificates = [...new Map(plan.certificates.map(bytes => {
    const { certificate, fingerprint } = recipientCertificate(bytes);
    return [fingerprint, certificate];
  })).values()];
  // A recipient without the change-encryption bit has exactly the selected document permissions.
  const permissions = pdfPermissionBits(plan.permissions) & ~2;
  const secret = Buffer.from(new ArrayBuffer(24));
  randomFillSync(secret);
  secret.writeInt32BE(permissions, 20);
  let fileKey: Buffer | undefined;
  try {
    const envelope = new EnvelopedData();
    for (const certificate of certificates) envelope.addRecipientByCertificate(certificate, { oaepHashAlgorithm:'SHA-256' });
    const algorithm = { name:'AES-CBC', length:256 };
    await envelope.encrypt(algorithm, secret.buffer);
    envelope.version = 0;
    // A primitive OCTET STRING gives the definite-length CMS encoding that independent readers hash.
    const encryptedContent = envelope.encryptedContentInfo;
    encryptedContent.encryptedContent = new OctetString({ valueHex: encryptedContent.getEncryptedContent() });
    envelope.recipientInfos = envelope.recipientInfos
      .map(info => ({info, encoding:Buffer.from(info.toSchema().toBER(false))}))
      .sort((left, right) => left.encoding.compare(right.encoding)).map(({info}) => info);
    const cms = Buffer.from(new ContentInfo({ contentType:envelopeOid, content:envelope.toSchema() }).toSchema().toBER(false));
    fileKey = contentKey(secret.subarray(0,20), [cms], plan.encryptMetadata, cipher);
    const config: PdfOutputDict = { kind: 'dict', entries: {
      Filter:pdfName(handler), SubFilter:pdfName(subFilter), V:5,
      CF:{ kind: 'dict', entries: { [cryptFilterName]:{ kind: 'dict', entries: { Type:pdfName('CryptFilter'), CFM:pdfName(cipher), Length:256, AuthEvent:pdfName('DocOpen'),
        Recipients:[{ kind:'hex-bytes', data:cms }], EncryptMetadata:plan.encryptMetadata } } } },
      StmF:pdfName(cryptFilterName), StrF:pdfName(cryptFilterName), EFF:pdfName(cryptFilterName),
    }};
    const output = writePdfAes256ProtectedCopy(source, fileKey, plan.encryptMetadata, config);
    const checked = parsePdfDocumentModel(output, { ...pdfCryptographyOptions,
      recipient: { fileKey, filter:cryptFilterName, method:cipher, permissions, encryptMetadata:plan.encryptMetadata } });
    if (checked.security.decryption.status !== 'authenticated' || checked.getPages().length !== source.getPages().length)
      throw new Error('The certificate-encrypted PDF failed page verification.');
    return output;
  } finally { secret.fill(0); fileKey?.fill(0) }
}

function parseEnvelope(bytes: Buffer) {
  if (!bytes.length || bytes.length > 2 * 1024 * 1024) return;
  try {
    const parsed = fromBER(bytes, { maxDepth:32, maxNodes:16384 });
    if (parsed.offset !== bytes.length) return;
    const info = new ContentInfo({ schema:parsed.result });
    if (info.contentType === envelopeOid) return new EnvelopedData({ schema:cmsContent(info) });
  } catch { /* A malformed envelope does not authorize any recipient. */ }
  return undefined;
}

function matchesRecipient(recipient: KeyTransRecipientInfo, certificate: Certificate) {
  const { rid } = recipient;
  if (rid instanceof IssuerAndSerialNumber) return rid.issuer.isEqual(certificate.issuer) && rid.serialNumber.isEqual(certificate.serialNumber);
  const keyId = extensionValue(certificate.extensions?.find(extension => extension.extnID === '2.5.29.14'));
  return rid instanceof OctetString && keyId instanceof OctetString && rid.isEqual(keyId);
}

function openCmsKey(recipient: KeyTransRecipientInfo, privateKey: PdfRecipientMaterial['privateKey']) {
  const { algorithmId } = recipient.keyEncryptionAlgorithm;
  const algorithmParams = algorithmParameters(recipient.keyEncryptionAlgorithm);
  const encrypted = Buffer.from(recipient.encryptedKey.getValue());
  if (algorithmId === rsaOid && (!algorithmParams || algorithmParams instanceof Null))
    return privateDecrypt({ key:privateKey, padding:constants.RSA_PKCS1_PADDING }, encrypted);
  if (algorithmId !== oaepOid) return;
  const { hashAlgorithm, maskGenAlgorithm, pSourceAlgorithm } = new RSAESOAEPParams(algorithmParams ? { schema:algorithmParams } : {});
  const maskParameters = algorithmParameters(maskGenAlgorithm);
  const sourceParameters = algorithmParameters(pSourceAlgorithm);
  const oaepHash = hashes.get(hashAlgorithm.algorithmId);
  if (!oaepHash || maskGenAlgorithm.algorithmId !== mgf1Oid || pSourceAlgorithm.algorithmId !== pSpecifiedOid
    || !maskParameters || !(sourceParameters instanceof OctetString)) return;
  const mask = new AlgorithmIdentifier({ schema:maskParameters });
  if (mask.algorithmId !== hashAlgorithm.algorithmId) return;
  const explicitLabel = algorithmParams instanceof Sequence
    && algorithmParams.valueBlock.value.some(item => item.idBlock.tagClass === 3 && item.idBlock.tagNumber === 2);
  const oaepLabel = explicitLabel ? Buffer.from(sourceParameters.getValue()) : Buffer.alloc(0);
  return privateDecrypt({ key:privateKey, padding:constants.RSA_PKCS1_OAEP_PADDING, oaepHash, oaepLabel }, encrypted);
}

function openCmsPayload(cms: EnvelopedData, identities: readonly PdfRecipientMaterial[], expectedLength: number) {
  const content = cms.encryptedContentInfo;
  const { algorithmId } = content.contentEncryptionAlgorithm;
  const algorithmParams: unknown = content.contentEncryptionAlgorithm.algorithmParams;
  const algorithm = ciphers.get(algorithmId);
  if (!algorithm || !(algorithmParams instanceof OctetString) || cms.recipientInfos.length > 256) return;
  const iv = Buffer.from(algorithmParams.getValue());
  if (iv.length !== 16) return;
  for (const { value } of cms.recipientInfos) {
    if (!(value instanceof KeyTransRecipientInfo)) continue;
    for (const { certificate, privateKey } of identities) {
      if (!matchesRecipient(value, certificate)) continue;
      let sessionKey: Buffer | undefined;
      try {
        sessionKey = openCmsKey(value, privateKey);
        if (!sessionKey) continue;
        const decipher = createDecipheriv(algorithm, sessionKey, iv);
        const payload = Buffer.concat([decipher.update(Buffer.from(content.getEncryptedContent())), decipher.final()]);
        if (payload.length === expectedLength) return payload;
        payload.fill(0);
      } catch { /* A key that cannot decrypt this recipient does not grant access. */ }
      finally { sessionKey?.fill(0) }
    }
  }
  return undefined;
}

function recipientPermissions(payload: Buffer, modern: boolean) {
  const bigEndian = payload.readInt32BE(20);
  if (modern) return bigEndian;
  // Published PDF 1.x and long-standing producers differ on byte order. Retain only common effective rights.
  const littleEndian = payload.readInt32LE(20);
  const effective = (word: number) => word & 2 ? -1 : word;
  return effective(bigEndian) & effective(littleEndian);
}

function cmsRecipientEnvelopes(model: PdfDocumentModel, recipients: unknown) {
  if (!isList(recipients) || !recipients.length || recipients.length > 256) return;
  const resolved = recipients.map(value => model.resolve(value));
  if (!resolved.every(value => typeof value === 'string') || resolved.reduce((total, value) => total + value.length, 0) > 8 * 1024 * 1024) return;
  return resolved.map(value => Buffer.from(value, 'latin1'));
}

function firstCmsRecipientPayload(envelopes: readonly Buffer[], identities: readonly PdfRecipientMaterial[], payloadLength: number) {
  for (const bytes of envelopes) {
    const cms = parseEnvelope(bytes);
    const payload = cms && openCmsPayload(cms, identities, payloadLength);
    if (payload) return payload;
  }
  return undefined;
}

function legacyPdfRecipient(model: PdfDocumentModel, settings: Record<string, unknown>, identities: readonly PdfRecipientMaterial[]): PdfRecipientKey | undefined {
  const bits = settings.Length ?? 40;
  if (settings.V !== 2 || model.security.integrity || !['1.4', '1.5', '1.6', '1.7'].includes(effectivePdfVersion(model) ?? '')
    || typeof bits !== 'number' || !Number.isInteger(bits) || bits < 40 || bits > 128 || bits % 8 !== 0
    || ['CF', 'StmF', 'StrF', 'EFF', 'EncryptMetadata'].some(name => settings[name] !== undefined)) return;
  const envelopes = cmsRecipientEnvelopes(model, model.resolve(settings.Recipients));
  if (!envelopes) return;
  const payload = firstCmsRecipientPayload(envelopes, identities, 24);
  if (!payload) return;
  try {
    return { fileKey:contentKey(payload.subarray(0,20), envelopes, true, 'RC4', bits / 8), filter:'Encrypt',
      method:'RC4', permissions:recipientPermissions(payload, false), encryptMetadata:true };
  } finally { payload.fill(0) }
}

export function recipientKeyForPdf(model: PdfDocumentModel, identities: readonly PdfRecipientMaterial[]): PdfRecipientKey | undefined {
  const settings = model.resolve(model.trailer.entries.Encrypt);
  if (!isPdfDict(settings) || !model.security.publicKeyHandler
    || pdfNameValue(settings.entries.Filter) !== handler) return;
  const protocol = pdfNameValue(settings.entries.SubFilter);
  if (protocol === 'adbe.pkcs7.s4') return legacyPdfRecipient(model, settings.entries, identities);
  if (protocol !== subFilter) return;
  const method = settings.entries.V === 5 ? 'AESV3' : settings.entries.V === 4 ? 'AESV2' : undefined;
  if (!method) return;
  const integrity = model.security.integrity;
  const pdf20 = effectivePdfVersion(model) === '2.0';
  const canVerifyMac = method === 'AESV3' && pdf20 && integrity?.status === 'declared' && integrity.location === 'Standalone';
  if (integrity && !canVerifyMac) return;
  const streamFilter = pdfNameValue(settings.entries.StmF) ?? 'Identity';
  const stringFilter = pdfNameValue(settings.entries.StrF) ?? 'Identity';
  const embeddedFilter = pdfNameValue(settings.entries.EFF) ?? streamFilter;
  const attachmentOnly = method === 'AESV2' && streamFilter === 'Identity' && stringFilter === 'Identity'
    && embeddedFilter === 'DefEmbeddedFile';
  const filter = attachmentOnly ? embeddedFilter : streamFilter;
  if (filter === 'Identity' || !attachmentOnly && (stringFilter !== filter || embeddedFilter !== filter)) return;
  const filters = model.resolve(settings.entries.CF);
  const config = isPdfDict(filters) && model.resolve(filters.entries[filter]);
  if (!isPdfDict(config) || pdfNameValue(config.entries.CFM) !== method
    || (pdfNameValue(config.entries.AuthEvent) ?? 'DocOpen') !== (attachmentOnly ? 'EFOpen' : 'DocOpen')) return;
  if (method === 'AESV2' && config.entries.Length !== 128) return;
  const recipients = model.resolve(config.entries.Recipients);
  const entries = attachmentOnly && typeof recipients === 'string' ? [recipients] : recipients;
  const envelopes = cmsRecipientEnvelopes(model, entries);
  if (!envelopes || attachmentOnly && envelopes.length !== 1) return;
  const encryptMetadata = !attachmentOnly && config.entries.EncryptMetadata !== false;
  const payload = firstCmsRecipientPayload(envelopes, identities, attachmentOnly ? 20 : 24);
  if (!payload) return;
  try {
    // The EFOpen envelope carries only a seed. The public document has no permission word.
    if (attachmentOnly) return { fileKey:contentKey(payload, envelopes, true, method), filter, method,
      permissions:-1, encryptMetadata, attachmentOnly:true };
    const permissions = recipientPermissions(payload, method === 'AESV3' && pdf20);
    const requiresMac = method === 'AESV3' && ((permissions & 0xfffff000) >>> 0) === 0xffffe000;
    if (requiresMac && !canVerifyMac) return;
    return { fileKey:contentKey(payload.subarray(0,20), envelopes, encryptMetadata, method), filter, method, permissions, encryptMetadata };
  } finally { payload.fill(0) }
}
