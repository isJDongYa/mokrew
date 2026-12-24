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
import { itemAt, isList } from '@mokrew/contracts/field-values';
import { attributeValue } from '../document/pdfSignatureAsn1.js';
import { createPrivateKey, createPublicKey, X509Certificate } from 'node:crypto';
import type { KeyObject } from 'node:crypto';
import { fromBER, OctetString } from 'asn1js';
import { AuthenticatedSafe, CertBag, Certificate, EncryptedContentInfo, EncryptedData, PFX,
  PKCS8ShroudedKeyBag, PrivateKeyInfo, SafeContents } from 'pkijs';
import type { SafeBag } from 'pkijs';
import type { PdfSigningIdentity } from '@mokrew/contracts/document-engine';
import { certificateAllowsDocumentSigning } from '../document/pdfSignatureCms.js';

const dataOid = '1.2.840.113549.1.7.1';
const encryptedOid = '1.2.840.113549.1.7.6';
const x509Oid = '1.2.840.113549.1.9.22.1';
const localKeyIdOid = '1.2.840.113549.1.9.21';
const curves = new Map([['prime256v1', 'P-256'], ['secp384r1', 'P-384'], ['secp521r1', 'P-521']]);

type Bag = { value: SafeBag; encrypted: boolean };
type AttachedCertificate = { native: Certificate; x509: X509Certificate; publicKey: Buffer; keyIds: Set<string> };
type PdfSigningMaterial = { identity: PdfSigningIdentity; leaf: AttachedCertificate; chain: Certificate[]; privateKey?: CryptoKey };

function keyIdentifier(bag: SafeBag): string | undefined {
  const matches = bag.bagAttributes?.filter(attribute => attribute.type === localKeyIdOid) ?? [];
  if (!matches.length) return;
  const value = attributeValue(matches[0]);
  if (matches.length !== 1 || matches[0]?.values.length !== 1 || !(value instanceof OctetString))
    throw new Error('PKCS #12 contains an ambiguous key identifier.');
  return Buffer.from(value.getValue()).toString('hex');
}

function locateSafeBags(contents: SafeContents, encrypted: boolean, depth = 0): Bag[] {
  if (depth > 32) throw new Error('PKCS #12 safe contents are nested too deeply.');
  return contents.safeBags.flatMap(value => value.bagValue instanceof SafeContents
    ? locateSafeBags(value.bagValue, encrypted, depth + 1) : [{ value, encrypted }]);
}

async function signingBags(input: Uint8Array, password: ArrayBuffer): Promise<Bag[]> {
  const parsed = fromBER(input);
  if (parsed.offset !== input.length) throw new Error('PKCS #12 data is incomplete or invalid.');
  const pfx = new PFX({ schema: parsed.result });
  if (pfx.version !== 3 || !pfx.macData || pfx.authSafe.contentType !== dataOid)
    throw new Error('The PKCS #12 file must have password-authenticated integrity.');
  await pfx.parseInternalValues({ password, checkIntegrity: true });
  const safe: unknown = pfx.parsedValue?.authenticatedSafe;
  if (!(safe instanceof AuthenticatedSafe) || safe.safeContents.some(item => ![dataOid, encryptedOid].includes(item.contentType)))
    throw new Error('The PKCS #12 file has an unsupported privacy mode.');
  await safe.parseInternalValues({ safeContents: safe.safeContents.map(() => ({ password })) });
  const decoded: unknown = safe.parsedValue;
  if (!decoded || typeof decoded !== 'object' || !('safeContents' in decoded) || !isList(decoded.safeContents))
    throw new Error('Missing PKCS #12 safe contents.');
  const entries: readonly unknown[] = decoded.safeContents;
  return entries.flatMap((entry, index) => {
    if (!entry || typeof entry !== 'object' || !('value' in entry) || !(entry.value instanceof SafeContents)) throw new Error('Invalid PKCS #12 safe contents.');
    return locateSafeBags(entry.value, safe.safeContents[index]?.contentType === encryptedOid);
  });
}

function certificates(bags: readonly Bag[]): Map<string, AttachedCertificate> {
  const result = new Map<string, AttachedCertificate>();
  for (const { value } of bags) {
    const bag = value.bagValue;
    if (!(bag instanceof CertBag) || bag.certId !== x509Oid || !(bag.certValue instanceof OctetString)) continue;
    const der = new Uint8Array(bag.certValue.getValue());
    const x509 = new X509Certificate(der);
    const existing = result.get(x509.fingerprint256);
    const entry = existing ?? {
      native: Certificate.fromBER(der), x509, publicKey: x509.publicKey.export({ format: 'der', type: 'spki' }),
      keyIds: new Set<string>(),
    };
    const id = keyIdentifier(value);
    if (id !== undefined) entry.keyIds.add(id);
    if (!existing) result.set(x509.fingerprint256, entry);
  }
  return result;
}

async function unsealKey({ value, encrypted }: Bag, password: ArrayBuffer): Promise<ArrayBuffer | undefined> {
  const bag = value.bagValue;
  if (bag instanceof PKCS8ShroudedKeyBag) {
    return new EncryptedData({ encryptedContentInfo: new EncryptedContentInfo({
      contentType: dataOid, contentEncryptionAlgorithm: bag.encryptionAlgorithm, encryptedContent: bag.encryptedData,
    }) }).decrypt({ password });
  }
  if (!(bag instanceof PrivateKeyInfo)) return;
  if (!encrypted) throw new Error('PKCS #12 contains a private key outside encrypted storage.');
  try { return bag.toSchema().toBER(false) }
  finally { bag.privateKey.valueBlock.valueHexView.fill(0) }
}

function issuingChain(leaf: AttachedCertificate, available: Iterable<AttachedCertificate, void, void>): Certificate[] {
  const candidates = [...available];
  const chain = [leaf];
  const included = new Set([leaf.x509.fingerprint256]);
  for (const child of chain) for (const issuer of candidates) {
    const fingerprint = issuer.x509.fingerprint256;
    if (included.has(fingerprint) || !issuer.x509.ca || !child.x509.checkIssued(issuer.x509)
      || !child.x509.verify(issuer.x509.publicKey)) continue;
    included.add(fingerprint);
    chain.push(issuer);
  }
  return chain.map(item => item.native);
}

export async function loadPdfSigningMaterial(input: Uint8Array, password: string, selected?: string,
  signal?: AbortSignal): Promise<PdfSigningMaterial[]> {
  signal?.throwIfAborted();
  const secret = new TextEncoder().encode(password);
  try {
    let bags: Bag[];
    try { bags = await signingBags(input, secret.buffer) }
    catch { throw new Error('Could not unlock the authenticated PKCS #12 file. Check the file format and password.') }
    signal?.throwIfAborted();
    const all = certificates(bags);
    const result = new Map<string, PdfSigningMaterial>();
    const now = new Date();
    for (const bag of bags) {
      signal?.throwIfAborted();
      const der = await unsealKey(bag, secret.buffer);
      if (!der) continue;
      try {
        signal?.throwIfAborted();
        const key = createPrivateKey({ key: Buffer.from(der), format: 'der', type: 'pkcs8' });
        const curve = curves.get(key.asymmetricKeyDetails?.namedCurve ?? '');
        const rsa = key.asymmetricKeyType === 'rsa' && (key.asymmetricKeyDetails?.modulusLength ?? 0) >= 2048;
        if (!rsa && !(key.asymmetricKeyType === 'ec' && curve)) continue;
        const publicKey = createPublicKey(key).export({ format: 'der', type: 'spki' });
        const id = keyIdentifier(bag.value);
        const matching = [...all.values()].filter(item => item.publicKey.equals(publicKey));
        const keyed = id === undefined ? [] : matching.filter(item => item.keyIds.has(id));
        const candidates = id === undefined ? matching : keyed.length ? keyed : matching.filter(item => !item.keyIds.size);
        if (candidates.length !== 1) continue;
        const leaf = itemAt(candidates, 0);
        const x509 = leaf.x509;
        const fingerprint = x509.fingerprint256;
        if (result.has(fingerprint) || selected !== undefined && selected !== fingerprint
          || now < x509.validFromDate || now > x509.validToDate || !certificateAllowsDocumentSigning(leaf.native, true)) continue;
        const identity: PdfSigningIdentity = {
          fingerprint, subject: x509.subject, issuer: x509.issuer,
          validFrom: x509.validFromDate.toISOString(), validUntil: x509.validToDate.toISOString(), algorithm: rsa ? 'RSA' : 'EC',
        };
        const privateKey = selected === undefined ? undefined : await crypto.subtle.importKey('pkcs8', der,
          rsa ? { name: 'RSASSA-PKCS1-v1_5', hash: 'SHA-256' } : { name: 'ECDSA', namedCurve: curve }, false, ['sign']);
        result.set(fingerprint, { identity, leaf, chain: issuingChain(leaf, all.values()), ...(privateKey !== undefined && { privateKey }) });
      } finally { new Uint8Array(der).fill(0) }
    }
    signal?.throwIfAborted();
    return [...result.values()];
  } finally { secret.fill(0) }
}

export async function inspectPdfSigningIdentities(pfx: Uint8Array, password: string, signal?: AbortSignal): Promise<PdfSigningIdentity[]> {
  const material = await loadPdfSigningMaterial(pfx, password, undefined, signal);
  return material.map(item => item.identity);
}

export type PdfRecipientMaterial = { certificate: Certificate; privateKey: KeyObject };

export async function loadPdfRecipientMaterial(input: Uint8Array, password: string): Promise<PdfRecipientMaterial[]> {
  const secret = new TextEncoder().encode(password);
  try {
    const bags = await signingBags(input, secret.buffer);
    const available = [...certificates(bags).values()];
    const result: PdfRecipientMaterial[] = [];
    for (const bag of bags) {
      const der = await unsealKey(bag, secret.buffer);
      if (!der) continue;
      try {
        const privateKey = createPrivateKey({ key: Buffer.from(der), format:'der', type:'pkcs8' });
        if (privateKey.asymmetricKeyType !== 'rsa') continue;
        const publicKey = createPublicKey(privateKey).export({ format:'der', type:'spki' });
        for (const { native } of available.filter(item => item.publicKey.equals(publicKey)))
          result.push({ certificate:native, privateKey });
      } finally { new Uint8Array(der).fill(0) }
    }
    return result;
  } finally { secret.fill(0) }
}
