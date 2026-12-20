import { createHash } from 'node:crypto';
import { getCACertificates } from 'node:tls';
import { fromBER, Null, OctetString, Sequence } from 'asn1js';
import { AlgorithmIdentifier, Certificate, IssuerSerial } from 'pkijs';
import type { Attribute } from 'pkijs';

export const digestNames = new Map([
  ['1.3.14.3.2.26', 'sha1'],
  ['2.16.840.1.101.3.4.2.1', 'sha256'],
  ['2.16.840.1.101.3.4.2.2', 'sha384'],
  ['2.16.840.1.101.3.4.2.3', 'sha512'],
]);
export const signerCertificates = ['1.2.840.113549.1.9.16.2.12', '1.2.840.113549.1.9.16.2.47'];

export function derContents(contents: Buffer, tag = 0x30): Uint8Array<ArrayBuffer> | undefined {
  if (contents[0] !== tag) return undefined;
  const length = contents[1];
  if (length === undefined || length === 0x80) return undefined;
  let end = 2 + length;
  if (length > 0x80) {
    const count = length - 0x80;
    if (count > 4 || contents.length < 2 + count || contents[2] === 0) return undefined;
    const size = contents.readUIntBE(2, count);
    if (size < 128) return undefined;
    end = 2 + count + size;
  }
  if (end > contents.length || contents.subarray(end).some(byte => byte !== 0)) return undefined;
  return Uint8Array.from(contents.subarray(0, end));
}

export function detachedPdfSignatureContents(contents: Buffer): Uint8Array<ArrayBuffer> | undefined {
  const der = derContents(contents);
  if (der || contents[0] !== 0x30 || contents[1] !== 0x80 || contents.length > 64 * 1024) return der;
  // Both Reader Extensions and detached approval/certification signatures
  // can use an indefinite-length CMS SEQUENCE. Decode the bounded envelope
  // to find its exact end. Do not re-encode signed data or strip inner zeroes.
  const bytes = Uint8Array.from(contents);
  const envelope = fromBER(bytes, { maxDepth: 24, maxNodes: 2048 });
  if (envelope.offset < 4 || !(envelope.result instanceof Sequence)
      || contents.readUInt16BE(envelope.offset - 2) !== 0
      || contents.subarray(envelope.offset).some(byte => byte !== 0)) return;
  return bytes.subarray(0, envelope.offset);
}

export function oneAttribute(attributes: Attribute[], kind: string) {
  const matches = attributes.filter(attribute => attribute.type === kind);
  return matches.length === 1 && matches[0]?.values.length === 1 ? matches[0].values[0] : undefined;
}

export function certificateBinding(attribute: Attribute, certificate: Buffer) {
  if (attribute.values.length !== 1) return false;
  const sequence = attribute.values[0];
  const certificates = sequence instanceof Sequence ? sequence.valueBlock.value[0] : undefined;
  const signer = certificates instanceof Sequence ? certificates.valueBlock.value[0] : undefined;
  if (!(signer instanceof Sequence)) return false;
  const v2 = attribute.type === signerCertificates[1];
  const first = signer.valueBlock.value[0];
  let hash = v2 ? 'sha256' : 'sha1';
  let expected = first;
  if (v2 && first instanceof Sequence) {
    const algorithm = new AlgorithmIdentifier({ schema: first });
    if (algorithm.algorithmParams !== undefined && !(algorithm.algorithmParams instanceof Null)) return false;
    hash = digestNames.get(algorithm.algorithmId) ?? '';
    expected = signer.valueBlock.value[1];
  }
  if (!hash || !(expected instanceof OctetString) || expected.idBlock.isConstructed
    || !createHash(hash).update(certificate).digest().equals(Buffer.from(expected.getValue()))) return false;
  // RFC 5035 §4 and ESSCertID use the first identifier for the signing certificate.
  // When supplied, the signed issuer and serial must identify that same certificate.
  const fields = signer.valueBlock.value;
  const position = expected === first ? 1 : 2;
  if (fields.length === position) return true;
  const identity = fields[position];
  if (fields.length !== position + 1 || !(identity instanceof Sequence) || identity.valueBlock.value.length !== 2) return false;
  const declared = new IssuerSerial({ schema: identity });
  const names = declared.issuer.names;
  const actual = Certificate.fromBER(Uint8Array.from(certificate));
  return declared.serialNumber.isEqual(actual.serialNumber) && names.length === 1
    && names[0]?.type === 4 && actual.issuer.isEqual(names[0].value);
}

export function platformTrustAnchors() {
  if (typeof getCACertificates !== 'function') return undefined;
  try { return [...getCACertificates('system'), ...getCACertificates('extra')] } catch { return undefined }
}

