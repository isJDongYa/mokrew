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
import { isPdfDict, type PdfDictValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { BaseBlock, Primitive, Constructed, Integer, ObjectIdentifier, OctetString, Sequence, Set as DerSet, fromBER } from 'asn1js';
import { ContentInfo, SignedData } from 'pkijs';
import { cmsContent, derContents, oneAttribute } from './pdfSignatureAsn1.js';

const AUTHENTICATED_DATA = '1.2.840.113549.1.9.16.1.2';
const PDF_INTEGRITY_INFO = '1.0.32004.1.0';
const PDF_KEY_DERIVATION = '1.0.32004.1.1';
const WRAP_AES_256 = '2.16.840.1.101.3.4.1.45';
const HMAC_SHA256 = '1.2.840.113549.2.9';
const CONTENT_TYPE = '1.2.840.113549.1.9.3';
const MESSAGE_DIGEST = '1.2.840.113549.1.9.4';
const ALGORITHM_PROTECTION = '1.2.840.113549.1.9.52';
const SIGNED_DATA = '1.2.840.113549.1.7.2';
const PDF_MAC_ATTRIBUTE = '1.0.32004.1.2';

const digestAlgorithms = new Map([
    ['2.16.840.1.101.3.4.2.1', 'sha256'],
    ['2.16.840.1.101.3.4.2.2', 'sha384'],
    ['2.16.840.1.101.3.4.2.3', 'sha512'],
    ['2.16.840.1.101.3.4.2.8', 'sha3-256'],
    ['2.16.840.1.101.3.4.2.9', 'sha3-384'],
    ['2.16.840.1.101.3.4.2.10', 'sha3-512'],
    ['2.16.840.1.101.3.4.2.12', 'shake256'],
]);

function requirePdfMac(valid: unknown, message: string): asserts valid {
    if (!valid) throw new Error('PDF integrity MAC: ' + message);
}
function tag(value: BaseBlock | undefined, number: number, tagClass = 1): value is BaseBlock {
    return value?.idBlock.tagClass === tagClass && value.idBlock.tagNumber === number;
}
function entries(value: BaseBlock | undefined, number: number, tagClass = 1) {
    requirePdfMac(tag(value, number, tagClass) && value instanceof Constructed && value.idBlock.isConstructed && !value.lenBlock.isIndefiniteForm, 'invalid ASN.1 container');
    return value.valueBlock.value;
}
function oid(value: BaseBlock | undefined) {
    requirePdfMac(tag(value,6) && value instanceof ObjectIdentifier,'invalid algorithm or content identifier');
    return value.valueBlock.toString();
}
function algorithm(value: BaseBlock | undefined, contextTag?: number) {
    const fields = contextTag === undefined ? entries(value,16) : entries(value,contextTag,3);
    requirePdfMac(fields.length === 1 || fields.length === 2 && tag(fields[1],5),'unexpected algorithm parameters');
    return oid(fields[0]);
}
function octets(value: BaseBlock | undefined, number = 4, tagClass = 1) {
    requirePdfMac(tag(value,number,tagClass) && (value instanceof OctetString || value instanceof Primitive) && !value.idBlock.isConstructed && !value.lenBlock.isIndefiniteForm,'invalid byte string');
    return Buffer.from(value.valueBlock.valueHexView);
}
function versionZero(value: BaseBlock | undefined) {
    requirePdfMac(tag(value,2) && value instanceof Integer && value.valueBlock.valueDec === 0,'unsupplied or unsupported version');
}
function decodeDer(data: Uint8Array, maxNodes = 600) {
    const source = Uint8Array.from(data);
    const parsed = fromBER(source,{ maxDepth:24, maxNodes });
    requirePdfMac(parsed.offset === source.length && !parsed.result.lenBlock.isIndefiniteForm,'invalid DER');
    return parsed.result;
}
function equalBytes(left: Uint8Array,right: Uint8Array,cryptography: typeof import('node:crypto')) {
    return left.length === right.length && cryptography.timingSafeEqual(left,right);
}
function documentHash(cryptography: typeof import('node:crypto'), name: string) {
    return name === 'shake256' ? cryptography.createHash(name,{outputLength:64}) : cryptography.createHash(name);
}
function authenticateToken(bytes: Uint8Array, fileKey: Buffer, salt: Buffer, cryptography: typeof import('node:crypto'), signatureValue?: Uint8Array) {
    const cms = new ContentInfo({schema:decodeDer(bytes)});
    requirePdfMac(cms.contentType === AUTHENTICATED_DATA,'unexpected CMS content type');
    const fields = entries(cmsContent(cms),16);
    requirePdfMac(fields.length === 7,'incorrect AuthenticatedData fields');
    const [version,recipients,macAlgorithm,digestAlgorithm,content,attrs,mac] = fields;
    versionZero(version);
    requirePdfMac(algorithm(macAlgorithm) === HMAC_SHA256,'unsupported MAC algorithm');
    const digestOid = algorithm(digestAlgorithm,1);
    const digestName = digestAlgorithms.get(digestOid);
    requirePdfMac(digestName,'unsupported document digest');
    requirePdfMac(attrs, 'missing authenticated attributes');
    const signedAttrs = entries(attrs,2,3);
    const recipientInfos = entries(recipients,17);
    requirePdfMac(recipientInfos.length === 1,'exactly one recipient is required');
    const passwordRecipient = entries(recipientInfos[0],3,3);
    requirePdfMac(passwordRecipient.length === 4,'invalid password recipient');
    const [recipientVersion,kdf,keyWrap,wrapped] = passwordRecipient;
    versionZero(recipientVersion);
    requirePdfMac(algorithm(kdf,0) === PDF_KEY_DERIVATION && algorithm(keyWrap) === WRAP_AES_256,'unsupported key protection');
    const wrappedKey = octets(wrapped);
    requirePdfMac(wrappedKey.length === 40,'invalid wrapped key size');

    const keyEncryptionKey = Buffer.from(cryptography.hkdfSync('sha256',fileKey,salt,Buffer.from('PDFMAC'),32));
    let key: Buffer | undefined;
    try {
        const unwrap = cryptography.createDecipheriv('id-aes256-wrap',keyEncryptionKey,Buffer.alloc(8,0xa6));
        key = Buffer.concat([unwrap.update(wrappedKey),unwrap.final()]);
        const authenticated = Buffer.from(attrs.valueBeforeDecodeView);
        requirePdfMac(authenticated[0] === 0xa2,'invalid authenticated attribute block');
        // CMS authenticates the SET OF encoding, without the implicit context tag.
        authenticated[0] = 0x31;
        const expected = cryptography.createHmac('sha256',key).update(authenticated).digest();
        requirePdfMac(equalBytes(expected,octets(mac),cryptography),'authenticated attributes do not match');
    } finally {
        keyEncryptionKey.fill(0);
        key?.fill(0);
    }

    const payload = entries(content,16);
    requirePdfMac(payload.length === 2 && oid(payload[0]) === PDF_INTEGRITY_INFO,'invalid integrity information content type');
    const wrapper = entries(payload[1],0,3);
    requirePdfMac(wrapper.length === 1,'invalid integrity information content');
    const message = octets(wrapper[0]);

    const claims = new Map<string, BaseBlock[]>();
    for (const attr of signedAttrs) {
        const parts = entries(attr,16);
        requirePdfMac(parts.length === 2,'invalid signed attribute');
        const name = oid(parts[0]);
        const values = entries(parts[1],17);
        requirePdfMac(values.length > 0 && !claims.has(name),'duplicate or empty signed attribute');
        claims.set(name,values);
    }
    const uniqueClaim = (name: string) => {
        const values = claims.get(name);
        requirePdfMac(values?.length === 1,'required signed attribute is missing');
        return values[0];
    };
    requirePdfMac(oid(uniqueClaim(CONTENT_TYPE)) === PDF_INTEGRITY_INFO,'incorrect content type attribute');
    const protectedAlgorithms = entries(uniqueClaim(ALGORITHM_PROTECTION),16);
    requirePdfMac(protectedAlgorithms.length === 2 && algorithm(protectedAlgorithms[0]) === digestOid &&
        algorithm(protectedAlgorithms[1],2) === HMAC_SHA256,'signed algorithm declarations disagree');
    const observedMessageDigest = documentHash(cryptography,digestName).update(message).digest();
    requirePdfMac(equalBytes(observedMessageDigest,octets(uniqueClaim(MESSAGE_DIGEST)),cryptography),'integrity information digest does not match');

    const integrityBody = entries(decodeDer(message),16);
    requirePdfMac(integrityBody.length === (signatureValue ? 3 : 2),'incorrect document or signature integrity information');
    versionZero(integrityBody[0]);
    if (signatureValue) {
        const observedSignature = documentHash(cryptography,digestName).update(signatureValue).digest();
        requirePdfMac(equalBytes(observedSignature,octets(integrityBody[2],0,3),cryptography),'signature value does not match');
    }
    return { digestName, documentDigest:octets(integrityBody[1]) };
}

export function verifyPdfStandaloneMac(file: Buffer | undefined, encryption: PdfDictValue, trailer: PdfDictValue, fileKey: Buffer, cryptography: typeof import('node:crypto')) {
    const salt = encryption.entries.KDFSalt;
    const auth = trailer.entries.AuthCode;
    const entry = isPdfDict(auth) ? auth.entries : undefined;
    const bytes = typeof entry?.MAC === 'string' ? Buffer.from(entry.MAC,'latin1') : undefined;
    const range = entry?.ByteRange;
    requirePdfMac(typeof salt === 'string' && salt.length === 32 && bytes && bytes.length > 0 && bytes.length <= 16384,'missing salt or standalone token');
    requirePdfMac(file && isList(range) && range.length === 4,'missing document or MAC byte range');
    const [start, tokenStart, tokenEnd, tail] = range;
    requirePdfMac(start === 0 && typeof tokenStart === 'number' && typeof tokenEnd === 'number' && typeof tail === 'number'
        && [tokenStart, tokenEnd, tail].every(value=>Number.isSafeInteger(value) && value>=0)
        && tokenEnd - tokenStart === 2*bytes.length + 2 && tokenEnd <= file.length && tail === file.length - tokenEnd,
        'byte range must cover the full document outside the token');
    const literal = file.toString('ascii',tokenStart,tokenEnd);
    requirePdfMac(/^<[0-9a-f]+>$/iu.test(literal) && equalBytes(Buffer.from(literal.slice(1,-1),'hex'),bytes,cryptography),
        'byte range does not exclude the parsed MAC token');
    const { digestName, documentDigest } = authenticateToken(bytes,fileKey,Buffer.from(salt,'latin1'),cryptography);
    const observed = documentHash(cryptography,digestName).update(file.subarray(0,tokenStart)).update(file.subarray(tokenEnd)).digest();
    requirePdfMac(equalBytes(observed,documentDigest,cryptography),'document contents do not match');
    return digestName;
}

/** Authenticate the current revision and signer value through the file key. Certificate trust is checked separately. */
export function verifyPdfAttachedMac(file: Buffer, encryption: PdfDictValue, coverage: import('./pdfSignatureCoverage.js').PdfSignatureCoverage | undefined, fileKey: Buffer, cryptography: typeof import('node:crypto')) {
    const salt = encryption.entries.KDFSalt;
    requirePdfMac(typeof salt === 'string' && salt.length === 32 && coverage?.end === file.length
        && coverage.laterRevisions === 0 && coverage.contents.length <= 1024 * 1024,'signature byte range must cover the full document');
    const [,tokenStart,tokenEnd] = coverage.byteRange;
    requirePdfMac(tokenEnd - tokenStart === 2 * coverage.contents.length + 2,'invalid signature token length');
    const der = derContents(coverage.contents);
    requirePdfMac(der,'invalid signature envelope');
    const cms = new ContentInfo({schema:decodeDer(der,4096)});
    requirePdfMac(cms.contentType === SIGNED_DATA,'signature envelope must hold CMS SignedData');
    const signed = new SignedData({schema:cmsContent(cms)});
    requirePdfMac(signed.signerInfos.length === 1,'exactly one signer is required');
    const signer = itemAt(signed.signerInfos, 0);
    const value = octets(signer.signature);
    requirePdfMac(value.length > 0,'missing signer value');
    const authData = oneAttribute(signer.unsignedAttrs?.attributes ?? [],PDF_MAC_ATTRIBUTE);
    requirePdfMac(authData,'missing or duplicate PDF MAC attribute');
    // Retain original DER so the exact authenticated attributes are verified.
    const token = Buffer.from(authData.valueBeforeDecodeView);
    requirePdfMac(token.length > 0 && token.length <= 16384,'invalid attached MAC size');
    const { digestName, documentDigest } = authenticateToken(token,fileKey,Buffer.from(salt,'latin1'),cryptography,value);
    const observed = documentHash(cryptography,digestName).update(file.subarray(0,tokenStart)).update(file.subarray(tokenEnd)).digest();
    requirePdfMac(equalBytes(observed,documentDigest,cryptography),'document contents do not match');
    return digestName;
}

function tokenEncoder(cryptography: typeof import('node:crypto'), fileKey: Buffer, salt: Buffer<ArrayBuffer>, digestName: string) {
    const digestOid = [...digestAlgorithms].find(([, name]) => name === digestName)?.[0];
    requirePdfMac(digestOid, 'invalid digest algorithm for incremental save');
    const key = cryptography.randomBytes(32);
    let kek: Buffer | undefined;
    const oid = (value: string | undefined) => new ObjectIdentifier({ ...(value !== undefined && { value }) });
    const zero = () => new Integer({value:0});
    const bytes = (value: Uint8Array) => new OctetString({valueHex:Uint8Array.from(value).buffer});
    const sequence = (...value: BaseBlock[]) => new Sequence({value});
    const set = (...value: BaseBlock[]) => new DerSet({value});
    const tagged = (tagNumber: number, ...value: BaseBlock[]) => new Constructed({idBlock:{tagClass:3,tagNumber},value});
    const der = (box: BaseBlock) => Buffer.from(box.toBER(false));
    const algorithm = (value: string | undefined) => sequence(oid(value));
    const attribute = (id: string, value: BaseBlock) => sequence(oid(id),set(value));
    try {
        kek = Buffer.from(cryptography.hkdfSync('sha256',fileKey,salt,Buffer.from('PDFMAC'),32));
        const wrap = cryptography.createCipheriv('id-aes256-wrap',kek,Buffer.alloc(8,0xa6));
        const wrappedKey = Buffer.concat([wrap.update(key),wrap.final()]);
        function encode(documentDigest: NonSharedBuffer) {
            const integrity = der(sequence(zero(),bytes(documentDigest)));
            const integrityDigest = documentHash(cryptography,digestName).update(integrity).digest();
            const attrs = [
                attribute(CONTENT_TYPE,oid(PDF_INTEGRITY_INFO)),
                attribute(MESSAGE_DIGEST,bytes(integrityDigest)),
                attribute(ALGORITHM_PROTECTION,sequence(algorithm(digestOid),tagged(2,oid(HMAC_SHA256)))),
            ].sort((left,right)=>Buffer.compare(der(left),der(right)));
            const mac = cryptography.createHmac('sha256',key).update(der(set(...attrs))).digest();
            const recipient = tagged(3,zero(),tagged(0,oid(PDF_KEY_DERIVATION)),algorithm(WRAP_AES_256),bytes(wrappedKey));
            const body = sequence(zero(),set(recipient),algorithm(HMAC_SHA256),tagged(1,oid(digestOid)),
                sequence(oid(PDF_INTEGRITY_INFO),tagged(0,bytes(integrity))),tagged(2,...attrs),bytes(mac));
            return der(sequence(oid(AUTHENTICATED_DATA),tagged(0,body)));
        }
        return { encode, close:() => key.fill(0) };
    } catch (error) {
        key.fill(0);
        throw error;
    } finally { kek?.fill(0); }
}

/** Finish a trailer while authenticating all bytes except the MAC hex string, including its delimiters. */
export function sealPdfStandaloneMac(prefix: Buffer[], suffix: Buffer, fileKey: Buffer, salt: Buffer<ArrayBuffer>, digestName: string, cryptography: typeof import('node:crypto')) {
    const token = tokenEncoder(cryptography,fileKey,salt,digestName);
    try {
        const hash = documentHash(cryptography,digestName);
        const placeholder = token.encode(documentHash(cryptography,digestName).digest());
        const documentSuffix = Buffer.concat([Buffer.from(' >>','ascii'),suffix]);
        const byteRange = (...values: number[]) => Buffer.from(
            ` /AuthCode << /MACLocation /Standalone /ByteRange [0 ${values.map(value=>String(value).padStart(16,'0')).join(' ')}] /MAC `, 'ascii');
        const tokenStart = prefix.reduce((total,chunk)=>total+chunk.byteLength,0) + byteRange(0,0,0).byteLength;
        const tokenEnd = tokenStart + 2*placeholder.byteLength + 2;
        const authCode = byteRange(tokenStart,tokenEnd,documentSuffix.byteLength);
        for (const chunk of prefix) hash.update(chunk);
        const mac = token.encode(hash.update(authCode).update(documentSuffix).digest());
        requirePdfMac(mac.byteLength === placeholder.byteLength,'unexpected incremental token length');
        return Buffer.concat([...prefix,authCode,Buffer.from(`<${mac.toString('hex')}>`,'ascii'),documentSuffix]);
    } finally { token.close(); }
}
