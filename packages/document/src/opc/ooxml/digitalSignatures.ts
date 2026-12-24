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
import type {
    WorkbookSignature as PackageSignature, WorkbookSignatureCertificate as SignatureCertificate,
    WorkbookSignatureReference as SignatureReference,
} from '@mokrew/contracts/spreadsheet-package';
import { itemAt } from '@mokrew/contracts/field-values';
import type {
  OoxmlDraftEntries, OoxmlEntrySource, OoxmlPackageModel, OoxmlXmlDocument, OoxmlXmlElement,
  OoxmlXmlNode, OoxmlXmlParent,
} from './types.js';
import * as path from 'node:path';
import { createHash, verify, X509Certificate } from 'node:crypto';
import { createOoxmlPartLookup, readArchiveText } from '../opc/package.js';
import { updateOoxmlContentTypes } from './contentTypes.js';
import { ooxmlContentTypeForPart, parseOoxmlPackageModel } from './packageModel.js';
import { updateOoxmlRelationships } from './relationships.js';
import { assertOpcPartName } from './packIri.js';
import { processMarkupCompatibility } from './mce.js';
import { childOoxmlElements, getOoxmlAttribute, parseOoxmlXml } from './xmlAst.js';
import type { OoxmlPartDrafts } from './xmlAst.js';

const DIGITAL_SIGNATURE_RELATIONSHIP_PREFIX = 'http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/';

const signatureMedia = {
    origin: 'application/vnd.openxmlformats-package.digital-signature-origin',
    signature: 'application/vnd.openxmlformats-package.digital-signature-xmlsignature+xml',
    certificate: 'application/vnd.openxmlformats-package.digital-signature-certificate',
};
function signatureRole(role: string): role is keyof typeof signatureMedia {
    return Object.hasOwn(signatureMedia, role);
}
function hasRole(model: OoxmlPackageModel, part: string, role: keyof typeof signatureMedia) {
    return ooxmlContentTypeForPart(model.contentTypes, part)?.toLowerCase() === signatureMedia[role];
}

export function removeOoxmlDigitalSignatures(entries: OoxmlDraftEntries, model = parseOoxmlPackageModel(entries), xmlParts?: OoxmlPartDrafts & { delete(path: string): boolean }) {
    const signatureTargets = new Set<string>();
    const relationshipRemovals: { sourcePart: string; removeIds: string[] }[] = [];
    for (const relationshipSet of model.relationshipSets) {
        const removeIds: string[] = [];
        for (const relationship of relationshipSet.relationships) {
            if (!relationship.type.startsWith(DIGITAL_SIGNATURE_RELATIONSHIP_PREFIX)) continue;
            const role = relationship.type.slice(DIGITAL_SIGNATURE_RELATIONSHIP_PREFIX.length);
            if (!signatureRole(role)) continue;
            removeIds.push(relationship.id);
            if (relationship.targetMode !== 'Internal') continue;
            const part = partPathWithoutSuffix(relationship.resolvedTarget);
            // A malformed certificate link must never turn signature removal into a worksheet deletion.
            if (entries.has(part) && !hasRole(model, part, role)) throw new Error('Wrong signature part type: ' + part);
            signatureTargets.add(part);
        }
        if (removeIds.length > 0)
            relationshipRemovals.push({ sourcePart: relationshipSet.sourcePart, removeIds });
    }
    if (signatureTargets.size === 0 && relationshipRemovals.length === 0) {
        return Object.freeze({ changed: false, changedParts: Object.freeze([]) });
    }
    const changedParts = new Set<string>();
    for (const { sourcePart, removeIds } of relationshipRemovals) {
        if (sourcePart && signatureTargets.has(sourcePart))
            continue;
        const receipt = updateOoxmlRelationships(entries, sourcePart, { removeIds }, xmlParts);
        for (const partPath of receipt.changedParts)
            changedParts.add(partPath);
    }
    const current = xmlParts ?? entries;
    for (const partPath of signatureTargets) {
        if (current.delete(partPath))
            changedParts.add(partPath);
        const relationshipPart = relationshipPartForSource(partPath);
        if (current.delete(relationshipPart))
            changedParts.add(relationshipPart);
    }
    const contentTypes = updateOoxmlContentTypes(entries, {
        cleanupOrphans: true,
        cleanupUnusedDefaults: true,
    }, xmlParts);
    if (contentTypes.changed)
        changedParts.add('[Content_Types].xml');
    return Object.freeze({
        changed: changedParts.size > 0,
        changedParts: Object.freeze([...changedParts].sort()),
    });
}

function partPathWithoutSuffix(target: string) {
    const suffixIndex = target.search(/[?#]/u);
    return suffixIndex >= 0 ? target.slice(0, suffixIndex) : target;
}

function relationshipPartForSource(sourcePart: string): string {
    return path.posix.join(path.posix.dirname(sourcePart), '_rels', `${path.posix.basename(sourcePart)}.rels`);
}
const XML_SIGNATURE = 'http://www.w3.org/2000/09/xmldsig#';
const PACKAGING_SIGNATURE = 'http://schemas.openxmlformats.org/package/2006/digital-signature';
const RELATIONSHIPS = 'http://schemas.openxmlformats.org/package/2006/relationships';
// ECMA-376-2 §10.5.8.2 and the original Office URI still used by signed packages.
const relationshipTransforms = new Set([
    'http://schemas.openxmlformats.org/package/2006/RelationshipTransform',
    'http://schemas.openxmlformats.org/package/2005/06/RelationshipTransform',
]);
const C14N = 'http://www.w3.org/TR/2001/REC-xml-c14n-20010315';
const C14N_WITH_COMMENTS = C14N + '#WithComments';
const XMLNS = 'http://www.w3.org/2000/xmlns/';
const XML = 'http://www.w3.org/XML/1998/namespace';
const digestAlgorithms = new Map([
    [XML_SIGNATURE + 'sha1', 'sha1'],
    ['http://www.w3.org/2001/04/xmlenc#sha256', 'sha256'],
    ['http://www.w3.org/2001/04/xmldsig-more#sha384', 'sha384'],
    ['http://www.w3.org/2001/04/xmlenc#sha512', 'sha512'],
]);
const signatureAlgorithms = new Map([
    [XML_SIGNATURE + 'rsa-sha1', 'sha1'],
    ['http://www.w3.org/2001/04/xmldsig-more#rsa-sha256', 'sha256'],
    ['http://www.w3.org/2001/04/xmldsig-more#rsa-sha384', 'sha384'],
    ['http://www.w3.org/2001/04/xmldsig-more#rsa-sha512', 'sha512'],
]);
for (const digest of ['sha256', 'sha384', 'sha512']) {
    signatureAlgorithms.set('http://www.w3.org/2001/04/xmldsig-more#ecdsa-' + digest, digest);
}
const element = (parent: OoxmlXmlParent | undefined, name: string, namespace = XML_SIGNATURE) => parent && childOoxmlElements(parent, namespace, name)[0];
const attribute = (node: OoxmlXmlElement, name: string) => getOoxmlAttribute(node, '', name);
const textValue = (node: OoxmlXmlElement | undefined) => node?.children.filter(item => item.kind === 'text' || item.kind === 'cdata').map(item => item.value).join('').trim();
const algorithm = (node: OoxmlXmlElement | undefined) => node && attribute(node, 'Algorithm');
const canonicalMethod = (value: string | undefined) => value === C14N || value === C14N_WITH_COMMENTS;
const order = (left: string, right: string) => left < right ? -1 : left === right ? 0 : 1;

export function inspectOoxmlDigitalSignatures(entries: OoxmlEntrySource, model = parseOoxmlPackageModel(entries)) {
    const relationships = new Map(model.relationshipSets.map(set => [set.sourcePart, set.relationships]));
    const internal = (source: string, role: string) => (relationships.get(source) ?? [])
        .filter(rel => rel.targetMode === 'Internal' && rel.type === DIGITAL_SIGNATURE_RELATIONSHIP_PREFIX + role)
        .map(rel => partPathWithoutSuffix(rel.resolvedTarget));
    const origins = internal('', 'origin');
    const seen = new Set<string>();
    const signatures: PackageSignature[] = [];
    for (const origin of origins) {
        const parts = entries.has(origin) ? internal(origin, 'signature') : [];
        if (!parts.length) signatures.push({ origin, status: 'unavailable', reason: 'missing-signature' });
        for (const part of parts) {
            if (seen.has(part)) continue;
            seen.add(part);
            try {
                const certificateParts = internal(part, 'certificate');
                const reason = origins.length !== 1 ? 'multiple-origins'
                    : !hasRole(model, origin, 'origin') || entries.get(origin)?.byteLength !== 0 ? 'invalid-origin'
                    : !hasRole(model, part, 'signature') ? 'invalid-signature-part'
                    : certificateParts.some(path => !hasRole(model, path, 'certificate')) ? 'invalid-certificate-part' : undefined;
                if (reason) signatures.push({ origin, part, status: 'invalid', reason });
                else signatures.push({ origin, ...inspectSignature(entries, model, part, certificateParts) });
            }
            catch (error) { signatures.push({ origin, part, status: 'unavailable', reason: error instanceof Error ? error.message : String(error) }); }
        }
    }
    for (const part of model.specialParts.signatures) {
        if (!seen.has(part)) signatures.push({ part, status: 'unavailable', reason: 'missing-origin' });
    }
    return { origins, signatures };
}

function inspectSignature(entries: OoxmlEntrySource, model: OoxmlPackageModel, part: string, certificateParts: string[]): PackageSignature {
    const document = parseOoxmlXml(readArchiveText(entries, part), part, { maxSourceCharacters: 8_000_000 });
    const root = element(document, 'Signature');
    const signedInfo = element(root, 'SignedInfo');
    const objects = root ? childOoxmlElements(root, XML_SIGNATURE, 'Object') : [];
    const packageObject = objects.find(node => attribute(node, 'Id') === 'idPackageObject');
    const manifest = element(packageObject, 'Manifest');
    if (!root || !signedInfo || !packageObject || !manifest) throw new Error('Package signature metadata is incomplete');
    const signedObjects = childOoxmlElements(signedInfo, XML_SIGNATURE, 'Reference');
    const manifestRefs = childOoxmlElements(manifest, XML_SIGNATURE, 'Reference');
    const packageReferences = signedObjects.filter(node => attribute(node, 'URI') === '#idPackageObject');
    const objectChildren = childOoxmlElements(packageObject);
    if (packageReferences.length !== 1 || objects.filter(node => attribute(node, 'Id') === 'idPackageObject').length !== 1
        || childOoxmlElements(root, XML_SIGNATURE, 'SignedInfo').length !== 1
        || childOoxmlElements(root, XML_SIGNATURE, 'SignatureValue').length !== 1
        || objectChildren.length !== 2 || objectChildren[0] !== manifest
        || objectChildren[1] !== element(packageObject, 'SignatureProperties') || !manifestRefs.length) {
        return { part, status: 'invalid', reason: 'invalid-package-object' };
    }
    const lookup = createOoxmlPartLookup(entries);
    const transformed = new Set<string>();
    const coverage = manifestRefs.map(node => inspectPartReference(entries, model, node, lookup, transformed));
    const property = element(element(packageObject, 'SignatureProperties'), 'SignatureProperty');
    const time = element(property, 'SignatureTime', PACKAGING_SIGNATURE);
    const signingTime = textValue(element(time, 'Value', PACKAGING_SIGNATURE));
    const timeFormat = textValue(element(time, 'Format', PACKAGING_SIGNATURE));
    const certificates = certificateParts.map((path: string) => certificateRecord(path, entries.get(path)));
    const keyInfo = element(root, 'KeyInfo');
    const embedded = keyInfo ? childOoxmlElements(keyInfo, XML_SIGNATURE, 'X509Data')
        .flatMap(data => childOoxmlElements(data, XML_SIGNATURE, 'X509Certificate')).map(textValue) : [];
    for (const encoded of embedded) certificates.push(certificateRecord(part, decodeBase64(encoded), encoded));
    const method = algorithm(element(signedInfo, 'CanonicalizationMethod'));
    const signatureMethod = algorithm(element(signedInfo, 'SignatureMethod'));
    const signatureAlgorithm = signatureMethod && signatureAlgorithms.get(signatureMethod);
    const signatureValue = decodeBase64(textValue(element(root, 'SignatureValue')));
    const objectResults = signedObjects.map(node => {
        const id = attribute(node, 'URI')?.match(/^#([^/]+)$/u)?.[1];
        const nodes = objects.filter(object => attribute(object, 'Id') === id);
        if (nodes.length !== 1 || !id) return 'unavailable';
        const transforms = referenceTransforms(node);
        if (transforms.length > 1 || transforms.length === 1 && !canonicalMethod(algorithm(transforms[0]))) return 'unavailable';
        return checkDigest(node, canonicalXml(itemAt(nodes, 0), [root], algorithm(transforms[0]) === C14N_WITH_COMMENTS));
    });
    let verification = 'unavailable';
    if (signatureAlgorithm && canonicalMethod(method) && signatureValue) {
        const input = Buffer.from(canonicalXml(signedInfo, [root], method === C14N_WITH_COMMENTS));
        // §10.9 gives usable KeyInfo certificates priority over related certificate parts.
        // Never promote an integrity match to a trusted signer without an independent trust store.
        const inline = certificates.filter(cert => cert.part === part && cert.certificate);
        const candidates = inline.length ? inline : certificates.filter(cert => cert.certificate);
        if (candidates.length) {
            verification = candidates.some(({ certificate }) => {
                if (!certificate) return false;
                const key = certificate.publicKey;
                const details = key.asymmetricKeyDetails;
                if (!details) return false;
                if (signatureMethod.includes('#ecdsa-')) {
                    if (key.asymmetricKeyType !== 'ec' || !['prime256v1', 'secp384r1', 'secp521r1'].includes(details.namedCurve ?? '')) return false;
                    return verify(signatureAlgorithm, input, { key, dsaEncoding: 'ieee-p1363' }, signatureValue);
                }
                return key.asymmetricKeyType === 'rsa' && details.modulusLength !== undefined && details.modulusLength >= 1024
                    && verify(signatureAlgorithm, input, key, signatureValue);
            }) ? 'match' : 'mismatch';
        }
    }
    const results = [...coverage.map(reference => reference.status), ...objectResults, verification];
    const status = results.includes('mismatch') ? 'invalid'
        : results.every(result => result === 'match') ? 'integrity-valid' : 'unavailable';
    return {
        part, coverage, status,
        ...(signingTime !== undefined && { signingTime }),
        ...(timeFormat !== undefined && { timeFormat }),
        certificates: certificates.map(({ certificate, ...details }) => details),
    };
}

function certificateRecord(part: string, bytes: Uint8Array | undefined, encoded?: string): SignatureCertificate & { certificate?: X509Certificate } {
    try {
        const certificate = new X509Certificate(bytes ?? Buffer.alloc(0));
        return { part, certificate, subject: certificate.subject, issuer: certificate.issuer,
            fingerprint: certificate.fingerprint256, validation: 'untrusted' };
    } catch {
        return { part, validation: 'unavailable', ...(encoded ? { encoded } : {}) };
    }
}

function decodeBase64(encoded: string | undefined) {
    const value = encoded?.replace(/\s/gu, '');
    return value && /^(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/]{2}==|[A-Za-z0-9+/]{3}=)?$/u.test(value) ? Buffer.from(value, 'base64') : undefined;
}

function referenceTransforms(node: OoxmlXmlElement) {
    const transforms = element(node, 'Transforms');
    return transforms ? childOoxmlElements(transforms, XML_SIGNATURE, 'Transform') : [];
}

function inspectPartReference(entries: OoxmlEntrySource, model: OoxmlPackageModel, node: OoxmlXmlElement, lookup: ReturnType<typeof createOoxmlPartLookup>, transformed: Set<string>): SignatureReference {
    const uri = attribute(node, 'URI');
    const match = /^\/([^?#]+)\?ContentType=([^#]+)$/u.exec(uri ?? '');
    const transforms = referenceTransforms(node);
    const methods = transforms.map(algorithm);
    const listed = methods.filter(method => method !== undefined);
    const relTransform = methods.findIndex(method => method !== undefined && relationshipTransforms.has(method));
    let part: string | undefined;
    let selection: Pick<SignatureReference, 'selectedIds' | 'selectedTypes'> = {};
    let status: SignatureReference['status'] = 'unavailable';
    try {
        if (!match) return { ...(uri !== undefined && { uri }), status: 'mismatch', transforms: listed };
        assertOpcPartName('/' + match[1]);
        part = lookup(match[1]);
        const actualType = part && ooxmlContentTypeForPart(model.contentTypes, part);
        if (!part || actualType?.toLowerCase() !== decodeURIComponent(itemAt(match, 2)).toLowerCase()) status = 'mismatch';
        else if (relTransform === 0 && methods.length === 2 && canonicalMethod(methods[1])
            && actualType.toLowerCase() === 'application/vnd.openxmlformats-package.relationships+xml' && part.toLowerCase().endsWith('.rels')) {
            const transform = itemAt(transforms, 0);
            const selectedIds = childOoxmlElements(transform, PACKAGING_SIGNATURE, 'RelationshipReference')
                .map(node => attribute(node, 'SourceId'));
            const selectedTypes = childOoxmlElements(transform, PACKAGING_SIGNATURE, 'RelationshipsGroupReference')
                .map(node => attribute(node, 'SourceType'));
            const selectors = [...selectedIds, ...selectedTypes];
            selection = { selectedIds: selectedIds.filter(id => id !== undefined), selectedTypes: selectedTypes.filter(type => type !== undefined) };
            const present = (id: string | undefined): id is string => !!id;
            if (transformed.has(part) || !selectors.length || !selectedIds.every(present) || !selectedTypes.every(present)
                || selectors.length !== childOoxmlElements(transform).length) status = 'mismatch';
            else status = checkDigest(node, relationshipTransform(readArchiveText(entries, part), selectedIds, selectedTypes));
            transformed.add(part);
        } else if (methods.length === 0) status = checkDigest(node, entries.get(part));
        else if (methods.length === 1 && canonicalMethod(methods[0])) {
            const doc = parseOoxmlXml(readArchiveText(entries, part), part);
            status = checkDigest(node, canonicalDocument(doc, methods[0] === C14N_WITH_COMMENTS));
        }
    } catch { status = 'mismatch'; }
    return { ...(uri !== undefined && { uri }), ...(part !== undefined && { part }), status, transforms: listed, ...selection };
}

function checkDigest(node: OoxmlXmlElement, bytes: string | Uint8Array | undefined): SignatureReference['status'] {
    const method = algorithm(element(node, 'DigestMethod'));
    const digest = method && digestAlgorithms.get(method);
    const expected = decodeBase64(textValue(element(node, 'DigestValue')));
    if (!digest || !expected) return 'unavailable';
    if (bytes === undefined) return 'mismatch';
    return createHash(digest).update(bytes).digest().equals(expected) ? 'match' : 'mismatch';
}

export function requiredRelationshipAttribute(node: OoxmlXmlElement, name: 'Id' | 'Type') {
    const value = attribute(node, name);
    if (!value) throw new Error('Missing signed relationship ' + name);
    return value;
}

function relationshipTransform(xml: string, ids: string[], types: string[]) {
    const known = new Set([RELATIONSHIPS, 'http://schemas.openxmlformats.org/markup-compatibility/2006']);
    const source = processMarkupCompatibility(parseOoxmlXml(xml, 'signed Relationships'), known, { ignorePreservation: true });
    const root = element(source, 'Relationships', RELATIONSHIPS);
    if (!root) throw new Error('Signed Relationships root is missing');
    // Selection is ASCII case-insensitive, unlike sorting and the serialized values (§10.6).
    const fold = (value: string) => value.replace(/[A-Z]/gu, (char: string) => char.toLowerCase());
    const idSet = new Set(ids.map(fold)), typeSet = new Set(types.map(fold));
    const selected = childOoxmlElements(root, RELATIONSHIPS, 'Relationship')
        .filter(node => idSet.has(fold(requiredRelationshipAttribute(node, 'Id'))) || typeSet.has(fold(requiredRelationshipAttribute(node, 'Type'))))
        .sort((left, right) => order(requiredRelationshipAttribute(left, 'Id'), requiredRelationshipAttribute(right, 'Id')));
    const children = selected.map(node => {
        const attrs = ['Id', 'Target', 'TargetMode', 'Type'].map(name =>
            ' ' + name + '="' + canonicalAttribute(attribute(node, name) ?? (name === 'TargetMode' ? 'Internal' : '')) + '"').join('');
        return '<Relationship' + attrs + '></Relationship>';
    });
    return '<Relationships xmlns="' + RELATIONSHIPS + '">' + children.join('') + '</Relationships>';
}

function canonicalAttribute(value: string) {
    return value.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('"', '&quot;')
        .replaceAll('\t', '&#x9;').replaceAll('\n', '&#xA;').replaceAll('\r', '&#xD;');
}

function canonicalText(value: string) {
    return value.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;').replaceAll('\r', '&#xD;');
}

function namespaceMap(node: OoxmlXmlElement, previous: ReadonlyMap<string, string>) {
    const namespaces = new Map(previous);
    for (const item of node.attributes) {
        if (item.name.namespaceUri === XMLNS) {
            const prefix = item.name.prefix ? item.name.localName : '';
            if (prefix !== 'xml') namespaces.set(prefix, item.value);
        }
    }
    return namespaces;
}

function canonicalXml(node: OoxmlXmlElement, ancestors: readonly OoxmlXmlElement[], comments: boolean) {
    const base = new Map([['', '']]);
    const inherited = ancestors.reduce((previous, ancestor) => namespaceMap(ancestor, previous), base);
    const xmlAttributes = new Map<string, OoxmlXmlElement['attributes'][number]>();
    for (const ancestor of ancestors) for (const item of ancestor.attributes) {
        if (item.name.namespaceUri === XML) xmlAttributes.set(item.name.localName, item);
    }
    return canonicalNode(node, inherited, base, comments, [...xmlAttributes.values()]);
}

function canonicalDocument(document: OoxmlXmlDocument, comments: boolean) {
    let afterElement = false;
    return document.children.map(node => {
        if (node.kind === 'element') {
            afterElement = true;
            return canonicalXml(node, [], comments);
        }
        if (node.kind === 'processing-instruction' || node.kind === 'comment' && comments) {
            const value = canonicalNode(node, new Map<string, string>(), new Map<string, string>(), comments, []);
            return afterElement ? '\n' + value : value + '\n';
        }
        return '';
    }).join('');
}

function canonicalNode(node: OoxmlXmlNode, inherited: ReadonlyMap<string, string>, parent: ReadonlyMap<string,string>, comments: boolean, inheritedXml: OoxmlXmlElement['attributes'] = []): string {
    if (node.kind === 'text' || node.kind === 'cdata') return canonicalText(node.value);
    if (node.kind === 'comment') return comments ? '<!--' + node.value + '-->' : '';
    if (node.kind === 'processing-instruction') return '<?' + node.target + (node.value ? ' ' + node.value : '') + '?>';
    if (node.kind !== 'element') return '';
    const namespaces = namespaceMap(node, inherited);
    const declarations = [...namespaces].filter(([prefix, value]) => parent.get(prefix) !== value).sort(([left], [right]) => order(left, right))
        .map(([prefix, value]) => ' xmlns' + (prefix ? ':' + prefix : '') + '="' + canonicalAttribute(value) + '"').join('');
    const attrs = node.attributes.filter(item => item.name.namespaceUri !== XMLNS);
    for (const item of inheritedXml) {
        if (!attrs.some(own => own.name.qualifiedName === item.name.qualifiedName)) attrs.push(item);
    }
    attrs.sort((left, right) => order(left.name.namespaceUri, right.name.namespaceUri) || order(left.name.localName, right.name.localName));
    const attributes = attrs.map(item => ' ' + item.name.qualifiedName + '="' + canonicalAttribute(item.value) + '"').join('');
    const name = node.name.qualifiedName;
    return '<' + name + declarations + attributes + '>'
        + node.children.map(child => canonicalNode(child, namespaces, namespaces, comments)).join('') + '</' + name + '>';
}
