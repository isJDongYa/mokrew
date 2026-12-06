// @ts-nocheck
// Ported from Echo Ink Studio echoink.document.opc/src/ooxml/digitalSignatures.mjs
import * as path from 'node:path';
import { createHash, verify, X509Certificate } from 'node:crypto';
import { createOoxmlPartLookup, readArchiveText } from '../opc/package.js';
import { updateOoxmlContentTypes } from './contentTypes.js';
import { ooxmlContentTypeForPart, parseOoxmlPackageModel } from './packageModel.js';
import { updateOoxmlRelationships } from './relationships.js';
import { processMarkupCompatibility } from './mce.js';
import { childOoxmlElements, findOoxmlElements, getOoxmlAttribute, parseOoxmlXml } from './xmlAst.js';
import type { OoxmlPartDrafts } from './xmlAst.js';

const DIGITAL_SIGNATURE_RELATIONSHIP_PREFIX = 'http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/';

export function removeOoxmlDigitalSignatures(entries, model = parseOoxmlPackageModel(entries), xmlParts?: OoxmlPartDrafts & { delete(path: string): boolean }) {
    const signatureTargets = new Set();
    const relationshipRemovals = [];
    for (const relationshipSet of model.relationshipSets) {
        const removeIds = [];
        for (const relationship of relationshipSet.relationships) {
            if (!relationship.type.startsWith(DIGITAL_SIGNATURE_RELATIONSHIP_PREFIX))
                continue;
            removeIds.push(relationship.id);
            if (relationship.targetMode === 'Internal')
                signatureTargets.add(partPathWithoutSuffix(relationship.resolvedTarget));
        }
        if (removeIds.length > 0)
            relationshipRemovals.push({ sourcePart: relationshipSet.sourcePart, removeIds });
    }
    if (signatureTargets.size === 0 && relationshipRemovals.length === 0) {
        return Object.freeze({ changed: false, changedParts: Object.freeze([]) });
    }
    const changedParts = new Set();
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

function partPathWithoutSuffix(target) {
    const suffixIndex = target.search(/[?#]/u);
    return suffixIndex >= 0 ? target.slice(0, suffixIndex) : target;
}

function relationshipPartForSource(sourcePart) {
    return path.posix.join(path.posix.dirname(sourcePart), '_rels', `${path.posix.basename(sourcePart)}.rels`);
}
const XML_SIGNATURE = 'http://www.w3.org/2000/09/xmldsig#';
const PACKAGING_SIGNATURE = 'http://schemas.openxmlformats.org/package/2006/digital-signature';
const RELATIONSHIPS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const RELATIONSHIP_TRANSFORM = 'http://schemas.openxmlformats.org/package/2005/06/RelationshipTransform';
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
const element = (parent, name, namespace = XML_SIGNATURE) => parent && childOoxmlElements(parent, namespace, name)[0];
const attribute = (node, name) => getOoxmlAttribute(node, '', name);
const textValue = node => node?.children.filter(item => item.kind === 'text' || item.kind === 'cdata').map(item => item.value).join('').trim();
const algorithm = node => attribute(node, 'Algorithm');
const canonicalMethod = value => value === C14N || value === C14N_WITH_COMMENTS;
const order = (left, right) => left < right ? -1 : left === right ? 0 : 1;

export function inspectOoxmlDigitalSignatures(entries, model = parseOoxmlPackageModel(entries)) {
    const relationships = new Map(model.relationshipSets.map(set => [set.sourcePart, set.relationships]));
    const internal = (source, role) => (relationships.get(source) ?? [])
        .filter(rel => rel.targetMode === 'Internal' && rel.type === DIGITAL_SIGNATURE_RELATIONSHIP_PREFIX + role)
        .map(rel => partPathWithoutSuffix(rel.resolvedTarget));
    const origins = internal('', 'origin');
    const seen = new Set();
    const signatures = [];
    for (const origin of origins) {
        const parts = entries.has(origin) ? internal(origin, 'signature') : [];
        if (!parts.length) signatures.push({ origin, status: 'unavailable', reason: 'missing-signature' });
        for (const part of parts) {
            if (seen.has(part)) continue;
            seen.add(part);
            try { signatures.push({ origin, ...inspectSignature(entries, model, part, internal(part, 'certificate')) }); }
            catch (error) { signatures.push({ origin, part, status: 'unavailable', reason: error.message }); }
        }
    }
    for (const part of model.specialParts.signatures) {
        if (!seen.has(part)) signatures.push({ part, status: 'unavailable', reason: 'missing-origin' });
    }
    return { origins, signatures };
}

function inspectSignature(entries, model, part, certificateParts) {
    const document = parseOoxmlXml(readArchiveText(entries, part), part, { maxSourceCharacters: 8_000_000 });
    const root = element(document, 'Signature');
    const signedInfo = element(root, 'SignedInfo');
    const objects = root ? childOoxmlElements(root, XML_SIGNATURE, 'Object') : [];
    const packageObject = objects.find(node => attribute(node, 'Id') === 'idPackageObject');
    const manifest = element(packageObject, 'Manifest');
    if (!root || !signedInfo || !manifest) throw new Error('Package signature metadata is incomplete');
    const signedObjects = childOoxmlElements(signedInfo, XML_SIGNATURE, 'Reference');
    const manifestRefs = childOoxmlElements(manifest, XML_SIGNATURE, 'Reference');
    const lookup = createOoxmlPartLookup(entries);
    const coverage = manifestRefs.map(node => inspectPartReference(entries, model, node, lookup));
    const property = element(element(packageObject, 'SignatureProperties'), 'SignatureProperty');
    const time = element(property, 'SignatureTime', PACKAGING_SIGNATURE);
    const signingTime = textValue(element(time, 'Value', PACKAGING_SIGNATURE));
    const timeFormat = textValue(element(time, 'Format', PACKAGING_SIGNATURE));
    const certificates = certificateParts.map(path => certificateRecord(path, entries.get(path)));
    const embedded = findOoxmlElements(root, XML_SIGNATURE, 'X509Certificate').map(node => textValue(node));
    for (const encoded of embedded) certificates.push(certificateRecord(part, decodeBase64(encoded), encoded));
    const method = algorithm(element(signedInfo, 'CanonicalizationMethod'));
    const signatureAlgorithm = signatureAlgorithms.get(algorithm(element(signedInfo, 'SignatureMethod')));
    const signatureValue = decodeBase64(textValue(element(root, 'SignatureValue')));
    const objectResults = signedObjects.map(node => {
        const id = attribute(node, 'URI')?.match(/^#([^/]+)$/u)?.[1];
        const nodes = objects.filter(object => attribute(object, 'Id') === id);
        if (nodes.length !== 1 || !id) return 'unavailable';
        const transforms = referenceTransforms(node);
        if (transforms.length > 1 || transforms.length === 1 && !canonicalMethod(algorithm(transforms[0]))) return 'unavailable';
        return checkDigest(node, canonicalXml(nodes[0], [root], algorithm(transforms[0]) === C14N_WITH_COMMENTS));
    });
    const packageBound = signedObjects.some(node => attribute(node, 'URI') === '#idPackageObject');
    let verification = 'unavailable';
    if (signatureAlgorithm && canonicalMethod(method) && signatureValue) {
        const input = Buffer.from(canonicalXml(signedInfo, [root], method === C14N_WITH_COMMENTS));
        const candidates = certificates.filter(cert => cert.certificate?.publicKey.asymmetricKeyType === 'rsa');
        if (candidates.length) {
            verification = candidates.some(cert => verify(signatureAlgorithm, input, cert.certificate.publicKey, signatureValue))
                ? 'match' : 'mismatch';
        }
    }
    const results = [...coverage.map(reference => reference.status), ...objectResults, verification];
    const status = results.includes('mismatch') ? 'invalid'
        : packageBound && coverage.length && results.every(result => result === 'match') ? 'integrity-valid' : 'unavailable';
    return {
        part, signingTime, timeFormat, coverage, status,
        certificates: certificates.map(({ certificate, ...details }) => details),
    };
}

function certificateRecord(part, bytes, encoded) {
    try {
        const certificate = new X509Certificate(bytes ?? Buffer.alloc(0));
        return { part, certificate, subject: certificate.subject, issuer: certificate.issuer,
            fingerprint: certificate.fingerprint256, validation: 'untrusted' };
    } catch {
        return { part, validation: 'unavailable', ...(encoded ? { encoded } : {}) };
    }
}

function decodeBase64(encoded) {
    const value = encoded?.replace(/\s/gu, '');
    return value && /^(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/]{2}==|[A-Za-z0-9+/]{3}=)?$/u.test(value) ? Buffer.from(value, 'base64') : undefined;
}

function referenceTransforms(node) {
    const transforms = element(node, 'Transforms');
    return transforms ? childOoxmlElements(transforms, XML_SIGNATURE, 'Transform') : [];
}

function inspectPartReference(entries, model, node, lookup) {
    const uri = attribute(node, 'URI');
    const match = /^\/([^?#]+)\?ContentType=([^#]+)$/u.exec(uri ?? '');
    const transforms = referenceTransforms(node);
    const methods = transforms.map(algorithm);
    const relTransform = methods.indexOf(RELATIONSHIP_TRANSFORM);
    let part, selectedIds, selectedTypes, status = 'unavailable';
    try {
        if (match) {
            part = lookup(match[1]);
            const actualType = part && ooxmlContentTypeForPart(model.contentTypes, part);
            if (!part || actualType !== decodeURIComponent(match[2])) status = 'mismatch';
            else if (relTransform === 0 && methods.length === 2 && canonicalMethod(methods[1]) && part.toLowerCase().endsWith('.rels')) {
                const transform = transforms[0];
                selectedIds = childOoxmlElements(transform, PACKAGING_SIGNATURE, 'RelationshipReference')
                    .map(node => attribute(node, 'SourceId')).filter(Boolean);
                selectedTypes = childOoxmlElements(transform, PACKAGING_SIGNATURE, 'RelationshipsGroupReference')
                    .map(node => attribute(node, 'SourceType')).filter(Boolean);
                status = checkDigest(node, relationshipTransform(readArchiveText(entries, part), selectedIds, selectedTypes));
            } else if (methods.length === 0) status = checkDigest(node, entries.get(part));
            else if (methods.length === 1 && canonicalMethod(methods[0])) {
                const doc = parseOoxmlXml(readArchiveText(entries, part), part);
                status = checkDigest(node, canonicalDocument(doc, methods[0] === C14N_WITH_COMMENTS));
            }
        }
    } catch { status = 'unavailable' }
    return { uri, part, status, transforms: methods, ...(selectedIds ? { selectedIds, selectedTypes } : {}) };
}

function checkDigest(node, bytes) {
    const digest = digestAlgorithms.get(algorithm(element(node, 'DigestMethod')));
    const expected = decodeBase64(textValue(element(node, 'DigestValue')));
    if (!digest || !expected) return 'unavailable';
    return createHash(digest).update(bytes).digest().equals(expected) ? 'match' : 'mismatch';
}

export function relationshipTransform(xml, ids, types) {
    const known = new Set([RELATIONSHIPS, 'http://schemas.openxmlformats.org/markup-compatibility/2006']);
    const source = processMarkupCompatibility(parseOoxmlXml(xml, 'signed Relationships'), known, { ignorePreservation: true });
    const root = element(source, 'Relationships', RELATIONSHIPS);
    if (!root) throw new Error('Signed Relationships root is missing');
    const selected = childOoxmlElements(root, RELATIONSHIPS, 'Relationship')
        .filter(node => ids.includes(attribute(node, 'Id')) || types.includes(attribute(node, 'Type')))
        .sort((left, right) => order(attribute(left, 'Id'), attribute(right, 'Id')));
    const children = selected.map(node => {
        const attrs = ['Id', 'Target', 'TargetMode', 'Type'].map(name =>
            ' ' + name + '="' + canonicalAttribute(attribute(node, name) ?? (name === 'TargetMode' ? 'Internal' : '')) + '"').join('');
        return '<Relationship' + attrs + '></Relationship>';
    });
    return '<Relationships xmlns="' + RELATIONSHIPS + '">' + children.join('') + '</Relationships>';
}

function canonicalAttribute(value) {
    return value.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('"', '&quot;')
        .replaceAll('\t', '&#x9;').replaceAll('\n', '&#xA;').replaceAll('\r', '&#xD;');
}

function canonicalText(value) {
    return value.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;').replaceAll('\r', '&#xD;');
}

function namespaceMap(node, previous) {
    const namespaces = new Map(previous);
    for (const item of node.attributes) {
        if (item.name.namespaceUri === XMLNS) {
            const prefix = item.name.prefix ? item.name.localName : '';
            if (prefix !== 'xml') namespaces.set(prefix, item.value);
        }
    }
    return namespaces;
}

function canonicalXml(node, ancestors, comments) {
    const base = new Map([['', '']]);
    const inherited = ancestors.reduce((previous, ancestor) => namespaceMap(ancestor, previous), base);
    const xmlAttributes = new Map();
    for (const ancestor of ancestors) for (const item of ancestor.attributes) {
        if (item.name.namespaceUri === XML) xmlAttributes.set(item.name.localName, item);
    }
    return canonicalNode(node, inherited, base, comments, [...xmlAttributes.values()]);
}

function canonicalDocument(document, comments) {
    let afterElement = false;
    return document.children.map(node => {
        if (node.kind === 'element') {
            afterElement = true;
            return canonicalXml(node, [], comments);
        }
        if (node.kind === 'processing-instruction' || node.kind === 'comment' && comments) {
            const value = canonicalNode(node, new Map(), new Map(), comments, []);
            return afterElement ? '\n' + value : value + '\n';
        }
        return '';
    }).join('');
}

function canonicalNode(node, inherited, parent, comments, inheritedXml = []) {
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
