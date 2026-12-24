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
import { optionalField } from '@mokrew/contracts/field-values';
import type { OoxmlEntrySource } from '@mokrew/document/opc/ooxml/index';
import { projectDocxCustomProperties } from '../ast/propertyValues.js';
import { createHash } from 'node:crypto';
import { decodeOoxmlXmlSource, ooxmlXmlEncoding, parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { ooxmlContentTypeForPart, parseOoxmlPackageModel, resolveOoxmlOfficeDocumentPart } from '@mokrew/document/opc/ooxml/packageModel';
import { opcPartComparisonKey, readArchiveText } from '@mokrew/document/opc/opc/package';
import type { DocxArchiveReader, DocxXmlPart } from '../ast/xmlPart.js';

const officeRelationship = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument';
const strictOfficeRelationship = 'http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument';
const identities = {
  'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml': 'document',
  'application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml': 'template',
  'application/vnd.ms-word.document.macroEnabled.main+xml': 'macroDocument',
  'application/vnd.ms-word.template.macroEnabledTemplate.main+xml': 'macroTemplate',
} as const;

function isDocxContentType(contentType?: string): contentType is keyof typeof identities {
  return typeof contentType==='string' && Object.hasOwn(identities, contentType);
}

const relationshipMime = 'application/vnd.openxmlformats-package.relationships+xml';
const utf8 = Buffer.from('<!DOCTYPE');
const littleEndian = Buffer.from('<!DOCTYPE', 'utf16le');
const doctypes = { 'utf-8': utf8, 'utf-16le': littleEndian, 'utf-16be': Buffer.from(littleEndian).swap16() };

// Both input and compiled metadata must honor the same UTF-8 / UTF-16
// decoder. Prefer the session's immutable parsed parts whenever available.
export function readDocxPackageModel(entries: OoxmlEntrySource, readPart?: (path: string) => DocxXmlPart) {
  const model = parseOoxmlPackageModel(entries, {
    allowEquivalentDefaults: true,
    projectCustomProperties: projectDocxCustomProperties,
    readXmlPart(path: string) {
      if (readPart) return readPart(path).tree;
      const bytes = entries.get(path);
      return parseOoxmlXml(bytes ? decodeOoxmlXmlSource(bytes) : readArchiveText(entries, path), path);
    },
  });
  const documentPart: string = resolveOoxmlOfficeDocumentPart(entries, {
    label: 'DOCX', relationshipTypes: [officeRelationship, strictOfficeRelationship], contentTypes: Object.keys(identities),
  }, model);
  const contentType = ooxmlContentTypeForPart(model.contentTypes, documentPart);
  if (!isDocxContentType(contentType)) throw new Error('Invalid DOCX document content type');
  const parts = [...entries.keys()].map(path => {
    // path.extname('.RELS') is empty for a root relationship part with
    // noncanonical casing. It still has the logical extension 'rels'.
    const type = ooxmlContentTypeForPart(model.contentTypes, path)
      ?? (path.toLowerCase() === '_rels/.rels' ? model.contentTypes.defaults.rels : undefined);
    if (path.toLowerCase().endsWith('.rels') !== (type === relationshipMime)) {
      throw new Error('Invalid DOCX relationship content type for ' + path);
    }
    const retained = !type && path !== '[Content_Types].xml' ? entries.get(path) : undefined;
    return { path, ...optionalField('contentType', type),
      ...(retained ? {retainedDigest:createHash('sha256').update(retained).digest('hex')} : {}) };
  });
  for (const { sourcePart, relationshipPart, relationships } of model.relationshipSets) {
    if (sourcePart && (!entries.has(sourcePart) || sourcePart.toLowerCase().endsWith('.rels'))) {
      // Removing a part can both orphan its .rels and break an inbound
      // reference. Report the original owner and rId as well as the orphan.
      const issue = 'Invalid DOCX relationship source for ' + relationshipPart + ': ' + sourcePart;
      for (const owner of model.relationshipSets) {
        const inbound = owner.relationships.find((link: {targetMode:string;resolvedTarget:string}) =>
          link.targetMode === 'Internal' && link.resolvedTarget.split(/[?#]/u, 1)[0] === sourcePart);
        if (inbound) throw new Error(issue + ' (' + owner.relationshipPart + '#' + inbound.id + ' -> ' + inbound.target + ')');
      }
      throw new Error(issue);
    }
    for (const link of relationships) {
      if (link.targetMode !== 'Internal') continue;
      const path = link.resolvedTarget.split(/[?#]/u, 1)[0] ?? '';
      // An unresolvable path may be an existing dangling reference, but an
      // invalid encoded path is never a recoverable omission.
      if (!entries.has(path)) {
        try { opcPartComparisonKey(path); }
        catch { throw new Error('Unsafe DOCX relationship target in ' + relationshipPart + '#' + link.id + ': ' + link.target); }
      }
      if (path.toLowerCase().endsWith('.rels') || path.toLowerCase() === '[content_types].xml') {
        throw new Error('Invalid DOCX relationship target in ' + relationshipPart + '#' + link.id + ': ' + path);
      }
    }
  }
  assertDocxXmlPolicy(entries, parts);
  // Non-main source parts can be retained without a type declaration.
  // Report them just like unresolved references, then reject any additional
  // unregistered parts against that frozen import baseline on compilation.
  return { model, parts, documentPart, contentType, identity: identities[contentType] };
}

// Apply the same policy to projected and retained XML, including parts which
// have no reader yet. The shared XML parser never resolves external entities.
// Inspect its nodes to allow matching text inside comments, PI and CDATA.
function assertDocxXmlPolicy(entries: DocxArchiveReader, parts: Iterable<{ path: string; contentType?: string }, void, void>) {
  for (const { path, contentType } of parts) {
    const tree = entries.peekXmlTree?.(path);
    if (tree) {
      assertNoDoctype(tree, path);
      continue;
    }
    if (!/\.(?:xml|rels|vml|svg|xsd)$/iu.test(path) && !/(?:\/|\+)xml(?:\s*;|$)/iu.test(contentType ?? '')) continue;
    const bytes = entries.get(path);
    if (!bytes) continue;
    // Match decodeOoxmlXmlSource's encodings without decoding every part twice.
    const raw = Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const marker = doctypes[ooxmlXmlEncoding(bytes).charset];
    if (raw.includes(marker)) assertNoDoctype(parseOoxmlXml(decodeOoxmlXmlSource(bytes), path), path);
  }
}

function assertNoDoctype(tree: { children: readonly { kind: string }[] }, path: string) {
  if (tree.children.some(child => child.kind === 'doctype')) {
    throw Object.assign(new Error('DOCX XML does not allow a DOCTYPE declaration in ' + path), {
      code: 'docx-doctype', part: path,
    });
  }
}
