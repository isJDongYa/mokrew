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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import type { WorkbookPackageRelationship, WorkbookZipEntry } from '@mokrew/contracts/spreadsheet-package';
import { createHash } from 'node:crypto';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { ooxmlContentTypeForPart, parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { opcPartComparisonKey, readOoxmlArchive, ooxmlResourceStatus } from '@mokrew/document/opc/opc/package';
import type { XlsxPackageSource, XlsxPartRepresentation, XlsxSourceRelationship, XlsxWorkbookSourceRoot } from '../ast/packageSource.js';
import { readonlyXlsxXmlParts, xlsxXmlPartLocations, type XlsxSourceSpan, type XlsxXmlPart } from '../ast/xmlPart.js';
import { readXlsxXmlPart } from './xmlPart.js';

export function openXlsxPackage(input: Uint8Array, limits = {}, signal?:AbortSignal, deferResources=false) {
  signal?.throwIfAborted();
  const physicalEntries: WorkbookZipEntry[] = [];
  const entries = readOoxmlArchive(input, { ...limits, verifyZipHeaders: true }, (entry: WorkbookZipEntry) => {
    signal?.throwIfAborted();
    physicalEntries.push(Object.freeze(entry));
  },'reuse-large',deferResources ? (name:string,size:number)=>size>=128*1024 &&
    /\.(?:png|jpe?g|gif|bmp|webp|emf|wmf|tiff?|mp[34]|wav|bin)$/iu.test(name) : undefined);
  return { entries, physicalEntries: Object.freeze(physicalEntries) };
}

export function readXlsxPackageSource(entries: ReadonlyMap<string, Uint8Array>, workbook: XlsxWorkbookSourceRoot,
  parsedParts: ReadonlyMap<string, XlsxXmlPart> = new Map<string, XlsxXmlPart>(), prior?:XlsxPackageSource): XlsxPackageSource {
  const baseline = new Map(prior?.parts.map(part=>[part.path,part]));
  const xmlParts = new Map(parsedParts);
  const read = (path: string) => {
    let part = xmlParts.get(path);
    if (!part) {
      part = readXlsxXmlPart(path, entries);
      xmlParts.set(path, part);
    }
    return part;
  };
  const model = parseOoxmlPackageModel(entries, { readXmlPart: (path: string) => read(path).tree });
  read(workbook.partPath);
  const relationships: XlsxSourceRelationship[] = [];
  const incoming = new Map<string, number>();
  for (const set of model.relationshipSets) {
    const path = set.relationshipPart;
    const part = read(path);
    const spans = relationshipSpans(part);
    for (const row of set.relationships) {
      let issue: WorkbookPackageRelationship['issue'];
      if (row.targetMode === 'Internal') {
        const target = relationshipPath(row.resolvedTarget);
        if (entries.has(target)) incoming.set(target, (incoming.get(target) ?? 0) + 1);
        else issue = 'missing-target';
      } else if (row.diagnostic === 'invalid-external-uri') {
        issue = 'invalid-uri';
      }
      if (!issue && set.sourcePart && !entries.has(set.sourcePart)) issue = 'missing-source';
      const sourceSpan = spans.get(row.id);
      relationships.push(Object.freeze({ source: set.sourcePart, part: path, id: row.id, type: row.type,
        mode: row.targetMode, target: row.target, resolved: row.resolvedTarget,
        ...(issue ? { issue } : {}), ...(sourceSpan ? { sourceSpan } : {}) }));
    }
  }
  const parts = [...entries.keys()].sort().map(path => {
    const contentType = ooxmlContentTypeForPart(model.contentTypes, path);
    const declaration = path === '[Content_Types].xml' ? 'container' : model.contentTypes.overrideKeys?.has(opcPartComparisonKey(path))
      ? 'Override' : contentType ? 'Default' : 'missing';
    const compressedSha256 = prior ? baseline.get(path)?.compressedSha256 :
      ooxmlResourceStatus(entries,path,(bytes:Uint8Array)=>createHash('sha256').update(bytes).digest('hex'))?.compressedSha256;
    const sourceSha256 = prior ? baseline.get(path)?.sourceSha256 : compressedSha256 || xmlParts.get(path)?.modified ? undefined
      : (() => {
        const bytes = entries.get(path);
        if (!bytes) throw new Error('Missing XLSX archive part '+path);
        return createHash('sha256').update(bytes).digest('hex');
      })();
    return Object.freeze({
      path,
      ...(sourceSha256 && {sourceSha256}),...(compressedSha256 && {compressedSha256}),
      ...optionalField('contentType', contentType),
      declaration,
      incoming: incoming.get(path) ?? 0,
      representation: representationOf(path, contentType, xmlParts.has(path)),
      meta: createNodeMeta({
        nodeId: 'xlsx:part:' + path,
        dirtyState: xmlParts.get(path)?.modified ? 'modified' : 'clean',
        sourceAnchor: { containerId: 'xlsx-package', locator: path },
      }),
    });
  });
  const family = workbook.conformance;
  return Object.freeze({
    family,
    identity: workbook.identity,
    workbookPart: workbook.partPath,
    standard: Object.freeze({
      name: 'ECMA-376' as const,
      profile: family,
      // Each part has its own publication, as listed by Ecma International.
      editions: Object.freeze({ part1: '2016-12', part2: '2021-12', part3: '2015-12',
        ...(family === 'transitional' ? { part4: '2016-12' } : {}) }),
    }),
    parts: Object.freeze(parts),
    relationships: Object.freeze(relationships),
    diagnostics: Object.freeze(relationships.filter(({ issue }) => issue !== undefined)),
    signatureParts: Object.freeze(model.specialParts.signatures),
    xmlParts: readonlyXlsxXmlParts(xmlParts),
  });
}

function relationshipSpans(part: XlsxXmlPart) {
  const spans = new Map<string, XlsxSourceSpan>();
  const locations = xlsxXmlPartLocations(part);
  const root = firstOoxmlElement(part.tree, OOXML_NAMESPACE.relationships, 'Relationships');
  if (locations && root) {
    for (const node of childOoxmlElements(root, OOXML_NAMESPACE.relationships, 'Relationship')) {
      const id = getOoxmlAttribute(node, undefined, 'Id')?.trim();
      const span = locations.get(node);
      if (id && span) spans.set(id, Object.freeze({ ...span }));
    }
  }
  return spans;
}

function relationshipPath(target: string): string {
  return itemAt(target.split(/[?#]/u, 1), 0);
}

function representationOf(path: string, contentType: string | undefined, parsed: boolean): XlsxPartRepresentation {
  if (parsed) return 'xml-ast';
  if (contentType && (/^(?:image|audio|video|font)\//iu.test(contentType)||
      /^application\/(?:x-fontdata|x-font-ttf|vnd\.openxmlformats-officedocument\.obfuscatedFont)$/iu.test(contentType))) return 'deferred-resource';
  if (contentType && (/\+xml$/u.test(contentType) || /\/(?:xml|vnd\.openxmlformats-officedocument\.vmlDrawing)$/u.test(contentType))) {
    return 'xml-source';
  }
  if (/\.(?:xml|vml)$/iu.test(path) && contentType === undefined) return 'xml-source';
  return 'opaque';
}
